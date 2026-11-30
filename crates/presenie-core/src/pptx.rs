//! Presentation-level operations on a PPTX package: list, duplicate and remove slides
//! while keeping every cross reference PowerPoint checks consistent.

use crate::error::{Error, Result};
use crate::opc::{self, Package, Relationship, Relationships, content_type, rel_type};
use crate::xml::{Document, Element, Node};

#[derive(Debug, Clone, PartialEq)]
pub struct SlideRef {
    pub sld_id: u32,
    pub r_id: String,
    pub part: String,
}

pub struct Pptx {
    pub pkg: Package,
    pub pres_part: String,
}

const P14_SECTION: &str = "p14:section";

impl Pptx {
    pub fn from_bytes(bytes: &[u8]) -> Result<Self> {
        let pkg = Package::from_bytes(bytes)?;
        let root_rels = Relationships::parse(pkg.get("_rels/.rels").unwrap_or_default())?;
        let pres = root_rels
            .by_type(rel_type::OFFICE_DOCUMENT)
            .next()
            .ok_or_else(|| {
                Error::Package("no officeDocument relationship; is this a .pptx?".into())
            })?;
        let pres_part = opc::resolve("x", &pres.target);
        let ct = pkg
            .content_types
            .content_type(&pres_part)
            .unwrap_or_default();
        if !ct.contains("presentationml") {
            return Err(Error::Package(format!(
                "main part is `{ct}`, not a PowerPoint presentation"
            )));
        }
        Ok(Pptx { pkg, pres_part })
    }

    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        self.pkg.to_bytes()
    }

    pub fn presentation(&self) -> Result<Document> {
        self.pkg.xml(&self.pres_part)
    }

    pub fn slides(&self) -> Result<Vec<SlideRef>> {
        let pres = self.presentation()?;
        let rels = self.pkg.rels(&self.pres_part)?;
        let mut out = Vec::new();
        if let Some(lst) = pres.root.child("p:sldIdLst") {
            for s in lst.elements().filter(|e| e.local() == "sldId") {
                let r_id = s.attr("r:id").unwrap_or_default().to_string();
                let sld_id = s.attr("id").and_then(|v| v.parse().ok()).unwrap_or(0);
                if let Some(rel) = rels.get(&r_id) {
                    out.push(SlideRef {
                        sld_id,
                        r_id,
                        part: opc::resolve(&self.pres_part, &rel.target),
                    });
                }
            }
        }
        Ok(out)
    }

    /// Target part of the first relationship of `rtype` from `part`.
    pub fn related(&self, part: &str, rtype: &str) -> Result<Option<String>> {
        let rels = self.pkg.rels(part)?;
        Ok(rels
            .by_type(rtype)
            .find(|r| !r.external)
            .map(|r| opc::resolve(part, &r.target)))
    }

    pub fn layout_of(&self, slide_part: &str) -> Result<Option<(String, String)>> {
        let Some(layout) = self.related(slide_part, rel_type::SLIDE_LAYOUT)? else {
            return Ok(None);
        };
        let name = self
            .pkg
            .xml(&layout)
            .ok()
            .and_then(|d| {
                d.root
                    .child("p:cSld")
                    .and_then(|c| c.attr("name"))
                    .map(str::to_string)
            })
            .unwrap_or_default();
        Ok(Some((layout, name)))
    }

    pub fn notes_of(&self, slide_part: &str) -> Result<Option<String>> {
        self.related(slide_part, rel_type::NOTES_SLIDE)
    }

    /// Duplicate a slide, inserting the copy directly after the slide with `after_sld_id`.
    pub fn duplicate_slide(&mut self, src: &SlideRef, after_sld_id: u32) -> Result<SlideRef> {
        let new_part = self
            .pkg
            .unique_name(opc::part_dir(&src.part), "slide", "xml");
        let data = self
            .pkg
            .get(&src.part)
            .ok_or_else(|| Error::Package(format!("missing {}", src.part)))?
            .to_vec();
        self.pkg.put(&new_part, data);
        self.pkg
            .content_types
            .set_override(&new_part, content_type::SLIDE);

        let src_rels = self.pkg.rels(&src.part)?;
        let mut new_rels = Relationships::default();
        for r in &src_rels.rels {
            if r.external {
                new_rels.rels.push(r.clone());
                continue;
            }
            let target_part = opc::resolve(&src.part, &r.target);
            match r.rel_type.as_str() {
                rel_type::NOTES_SLIDE => {
                    let new_notes = self.duplicate_notes(&target_part, &src.part, &new_part)?;
                    new_rels.rels.push(Relationship {
                        target: opc::relative(&new_part, &new_notes),
                        ..r.clone()
                    });
                }
                // comments belong to the original slide only
                rel_type::COMMENTS | rel_type::MODERN_COMMENTS => {}
                // these parts cannot be shared between two slides
                rel_type::CHART | rel_type::DIAGRAM_DATA | rel_type::DIAGRAM_DRAWING => {
                    let copy = self.deep_copy_part(&target_part)?;
                    new_rels.rels.push(Relationship {
                        target: opc::relative(&new_part, &copy),
                        ..r.clone()
                    });
                }
                _ => new_rels.rels.push(r.clone()),
            }
        }
        // keep relationship ids identical: the slide XML references them
        self.pkg.put_rels(&new_part, &new_rels);

        // presentation rels + sldIdLst
        let mut pres_rels = self.pkg.rels(&self.pres_part)?;
        let r_id = pres_rels.add(rel_type::SLIDE, &opc::relative(&self.pres_part, &new_part));
        self.pkg.put_rels(&self.pres_part, &pres_rels);

        let mut pres = self.presentation()?;
        let new_id = next_slide_id(&pres.root);
        {
            let lst = pres.root.child_or_insert("p:sldIdLst");
            let el = Element::new("p:sldId")
                .with_attr("id", new_id.to_string())
                .with_attr("r:id", r_id.clone());
            let pos = lst
                .children
                .iter()
                .position(|n| matches!(n, Node::Element(e) if e.attr("id") == Some(&after_sld_id.to_string())))
                .map(|i| i + 1)
                .unwrap_or(lst.children.len());
            lst.children.insert(pos, Node::Element(el));
        }
        // sections (PowerPoint 2010+): the new slide joins the section of its predecessor
        pres.root.walk_mut(&mut |e| {
            if e.name == P14_SECTION
                && let Some(ids) = e.child_mut("p14:sldIdLst")
            {
                let after = after_sld_id.to_string();
                if let Some(i) = ids
                    .children
                    .iter()
                    .position(|n| matches!(n, Node::Element(s) if s.attr("id") == Some(&after)))
                {
                    ids.children.insert(
                        i + 1,
                        Node::Element(
                            Element::new("p14:sldId").with_attr("id", new_id.to_string()),
                        ),
                    );
                }
            }
        });
        self.pkg.put_xml(&self.pres_part, &pres);
        Ok(SlideRef {
            sld_id: new_id,
            r_id,
            part: new_part,
        })
    }

    fn duplicate_notes(
        &mut self,
        notes_part: &str,
        old_slide: &str,
        new_slide: &str,
    ) -> Result<String> {
        let new_notes = self
            .pkg
            .unique_name(opc::part_dir(notes_part), "notesSlide", "xml");
        let data = self.pkg.get(notes_part).unwrap_or_default().to_vec();
        self.pkg.put(&new_notes, data);
        self.pkg
            .content_types
            .set_override(&new_notes, content_type::NOTES_SLIDE);
        let mut rels = self.pkg.rels(notes_part)?;
        for r in rels.rels.iter_mut() {
            if !r.external
                && r.rel_type == rel_type::SLIDE
                && opc::resolve(notes_part, &r.target) == old_slide
            {
                r.target = opc::relative(&new_notes, new_slide);
            }
        }
        self.pkg.put_rels(&new_notes, &rels);
        Ok(new_notes)
    }

    /// Copy a part (and, recursively, its non-media children) under a fresh name.
    fn deep_copy_part(&mut self, part: &str) -> Result<String> {
        let dir = opc::part_dir(part);
        let file = part.rsplit('/').next().unwrap_or(part);
        let ext = opc::extension(file);
        let stem = file
            .trim_end_matches(&format!(".{ext}"))
            .trim_end_matches(|c: char| c.is_ascii_digit());
        let new_part = self.pkg.unique_name(dir, stem, ext);
        let data = self
            .pkg
            .get(part)
            .ok_or_else(|| Error::Package(format!("missing {part}")))?
            .to_vec();
        self.pkg.put(&new_part, data);
        if let Some(ct) = self
            .pkg
            .content_types
            .overrides
            .iter()
            .find(|(p, _)| p == part)
            .map(|(_, c)| c.clone())
        {
            self.pkg.content_types.set_override(&new_part, &ct);
        }
        let mut rels = self.pkg.rels(part)?;
        for r in rels.rels.iter_mut() {
            if r.external || r.rel_type == rel_type::IMAGE {
                continue;
            }
            let child = opc::resolve(part, &r.target);
            if self.pkg.has(&child) {
                let copy = self.deep_copy_part(&child)?;
                r.target = opc::relative(&new_part, &copy);
            }
        }
        self.pkg.put_rels(&new_part, &rels);
        Ok(new_part)
    }

    /// Remove a slide from the deck (and from sections and custom shows).
    /// Parts only it used are dropped by [`Pptx::finish`].
    pub fn remove_slide(&mut self, slide: &SlideRef) -> Result<()> {
        let mut pres = self.presentation()?;
        let id = slide.sld_id.to_string();
        if let Some(lst) = pres.root.child_mut("p:sldIdLst") {
            lst.remove_children(|e| e.attr("r:id") == Some(&slide.r_id));
        }
        pres.root.walk_mut(&mut |e| {
            if e.name == "p14:sldIdLst" {
                e.remove_children(|s| s.attr("id") == Some(&id));
            }
            if e.local() == "custShow"
                && let Some(l) = e.child_mut("p:sldLst")
            {
                l.remove_children(|s| s.attr("r:id") == Some(&slide.r_id));
            }
        });
        self.pkg.put_xml(&self.pres_part, &pres);

        let mut pres_rels = self.pkg.rels(&self.pres_part)?;
        pres_rels.rels.retain(|r| r.id != slide.r_id);
        self.pkg.put_rels(&self.pres_part, &pres_rels);
        self.pkg.remove(&slide.part);
        self.pkg.remove(&opc::rels_name(&slide.part));
        Ok(())
    }

    /// Final clean-up before saving: drop orphaned parts and refresh document statistics.
    pub fn finish(&mut self) -> Result<()> {
        self.pkg.collect_garbage()?;
        self.update_app_props()?;
        Ok(())
    }

    fn update_app_props(&mut self) -> Result<()> {
        let root_rels = Relationships::parse(self.pkg.get("_rels/.rels").unwrap_or_default())?;
        let Some(app) = root_rels.by_type(rel_type::EXTENDED_PROPERTIES).next() else {
            return Ok(());
        };
        let app_part = opc::resolve("x", &app.target);
        let Ok(mut doc) = self.pkg.xml(&app_part) else {
            return Ok(());
        };
        let slides = self.slides()?;
        let mut notes = 0;
        for s in &slides {
            if self.notes_of(&s.part)?.is_some() {
                notes += 1;
            }
        }
        if let Some(e) = doc.root.child_mut("Slides") {
            e.set_text(slides.len().to_string());
        }
        if let Some(e) = doc.root.child_mut("Notes") {
            e.set_text(notes.to_string());
        }
        self.pkg.put_xml(&app_part, &doc);
        Ok(())
    }
}

fn next_slide_id(pres: &Element) -> u32 {
    let mut max = 255u32;
    pres.walk(&mut |e| {
        if (e.name == "p:sldId" || e.name == "p14:sldId")
            && let Some(id) = e.attr("id").and_then(|v| v.parse::<u32>().ok())
        {
            max = max.max(id);
        }
    });
    max + 1
}
