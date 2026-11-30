//! Open Packaging Conventions: zip container, relationships and content types.

use crate::error::{Error, Result};
use crate::xml::{Document, Element, Node};
use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};

pub const CONTENT_TYPES: &str = "[Content_Types].xml";
const REL_CT: &str = "application/vnd.openxmlformats-package.relationships+xml";

pub mod rel_type {
    pub const OFFICE_DOCUMENT: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    pub const SLIDE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    pub const SLIDE_LAYOUT: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
    pub const SLIDE_MASTER: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
    pub const NOTES_SLIDE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
    pub const CHART: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
    pub const IMAGE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    pub const COMMENTS: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    pub const MODERN_COMMENTS: &str =
        "http://schemas.microsoft.com/office/2018/10/relationships/comments";
    pub const DIAGRAM_DATA: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData";
    pub const DIAGRAM_DRAWING: &str =
        "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";
    pub const EXTENDED_PROPERTIES: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
}

pub mod content_type {
    pub const SLIDE: &str =
        "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
    pub const NOTES_SLIDE: &str =
        "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
}

#[derive(Debug, Clone, PartialEq)]
pub struct Relationship {
    pub id: String,
    pub rel_type: String,
    pub target: String,
    pub external: bool,
}

/// Relationships of a single part (`_rels/x.xml.rels`).
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Relationships {
    pub rels: Vec<Relationship>,
}

impl Relationships {
    pub fn parse(bytes: &[u8]) -> Result<Self> {
        let doc = Document::parse(bytes)?;
        let rels = doc
            .root
            .elements()
            .filter(|e| e.local() == "Relationship")
            .map(|e| Relationship {
                id: e.attr("Id").unwrap_or_default().to_string(),
                rel_type: e.attr("Type").unwrap_or_default().to_string(),
                target: e.attr("Target").unwrap_or_default().to_string(),
                external: e.attr("TargetMode") == Some("External"),
            })
            .collect();
        Ok(Relationships { rels })
    }

    pub fn to_bytes(&self) -> Vec<u8> {
        let mut root = Element::new("Relationships").with_attr(
            "xmlns",
            "http://schemas.openxmlformats.org/package/2006/relationships",
        );
        for r in &self.rels {
            let mut e = Element::new("Relationship")
                .with_attr("Id", r.id.clone())
                .with_attr("Type", r.rel_type.clone())
                .with_attr("Target", r.target.clone());
            if r.external {
                e.set_attr("TargetMode", "External");
            }
            root.children.push(Node::Element(e));
        }
        Document {
            decl: Some(r#"version="1.0" encoding="UTF-8" standalone="yes""#.into()),
            prolog: vec![],
            root,
        }
        .to_bytes()
    }

    pub fn get(&self, id: &str) -> Option<&Relationship> {
        self.rels.iter().find(|r| r.id == id)
    }

    pub fn by_type<'a>(&'a self, t: &'a str) -> impl Iterator<Item = &'a Relationship> + 'a {
        self.rels.iter().filter(move |r| r.rel_type == t)
    }

    /// Allocate a fresh `rIdN`.
    pub fn next_id(&self) -> String {
        let mut n = self.rels.len() + 1;
        loop {
            let id = format!("rId{n}");
            if self.get(&id).is_none() {
                return id;
            }
            n += 1;
        }
    }

    pub fn add(&mut self, rel_type: &str, target: &str) -> String {
        let id = self.next_id();
        self.rels.push(Relationship {
            id: id.clone(),
            rel_type: rel_type.into(),
            target: target.into(),
            external: false,
        });
        id
    }
}

/// The relationships part name for a part: `ppt/slides/slide1.xml` → `ppt/slides/_rels/slide1.xml.rels`.
pub fn rels_name(part: &str) -> String {
    match part.rfind('/') {
        Some(i) => format!("{}/_rels/{}.rels", &part[..i], &part[i + 1..]),
        None => format!("_rels/{part}.rels"),
    }
}

/// Directory of a part (no trailing slash; "" for root).
pub fn part_dir(part: &str) -> &str {
    match part.rfind('/') {
        Some(i) => &part[..i],
        None => "",
    }
}

/// Resolve a relationship target relative to the source part.
pub fn resolve(source_part: &str, target: &str) -> String {
    let target = target.split('#').next().unwrap_or(target);
    let mut segs: Vec<&str> = if let Some(abs) = target.strip_prefix('/') {
        return normalize(abs.split('/').collect());
    } else {
        part_dir(source_part)
            .split('/')
            .filter(|s| !s.is_empty())
            .collect()
    };
    segs.extend(target.split('/'));
    normalize(segs)
}

fn normalize(segs: Vec<&str>) -> String {
    let mut out: Vec<&str> = Vec::new();
    for s in segs {
        match s {
            "" | "." => {}
            ".." => {
                out.pop();
            }
            s => out.push(s),
        }
    }
    out.join("/")
}

/// Relative target from `source_part` to `target_part` (both package-absolute, no leading slash).
pub fn relative(source_part: &str, target_part: &str) -> String {
    let from: Vec<&str> = part_dir(source_part)
        .split('/')
        .filter(|s| !s.is_empty())
        .collect();
    let to: Vec<&str> = target_part.split('/').collect();
    let mut common = 0;
    while common < from.len() && common + 1 < to.len() && from[common] == to[common] {
        common += 1;
    }
    let mut parts: Vec<&str> = vec![".."; from.len() - common];
    parts.extend(&to[common..]);
    parts.join("/")
}

pub fn extension(part: &str) -> &str {
    let name = part.rsplit('/').next().unwrap_or(part);
    match name.rfind('.') {
        Some(i) => &name[i + 1..],
        None => "",
    }
}

#[derive(Debug, Clone, Default)]
pub struct ContentTypes {
    pub defaults: Vec<(String, String)>,
    pub overrides: Vec<(String, String)>,
}

impl ContentTypes {
    pub fn parse(bytes: &[u8]) -> Result<Self> {
        let doc = Document::parse(bytes)?;
        let mut ct = ContentTypes::default();
        for e in doc.root.elements() {
            match e.local() {
                "Default" => ct.defaults.push((
                    e.attr("Extension").unwrap_or_default().to_ascii_lowercase(),
                    e.attr("ContentType").unwrap_or_default().to_string(),
                )),
                "Override" => ct.overrides.push((
                    e.attr("PartName")
                        .unwrap_or_default()
                        .trim_start_matches('/')
                        .to_string(),
                    e.attr("ContentType").unwrap_or_default().to_string(),
                )),
                _ => {}
            }
        }
        Ok(ct)
    }

    pub fn to_bytes(&self) -> Vec<u8> {
        let mut root = Element::new("Types").with_attr(
            "xmlns",
            "http://schemas.openxmlformats.org/package/2006/content-types",
        );
        for (ext, ct) in &self.defaults {
            root.children.push(Node::Element(
                Element::new("Default")
                    .with_attr("Extension", ext.clone())
                    .with_attr("ContentType", ct.clone()),
            ));
        }
        for (part, ct) in &self.overrides {
            root.children.push(Node::Element(
                Element::new("Override")
                    .with_attr("PartName", format!("/{part}"))
                    .with_attr("ContentType", ct.clone()),
            ));
        }
        Document {
            decl: Some(r#"version="1.0" encoding="UTF-8" standalone="yes""#.into()),
            prolog: vec![],
            root,
        }
        .to_bytes()
    }

    pub fn content_type(&self, part: &str) -> Option<&str> {
        let part = part.trim_start_matches('/');
        if let Some((_, ct)) = self
            .overrides
            .iter()
            .find(|(p, _)| p.eq_ignore_ascii_case(part))
        {
            return Some(ct);
        }
        let ext = extension(part).to_ascii_lowercase();
        self.defaults
            .iter()
            .find(|(e, _)| *e == ext)
            .map(|(_, ct)| ct.as_str())
    }

    pub fn set_override(&mut self, part: &str, ct: &str) {
        let part = part.trim_start_matches('/');
        if let Some(slot) = self.overrides.iter_mut().find(|(p, _)| p == part) {
            slot.1 = ct.to_string();
        } else {
            self.overrides.push((part.to_string(), ct.to_string()));
        }
    }

    pub fn remove_override(&mut self, part: &str) {
        let part = part.trim_start_matches('/');
        self.overrides.retain(|(p, _)| p != part);
    }

    pub fn ensure_default(&mut self, ext: &str, ct: &str) {
        let ext = ext.to_ascii_lowercase();
        if !self.defaults.iter().any(|(e, _)| *e == ext) {
            self.defaults.push((ext, ct.to_string()));
        }
    }
}

/// An in-memory OPC package. Part names are stored without a leading slash.
#[derive(Debug, Clone)]
pub struct Package {
    order: Vec<String>,
    parts: BTreeMap<String, Vec<u8>>,
    pub content_types: ContentTypes,
}

impl Package {
    pub fn from_bytes(bytes: &[u8]) -> Result<Self> {
        let mut zip = zip::ZipArchive::new(Cursor::new(bytes))
            .map_err(|e| Error::Package(format!("cannot open zip: {e}")))?;
        let mut order = Vec::new();
        let mut parts = BTreeMap::new();
        for i in 0..zip.len() {
            let mut f = zip.by_index(i)?;
            if f.is_dir() {
                continue;
            }
            let name = f
                .name()
                .map_err(|e| Error::Package(format!("bad zip entry name: {e}")))?
                .trim_start_matches('/')
                .to_string();
            let mut buf = Vec::with_capacity(f.size() as usize);
            f.read_to_end(&mut buf)?;
            if !parts.contains_key(&name) {
                order.push(name.clone());
            }
            parts.insert(name, buf);
        }
        let ct_bytes = parts
            .remove(CONTENT_TYPES)
            .ok_or_else(|| Error::Package("missing [Content_Types].xml".into()))?;
        order.retain(|n| n != CONTENT_TYPES);
        let content_types = ContentTypes::parse(&ct_bytes)?;
        if !parts.contains_key("_rels/.rels") {
            return Err(Error::Package("missing _rels/.rels".into()));
        }
        Ok(Package {
            order,
            parts,
            content_types,
        })
    }

    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        let mut out = Cursor::new(Vec::new());
        {
            let mut zip = zip::ZipWriter::new(&mut out);
            let opts = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Deflated)
                .last_modified_time(zip::DateTime::default());
            zip.start_file(CONTENT_TYPES, opts)?;
            zip.write_all(&self.content_types.to_bytes())?;
            for name in &self.order {
                if let Some(data) = self.parts.get(name) {
                    // already-compressed media is stored as-is
                    let stored = matches!(
                        extension(name).to_ascii_lowercase().as_str(),
                        "png" | "jpg" | "jpeg" | "gif" | "mp4" | "m4a" | "mp3" | "zip"
                    );
                    let o = if stored {
                        opts.compression_method(zip::CompressionMethod::Stored)
                    } else {
                        opts
                    };
                    zip.start_file(name.as_str(), o)?;
                    zip.write_all(data)?;
                }
            }
            zip.finish()?;
        }
        Ok(out.into_inner())
    }

    pub fn part_names(&self) -> impl Iterator<Item = &String> {
        self.order.iter()
    }

    pub fn has(&self, name: &str) -> bool {
        self.parts.contains_key(name.trim_start_matches('/'))
    }

    pub fn get(&self, name: &str) -> Option<&[u8]> {
        self.parts
            .get(name.trim_start_matches('/'))
            .map(|v| v.as_slice())
    }

    pub fn put(&mut self, name: &str, data: Vec<u8>) {
        let name = name.trim_start_matches('/').to_string();
        // Some producers (LibreOffice) declare each .rels part with an Override and have no
        // `rels` Default; a new part without a content type makes PowerPoint repair the file.
        if self.content_types.content_type(&name).is_none() {
            match extension(&name).to_ascii_lowercase().as_str() {
                "rels" => self.content_types.ensure_default("rels", REL_CT),
                "xml" => self.content_types.ensure_default("xml", "application/xml"),
                _ => {}
            }
        }
        if !self.parts.contains_key(&name) {
            self.order.push(name.clone());
        }
        self.parts.insert(name, data);
    }

    pub fn remove(&mut self, name: &str) {
        let name = name.trim_start_matches('/');
        self.parts.remove(name);
        self.order.retain(|n| n != name);
        self.content_types.remove_override(name);
    }

    pub fn xml(&self, name: &str) -> Result<Document> {
        let data = self
            .get(name)
            .ok_or_else(|| Error::Package(format!("missing part {name}")))?;
        Document::parse(data).map_err(|e| Error::Xml(format!("{name}: {e}")))
    }

    pub fn put_xml(&mut self, name: &str, doc: &Document) {
        self.put(name, doc.to_bytes());
    }

    pub fn rels(&self, part: &str) -> Result<Relationships> {
        match self.get(&rels_name(part)) {
            Some(b) => Relationships::parse(b),
            None => Ok(Relationships::default()),
        }
    }

    pub fn put_rels(&mut self, part: &str, rels: &Relationships) {
        let name = rels_name(part);
        if rels.rels.is_empty() {
            self.remove(&name);
        } else {
            self.put(&name, rels.to_bytes());
        }
    }

    /// A part name that does not exist yet, following `dir/stemN.ext`.
    pub fn unique_name(&self, dir: &str, stem: &str, ext: &str) -> String {
        let mut n = 1;
        loop {
            let name = format!("{dir}/{stem}{n}.{ext}");
            if !self.has(&name) {
                return name;
            }
            n += 1;
        }
    }

    /// Remove every part that is no longer reachable through relationships from the package root.
    /// Returns the removed part names.
    pub fn collect_garbage(&mut self) -> Result<Vec<String>> {
        let mut reachable: BTreeSet<String> = BTreeSet::new();
        let mut queue = vec![String::new()]; // "" = package root
        while let Some(part) = queue.pop() {
            let rels = if part.is_empty() {
                match self.get("_rels/.rels") {
                    Some(b) => Relationships::parse(b)?,
                    None => Relationships::default(),
                }
            } else {
                self.rels(&part)?
            };
            for r in rels.rels.iter().filter(|r| !r.external) {
                let target = if part.is_empty() {
                    resolve("x", &r.target)
                } else {
                    resolve(&part, &r.target)
                };
                if self.has(&target) && reachable.insert(target.clone()) {
                    queue.push(target);
                }
            }
        }
        let mut removed = Vec::new();
        let names: Vec<String> = self.order.clone();
        for name in names {
            if name.ends_with(".rels") {
                continue;
            }
            if !reachable.contains(&name) {
                removed.push(name.clone());
                self.remove(&name);
                self.remove(&rels_name(&name));
            }
        }
        // rels parts whose source is gone
        let names: Vec<String> = self.order.clone();
        for name in names {
            if let Some(src) = rels_source(&name)
                && !src.is_empty()
                && !self.has(&src)
            {
                self.remove(&name);
            }
        }
        Ok(removed)
    }
}

/// `ppt/slides/_rels/slide1.xml.rels` → `ppt/slides/slide1.xml`; `_rels/.rels` → "".
pub fn rels_source(rels_part: &str) -> Option<String> {
    if rels_part == "_rels/.rels" {
        return Some(String::new());
    }
    let stripped = rels_part.strip_suffix(".rels")?;
    let (dir, file) = {
        let i = stripped.rfind('/')?;
        (&stripped[..i], &stripped[i + 1..])
    };
    let parent = dir.strip_suffix("_rels")?.trim_end_matches('/');
    Some(if parent.is_empty() {
        file.to_string()
    } else {
        format!("{parent}/{file}")
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn paths() {
        assert_eq!(
            rels_name("ppt/slides/slide1.xml"),
            "ppt/slides/_rels/slide1.xml.rels"
        );
        assert_eq!(
            resolve("ppt/slides/slide1.xml", "../slideLayouts/slideLayout2.xml"),
            "ppt/slideLayouts/slideLayout2.xml"
        );
        assert_eq!(
            resolve("ppt/presentation.xml", "slides/slide3.xml"),
            "ppt/slides/slide3.xml"
        );
        assert_eq!(
            resolve("ppt/presentation.xml", "/ppt/slides/slide3.xml"),
            "ppt/slides/slide3.xml"
        );
        assert_eq!(
            relative("ppt/slides/slide1.xml", "ppt/media/image1.png"),
            "../media/image1.png"
        );
        assert_eq!(
            relative("ppt/presentation.xml", "ppt/slides/slide9.xml"),
            "slides/slide9.xml"
        );
        assert_eq!(
            relative("ppt/slides/slide1.xml", "ppt/slides/slide2.xml"),
            "slide2.xml"
        );
        assert_eq!(
            rels_source("ppt/slides/_rels/slide1.xml.rels").as_deref(),
            Some("ppt/slides/slide1.xml")
        );
        assert_eq!(rels_source("_rels/.rels").as_deref(), Some(""));
    }
}
