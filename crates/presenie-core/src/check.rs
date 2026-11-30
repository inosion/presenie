//! Structural validation of a .pptx: the class of problems that make PowerPoint show
//! "PowerPoint found a problem with content … can attempt to repair".

use crate::error::Result;
use crate::opc::{self, Relationships, rel_type};
use crate::pptx::Pptx;
use crate::xml::Document;
use serde::Serialize;
use std::collections::{HashMap, HashSet};

#[derive(Debug, Serialize, Clone, PartialEq)]
pub struct Issue {
    pub part: String,
    pub message: String,
}

pub fn check(bytes: &[u8]) -> Result<Vec<Issue>> {
    let pptx = Pptx::from_bytes(bytes)?;
    let pkg = &pptx.pkg;
    let mut issues = Vec::new();
    let mut push = |part: &str, msg: String| {
        issues.push(Issue {
            part: part.to_string(),
            message: msg,
        })
    };

    // every part parses, has a content type, and every relationship resolves
    let mut docs: HashMap<String, Document> = HashMap::new();
    let mut incoming: HashMap<String, Vec<(String, String)>> = HashMap::new();
    for name in pkg.part_names() {
        if pkg.content_types.content_type(name).is_none() {
            push(name, "no content type".into());
        }
        if name.ends_with(".rels") {
            let Some(src) = opc::rels_source(name) else {
                continue;
            };
            let rels = match Relationships::parse(pkg.get(name).unwrap_or_default()) {
                Ok(r) => r,
                Err(e) => {
                    push(name, format!("unparseable relationships: {e}"));
                    continue;
                }
            };
            let mut seen = HashSet::new();
            for r in &rels.rels {
                if !seen.insert(r.id.clone()) {
                    push(name, format!("duplicate relationship id {}", r.id));
                }
                if r.external {
                    continue;
                }
                let target = if src.is_empty() {
                    opc::resolve("x", &r.target)
                } else {
                    opc::resolve(&src, &r.target)
                };
                if !pkg.has(&target) {
                    push(name, format!("{} → missing part {target}", r.id));
                }
                incoming
                    .entry(target)
                    .or_default()
                    .push((src.clone(), r.rel_type.clone()));
            }
            continue;
        }
        if name.ends_with(".xml") || name.ends_with(".vml") {
            match Document::parse(pkg.get(name).unwrap_or_default()) {
                Ok(d) => {
                    docs.insert(name.clone(), d);
                }
                Err(e) => push(name, format!("malformed XML: {e}")),
            }
        }
    }
    for (part, _) in &pkg.content_types.overrides {
        if !pkg.has(part) {
            push(
                "[Content_Types].xml",
                format!("override for missing part /{part}"),
            );
        }
    }

    // parts that must have exactly one owner
    for (target, sources) in &incoming {
        let owners: Vec<_> = sources
            .iter()
            .filter(|(_, t)| {
                t == rel_type::NOTES_SLIDE || t == rel_type::CHART || t == rel_type::DIAGRAM_DATA
            })
            .collect();
        if owners.len() > 1 {
            push(
                target,
                format!(
                    "shared by {} parts ({}); each slide needs its own copy",
                    owners.len(),
                    owners
                        .iter()
                        .map(|(s, _)| s.as_str())
                        .collect::<Vec<_>>()
                        .join(", ")
                ),
            );
        }
    }

    // slide list
    let slides = pptx.slides()?;
    let pres = docs.get(&pptx.pres_part);
    if let Some(pres) = pres {
        let mut ids = HashSet::new();
        let mut count = 0;
        if let Some(l) = pres.root.child("p:sldIdLst") {
            for s in l.elements() {
                count += 1;
                let id: u64 = s.attr("id").and_then(|v| v.parse().ok()).unwrap_or(0);
                if !(256..2_147_483_648).contains(&id) {
                    push(&pptx.pres_part, format!("slide id {id} out of range"));
                }
                if !ids.insert(id) {
                    push(&pptx.pres_part, format!("duplicate slide id {id}"));
                }
            }
        }
        if count != slides.len() {
            push(
                &pptx.pres_part,
                format!("{} slide ids but {} resolve to slides", count, slides.len()),
            );
        }
        let slide_ids: HashSet<String> = slides.iter().map(|s| s.sld_id.to_string()).collect();
        let mut in_sections = HashSet::new();
        let mut has_sections = false;
        pres.root.walk(&mut |e| {
            if e.name == "p14:sectionLst" {
                has_sections = true;
            }
            if e.name == "p14:sldId"
                && let Some(id) = e.attr("id")
            {
                in_sections.insert(id.to_string());
            }
        });
        for id in &in_sections {
            if !slide_ids.contains(id) {
                push(
                    &pptx.pres_part,
                    format!("section references missing slide id {id}"),
                );
            }
        }
        if has_sections {
            for id in &slide_ids {
                if !in_sections.contains(id) {
                    push(
                        &pptx.pres_part,
                        format!("slide id {id} is not in any section"),
                    );
                }
            }
        }
    }

    // per slide: unique shape ids, r:ids resolve, animation targets exist
    for s in &slides {
        let Some(doc) = docs.get(&s.part) else {
            continue;
        };
        let rels = pkg.rels(&s.part).unwrap_or_default();
        let mut ids = HashSet::new();
        let mut rids = Vec::new();
        doc.root.walk(&mut |e| {
            if e.name == "p:cNvPr"
                && let Some(id) = e.attr("id")
                && !ids.insert(id.to_string())
            {
                rids.push(format!("dup:{id}"));
            }
            for (k, v) in &e.attrs {
                if k.starts_with("r:") && !v.is_empty() {
                    rids.push(v.clone());
                }
            }
        });
        for r in rids {
            if let Some(id) = r.strip_prefix("dup:") {
                push(&s.part, format!("duplicate shape id {id}"));
            } else if rels.get(&r).is_none() {
                push(&s.part, format!("reference to undefined relationship {r}"));
            }
        }
        let mut missing = Vec::new();
        let timings = doc.root.elements().filter(|e| e.name == "p:timing").count();
        if timings > 1 {
            push(
                &s.part,
                format!("{timings} p:timing elements (at most one allowed)"),
            );
        }
        for t in doc.root.elements().filter(|e| e.name == "p:timing") {
            t.walk(&mut |e| {
                if let Some(spid) = e.attr("spid")
                    && !ids.contains(spid)
                {
                    missing.push(spid.to_string());
                }
            });
        }
        for spid in missing {
            push(&s.part, format!("animation targets missing shape {spid}"));
        }
    }
    Ok(issues)
}
