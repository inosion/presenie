//! Describe a template: slides, layouts, shapes, placeholders and repeat controls.

use crate::data::{self, PLACEHOLDER};
use crate::error::Result;
use crate::pptx::Pptx;
use crate::template::{body_text, shape_text};
use crate::xml::Element;
use serde::Serialize;

#[derive(Debug, Serialize)]
pub struct TemplateInfo {
    pub slide_width_emu: Option<i64>,
    pub slide_height_emu: Option<i64>,
    pub layouts: Vec<LayoutInfo>,
    pub slides: Vec<SlideInfo>,
}

#[derive(Debug, Serialize)]
pub struct LayoutInfo {
    pub part: String,
    pub name: String,
}

#[derive(Debug, Serialize)]
pub struct SlideInfo {
    pub number: usize,
    pub part: String,
    pub layout: Option<String>,
    /// `{context=…}` on the slide: the slide is repeated per item.
    pub repeat: Option<String>,
    pub shapes: Vec<ShapeInfo>,
    pub notes_placeholders: Vec<String>,
}

#[derive(Debug, Serialize)]
pub struct ShapeInfo {
    pub id: Option<String>,
    pub name: String,
    pub kind: &'static str,
    #[serde(skip_serializing_if = "String::is_empty")]
    pub text: String,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub placeholders: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub repeat: Option<RepeatInfo>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub image: Option<String>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub children: Vec<ShapeInfo>,
}

#[derive(Debug, Serialize)]
pub struct RepeatInfo {
    pub path: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dir: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub gap_emu: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max: Option<usize>,
}

pub fn inspect(template: &[u8]) -> Result<TemplateInfo> {
    let pptx = Pptx::from_bytes(template)?;
    let pres = pptx.presentation()?;
    let sz = pres.root.child("p:sldSz");
    let num = |k: &str| sz.and_then(|s| s.attr(k)).and_then(|v| v.parse().ok());

    let mut layouts: Vec<LayoutInfo> = Vec::new();
    for name in pptx.pkg.part_names() {
        if name.starts_with("ppt/slideLayouts/") && name.ends_with(".xml") {
            let n = pptx
                .pkg
                .xml(name)
                .ok()
                .and_then(|d| {
                    d.root
                        .child("p:cSld")
                        .and_then(|c| c.attr("name"))
                        .map(str::to_string)
                })
                .unwrap_or_default();
            layouts.push(LayoutInfo {
                part: name.clone(),
                name: n,
            });
        }
    }
    layouts.sort_by_key(|l| natural_key(&l.part));

    let mut slides = Vec::new();
    for (i, s) in pptx.slides()?.iter().enumerate() {
        let doc = pptx.pkg.xml(&s.part)?;
        let tree = doc.root.path(&["p:cSld", "p:spTree"]);
        let repeat = tree
            .and_then(crate::template::slide_control)
            .map(|(_, c)| c.path);
        let shapes = tree.map(|t| shapes_of(t, false)).unwrap_or_default();
        let mut notes_placeholders = Vec::new();
        if let Some(n) = pptx.notes_of(&s.part)?
            && let Ok(nd) = pptx.pkg.xml(&n)
        {
            nd.root.walk(&mut |e| {
                if e.name == "p:txBody" {
                    notes_placeholders.extend(placeholders(&body_text(e)));
                }
            });
        }
        slides.push(SlideInfo {
            number: i + 1,
            part: s.part.clone(),
            layout: pptx.layout_of(&s.part)?.map(|(_, n)| n),
            repeat,
            shapes,
            notes_placeholders,
        });
    }
    Ok(TemplateInfo {
        slide_width_emu: num("cx"),
        slide_height_emu: num("cy"),
        layouts,
        slides,
    })
}

fn natural_key(s: &str) -> (String, u64) {
    let stem = s.strip_suffix(".xml").unwrap_or(s);
    let prefix = stem.trim_end_matches(|c: char| c.is_ascii_digit());
    (
        prefix.to_string(),
        stem[prefix.len()..].parse().unwrap_or(0),
    )
}

fn placeholders(text: &str) -> Vec<String> {
    PLACEHOLDER
        .captures_iter(text)
        .filter(|m| data::is_expression(&m[1]))
        .map(|m| data::normalize_expr(&m[1]))
        .collect()
}

fn shapes_of(container: &Element, in_group: bool) -> Vec<ShapeInfo> {
    let mut out = Vec::new();
    for e in container.elements() {
        let (kind, nv) = match e.name.as_str() {
            "p:sp" => ("shape", "p:nvSpPr"),
            "p:pic" => ("picture", "p:nvPicPr"),
            "p:grpSp" => ("group", "p:nvGrpSpPr"),
            "p:graphicFrame" => ("graphicFrame", "p:nvGraphicFramePr"),
            "p:cxnSp" => ("connector", "p:nvCxnSpPr"),
            _ => continue,
        };
        let c = e.path(&[nv, "p:cNvPr"]);
        let id = c.and_then(|c| c.attr("id")).map(str::to_string);
        let name = c
            .and_then(|c| c.attr("name"))
            .unwrap_or_default()
            .to_string();
        let alt = c
            .and_then(|c| c.attr("descr"))
            .unwrap_or_default()
            .to_string()
            + c.and_then(|c| c.attr("title")).unwrap_or_default();
        let image = placeholders(&alt).into_iter().next();
        let mut info = ShapeInfo {
            id,
            name,
            kind,
            text: String::new(),
            placeholders: vec![],
            repeat: None,
            image,
            children: vec![],
        };
        match kind {
            "shape" => {
                info.text = shape_text(e);
                info.placeholders = placeholders(&info.text);
                if let Some(ctrl) = data::find_control(&info.text) {
                    info.kind = if in_group {
                        "group-repeat-control"
                    } else {
                        "slide-repeat-control"
                    };
                    info.repeat = Some(RepeatInfo {
                        path: ctrl.path,
                        dir: ctrl.dir,
                        gap_emu: ctrl.gap_emu,
                        max: ctrl.max,
                    });
                }
            }
            "group" => {
                info.children = shapes_of(e, true);
                if let Some(ctrl) = info
                    .children
                    .iter()
                    .find_map(|c| (c.kind == "group-repeat-control").then_some(c.repeat.as_ref()))
                    .flatten()
                {
                    info.repeat = Some(RepeatInfo {
                        path: ctrl.path.clone(),
                        dir: ctrl.dir.or(Some(90.0)),
                        gap_emu: ctrl.gap_emu,
                        max: ctrl.max,
                    });
                }
            }
            "graphicFrame" => {
                if let Some(tbl) = e.path(&["a:graphic", "a:graphicData", "a:tbl"]) {
                    info.kind = "table";
                    let mut cells = Vec::new();
                    for (ri, tr) in tbl.elements().filter(|r| r.name == "a:tr").enumerate() {
                        for (ci, tc) in tr.elements().filter(|c| c.name == "a:tc").enumerate() {
                            let t = tc.child("a:txBody").map(body_text).unwrap_or_default();
                            if ci == 0
                                && let Some(ctrl) = data::find_control(&t)
                            {
                                info.repeat = Some(RepeatInfo {
                                    path: ctrl.path,
                                    dir: None,
                                    gap_emu: None,
                                    max: ctrl.max,
                                });
                                let _ = ri;
                            }
                            info.placeholders.extend(placeholders(&t));
                            cells.push(t);
                        }
                    }
                    info.text = cells.join(" | ");
                } else if e.find_descendant("c:chart").is_some() {
                    info.kind = "chart";
                }
            }
            _ => {}
        }
        out.push(info);
    }
    out
}

/// Human readable summary.
pub fn render_text(info: &TemplateInfo) -> String {
    let mut s = String::new();
    s.push_str(&format!(
        "Slide size: {} x {} EMU\nLayouts:\n",
        info.slide_width_emu.unwrap_or(0),
        info.slide_height_emu.unwrap_or(0)
    ));
    for l in &info.layouts {
        s.push_str(&format!("  - {} ({})\n", l.name, l.part));
    }
    for sl in &info.slides {
        s.push_str(&format!(
            "\nSlide {} [{}] layout={}\n",
            sl.number,
            sl.part,
            sl.layout.as_deref().unwrap_or("?")
        ));
        if let Some(r) = &sl.repeat {
            s.push_str(&format!("  repeats for each: {r}\n"));
        }
        fn rec(s: &mut String, shapes: &[ShapeInfo], depth: usize) {
            for sh in shapes {
                let pad = "  ".repeat(depth + 1);
                s.push_str(&format!("{pad}- {} \"{}\"", sh.kind, sh.name));
                if let Some(r) = &sh.repeat {
                    s.push_str(&format!(" repeat={}", r.path));
                    if let Some(d) = r.dir {
                        s.push_str(&format!(" dir={d}"));
                    }
                }
                if !sh.placeholders.is_empty() {
                    s.push_str(&format!(" fields=[{}]", sh.placeholders.join(", ")));
                }
                if let Some(i) = &sh.image {
                    s.push_str(&format!(" image={i}"));
                }
                s.push('\n');
                rec(s, &sh.children, depth + 1);
            }
        }
        rec(&mut s, &sl.shapes, 0);
        if !sl.notes_placeholders.is_empty() {
            s.push_str(&format!(
                "  notes fields=[{}]\n",
                sl.notes_placeholders.join(", ")
            ));
        }
    }
    s
}
