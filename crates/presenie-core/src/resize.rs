//! Change a deck's slide size (e.g. old 4:3 templates → 16:9) without distorting content.
//!
//! Rules, applied to masters, layouts and slides:
//! * a shape spanning (≥ 80 % of) the full width or height is stretched along that axis
//!   (title bars, banners, full-width placeholders);
//! * every other shape keeps its size and its centre is moved proportionally, so
//!   diamonds stay diamonds, tables keep their column widths and pictures keep their aspect;
//! * background pictures (`p:bg`) stretch with the slide, exactly as in PowerPoint: designs often
//!   have bands (title bars, footers) painted into the background, and stretching is the only
//!   transform that keeps them aligned with the text placed over them.

use crate::error::{Error, Result};
use crate::pptx::Pptx;
use crate::xml::Element;

/// Standard PowerPoint 16:9 (13.333 in × 7.5 in).
pub const WIDESCREEN: (i64, i64) = (12_192_000, 6_858_000);

/// Parse `16:9`, `4:3`, `16:10` (keeps the current height) or `WIDTHxHEIGHT` in EMU.
pub fn target_size(spec: &str, current: (i64, i64)) -> Result<(i64, i64)> {
    let bad = || {
        Error::Template(format!(
            "bad size `{spec}` (use 16:9, 4:3, 16:10 or WIDTHxHEIGHT in EMU)"
        ))
    };
    if let Some((w, h)) = spec.split_once(':') {
        let (w, h): (f64, f64) = (
            w.trim().parse().map_err(|_| bad())?,
            h.trim().parse().map_err(|_| bad())?,
        );
        if w <= 0.0 || h <= 0.0 {
            return Err(bad());
        }
        if (w, h) == (16.0, 9.0) && current.1 == WIDESCREEN.1 {
            return Ok(WIDESCREEN);
        }
        return Ok(((current.1 as f64 * w / h).round() as i64, current.1));
    }
    let (w, h) = spec.split_once(['x', 'X']).ok_or_else(bad)?;
    Ok((
        w.trim().parse().map_err(|_| bad())?,
        h.trim().parse().map_err(|_| bad())?,
    ))
}

pub fn resize(bytes: &[u8], new: (i64, i64)) -> Result<Vec<u8>> {
    let mut p = Pptx::from_bytes(bytes)?;
    let mut pres = p.presentation()?;
    let sz = pres
        .root
        .child_mut("p:sldSz")
        .ok_or_else(|| Error::Package("presentation has no slide size".into()))?;
    let old: (i64, i64) = (
        sz.attr("cx")
            .and_then(|v| v.parse().ok())
            .unwrap_or(9_144_000),
        sz.attr("cy")
            .and_then(|v| v.parse().ok())
            .unwrap_or(6_858_000),
    );
    if old == new {
        return p.to_bytes();
    }
    sz.set_attr("cx", new.0.to_string());
    sz.set_attr("cy", new.1.to_string());
    sz.remove_attr("type");
    let pres_part = p.pres_part.clone();
    p.pkg.put_xml(&pres_part, &pres);

    let parts: Vec<String> = p
        .pkg
        .part_names()
        .filter(|n| {
            (n.starts_with("ppt/slides/")
                || n.starts_with("ppt/slideLayouts/")
                || n.starts_with("ppt/slideMasters/"))
                && n.ends_with(".xml")
                && !n.contains("/_rels/")
        })
        .cloned()
        .collect();
    let r = Resizer { old, new };
    for part in parts {
        let mut doc = p.pkg.xml(&part)?;
        if let Some(csld) = doc.root.child_mut("p:cSld") {
            if let Some(tree) = csld.child_mut("p:spTree") {
                for shape in tree.elements_mut() {
                    r.place(shape);
                }
            }
        }
        p.pkg.put_xml(&part, &doc);
    }
    p.to_bytes()
}

struct Resizer {
    old: (i64, i64),
    new: (i64, i64),
}

impl Resizer {
    fn place(&self, shape: &mut Element) {
        let is_table = shape.name == "p:graphicFrame";
        let xfrm = match shape.name.as_str() {
            "p:sp" | "p:cxnSp" | "p:pic" => shape.path_mut(&["p:spPr", "a:xfrm"]),
            "p:grpSp" => shape.path_mut(&["p:grpSpPr", "a:xfrm"]),
            "p:graphicFrame" => shape.child_mut("p:xfrm"),
            "mc:AlternateContent" => {
                for branch in shape.elements_mut() {
                    for s in branch.elements_mut() {
                        self.place(s);
                    }
                }
                return;
            }
            _ => None,
        };
        let Some(xfrm) = xfrm else { return };
        let get = |e: Option<&Element>, k: &str| {
            e.and_then(|e| e.attr(k))
                .and_then(|v| v.parse::<i64>().ok())
        };
        let (Some(x), Some(y)) = (get(xfrm.child("a:off"), "x"), get(xfrm.child("a:off"), "y"))
        else {
            return;
        };
        let (Some(cx), Some(cy)) = (
            get(xfrm.child("a:ext"), "cx"),
            get(xfrm.child("a:ext"), "cy"),
        ) else {
            return;
        };
        let (nx, ncx) = axis(x, cx, self.old.0, self.new.0, !is_table);
        let (ny, ncy) = axis(y, cy, self.old.1, self.new.1, !is_table);
        if let Some(off) = xfrm.child_mut("a:off") {
            off.set_attr("x", nx.to_string());
            off.set_attr("y", ny.to_string());
        }
        if let Some(ext) = xfrm.child_mut("a:ext") {
            ext.set_attr("cx", ncx.to_string());
            ext.set_attr("cy", ncy.to_string());
        }
    }
}

/// New (position, size) along one axis.
fn axis(pos: i64, size: i64, old: i64, new: i64, may_stretch: bool) -> (i64, i64) {
    let k = new as f64 / old as f64;
    if may_stretch && size as f64 >= old as f64 * 0.8 {
        (
            (pos as f64 * k).round() as i64,
            (size as f64 * k).round() as i64,
        )
    } else {
        let centre = (pos as f64 + size as f64 / 2.0) * k;
        ((centre - size as f64 / 2.0).round() as i64, size)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sizes() {
        assert_eq!(
            target_size("16:9", (9_144_000, 6_858_000)).unwrap(),
            WIDESCREEN
        );
        assert_eq!(
            target_size("16:10", (9_144_000, 6_858_000)).unwrap(),
            (10_972_800, 6_858_000)
        );
        assert_eq!(target_size("100x50", (1, 1)).unwrap(), (100, 50));
        assert!(target_size("wide", (1, 1)).is_err());
    }

    #[test]
    fn axis_rules() {
        // full width bar stretches
        assert_eq!(
            axis(0, 9_144_000, 9_144_000, 12_192_000, true),
            (0, 12_192_000)
        );
        // small shape keeps size, centre moves
        let (x, w) = axis(4_072_000, 1_000_000, 9_144_000, 12_192_000, true);
        assert_eq!(w, 1_000_000);
        assert_eq!(x + w / 2, 6_096_000);
    }
}
