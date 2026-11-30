//! The template engine: applies data to one slide's (or notes slide's) XML tree.

use crate::data::{self, Control, PLACEHOLDER, Scope};
use crate::error::{Error, Result};
use crate::xml::{Element, Node};
use std::collections::{HashMap, HashSet};

/// Something that can store an image for the part being rendered and return its relationship id.
pub trait MediaSink {
    fn add_image(&mut self, source: &str) -> Result<String>;
}

/// Collected diagnostics for a render.
#[derive(Debug, Default, Clone, serde::Serialize)]
pub struct Report {
    pub template_slides: usize,
    pub output_slides: usize,
    pub replacements: usize,
    pub images: usize,
    pub warnings: Vec<String>,
}

pub struct Engine<'r> {
    pub report: &'r mut Report,
    pub strict: bool,
    pub media: &'r mut dyn MediaSink,
    /// Where we are, for messages (e.g. `slide 3`).
    pub location: String,
    next_id: u32,
}

const SVG_BLIP_EXT: &str = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

impl<'r> Engine<'r> {
    pub fn new(
        report: &'r mut Report,
        media: &'r mut dyn MediaSink,
        strict: bool,
        location: String,
    ) -> Self {
        Engine {
            report,
            strict,
            media,
            location,
            next_id: 0,
        }
    }

    fn warn(&mut self, msg: String) -> Result<()> {
        let m = format!("{}: {msg}", self.location);
        if self.strict {
            return Err(Error::Template(m));
        }
        log::warn!("{m}");
        self.report.warnings.push(m);
        Ok(())
    }

    /// Render a slide / notes slide root element (`p:sld`, `p:notes`).
    pub fn render_part(&mut self, root: &mut Element, scope: &Scope<'_>) -> Result<()> {
        self.next_id = max_shape_id(root) + 1;
        if let Some(tree) = root.path_mut(&["p:cSld", "p:spTree"]) {
            self.process_tree(tree, scope)?;
        }
        self.fix_timing(root);
        Ok(())
    }

    fn process_tree(&mut self, container: &mut Element, scope: &Scope<'_>) -> Result<()> {
        let children = std::mem::take(&mut container.children);
        let mut out = Vec::with_capacity(children.len());
        for node in children {
            let Node::Element(mut el) = node else {
                out.push(node);
                continue;
            };
            match el.name.as_str() {
                "p:sp" => {
                    self.process_image(&mut el, scope)?;
                    if let Some(body) = el.child_mut("p:txBody") {
                        self.process_text_body(body, scope)?;
                    }
                    out.push(Node::Element(el));
                }
                "p:pic" => {
                    self.process_image(&mut el, scope)?;
                    out.push(Node::Element(el));
                }
                "p:grpSp" => match group_control(&el) {
                    Some((idx, ctrl)) => {
                        for g in self.expand_group(el, idx, ctrl, scope)? {
                            out.push(Node::Element(g));
                        }
                    }
                    None => {
                        self.process_tree(&mut el, scope)?;
                        out.push(Node::Element(el));
                    }
                },
                "p:graphicFrame" => {
                    self.process_graphic_frame(&mut el, scope)?;
                    out.push(Node::Element(el));
                }
                "mc:AlternateContent" => {
                    for branch in el.elements_mut() {
                        self.process_tree(branch, scope)?;
                    }
                    out.push(Node::Element(el));
                }
                _ => out.push(Node::Element(el)),
            }
        }
        container.children = out;
        Ok(())
    }

    // ---------------------------------------------------------------- text

    pub fn process_text_body(&mut self, body: &mut Element, scope: &Scope<'_>) -> Result<()> {
        for p in body.elements_mut().filter(|e| e.name == "a:p") {
            self.process_paragraph(p, scope)?;
        }
        Ok(())
    }

    fn process_paragraph(&mut self, p: &mut Element, scope: &Scope<'_>) -> Result<()> {
        let mut touched: HashSet<usize> = HashSet::new();
        let mut firsts: HashSet<usize> = HashSet::new();
        for seg in run_segments(p) {
            let mut texts: Vec<String> = seg.iter().map(|&i| run_text(elem(p, i))).collect();
            let full: String = texts.concat();
            if !full.contains("{{") {
                continue;
            }
            let edits = self.evaluate_placeholders(&full, scope)?;
            if edits.is_empty() {
                continue;
            }
            apply_edits(&mut texts, &edits);
            for (k, &i) in seg.iter().enumerate() {
                set_run_text(elem_mut(p, i), &texts[k]);
            }
            touched.extend(seg.iter().copied());
            firsts.insert(seg[0]);
        }
        if touched.is_empty() {
            return Ok(());
        }
        // tidy up once: drop runs we emptied (keeping each segment's first), split on newlines
        let mut new_children = Vec::with_capacity(p.children.len());
        for (i, node) in std::mem::take(&mut p.children).into_iter().enumerate() {
            match node {
                Node::Element(r) if touched.contains(&i) => {
                    let t = run_text(&r);
                    if t.is_empty() && !firsts.contains(&i) {
                        continue;
                    }
                    if t.contains('\n') {
                        new_children
                            .extend(split_run_on_newlines(r).into_iter().map(Node::Element));
                    } else {
                        new_children.push(Node::Element(r));
                    }
                }
                n => new_children.push(n),
            }
        }
        p.children = new_children;
        Ok(())
    }

    /// Evaluate every `{{ expr }}` in `text`, returning (start, end, value) edits.
    fn evaluate_placeholders(
        &mut self,
        text: &str,
        scope: &Scope<'_>,
    ) -> Result<Vec<(usize, usize, String)>> {
        let mut edits = Vec::new();
        for m in PLACEHOLDER.captures_iter(text) {
            let whole = m.get(0).unwrap();
            if !data::is_expression(&m[1]) {
                self.warn(format!(
                    "`{}` is not a data expression (must start with $ or @); left as is",
                    whole.as_str()
                ))?;
                continue;
            }
            let value = match data::query(&m[1], scope) {
                Ok(v) if v.is_empty() => {
                    self.warn(format!("`{}` matched nothing", whole.as_str()))?;
                    String::new()
                }
                Ok(v) => data::render(&v),
                Err(e) => {
                    self.warn(e.to_string())?;
                    continue;
                }
            };
            self.report.replacements += 1;
            edits.push((whole.start(), whole.end(), value));
        }
        Ok(edits)
    }

    // -------------------------------------------------------------- groups

    fn expand_group(
        &mut self,
        mut grp: Element,
        ctrl_idx: usize,
        ctrl: Control,
        scope: &Scope<'_>,
    ) -> Result<Vec<Element>> {
        grp.children.remove(ctrl_idx);
        let items = match data::query(&ctrl.path, scope) {
            Ok(v) => v,
            Err(e) => {
                self.warn(format!("group repeat {}: {e}", ctrl.raw))?;
                self.process_tree(&mut grp, scope)?;
                return Ok(vec![grp]);
            }
        };
        let items: Vec<_> = items
            .into_iter()
            .take(ctrl.max.unwrap_or(usize::MAX))
            .collect();
        if items.is_empty() {
            log::info!(
                "{}: group repeat {} has no items; group removed",
                self.location,
                ctrl.raw
            );
        }
        let (w, h) = group_ext(&grp);
        let dir = ctrl.dir.unwrap_or(90.0).to_radians();
        let (ux, uy) = (dir.cos(), dir.sin());
        let extent = (w as f64 * ux).abs() + (h as f64 * uy).abs();
        let step = extent + ctrl.gap_emu.unwrap_or(0) as f64;
        let mut out = Vec::with_capacity(items.len());
        for (i, item) in items.into_iter().enumerate() {
            let mut g = grp.clone();
            let dx = (step * ux * i as f64).round() as i64;
            let dy = (step * uy * i as f64).round() as i64;
            translate_group(&mut g, dx, dy);
            if i > 0 {
                self.renumber(&mut g);
            }
            self.process_tree(&mut g, &scope.with(item))?;
            out.push(g);
        }
        Ok(out)
    }

    /// Give every shape in a cloned subtree a fresh id, and fix connector references inside it.
    fn renumber(&mut self, el: &mut Element) {
        let mut map: HashMap<String, String> = HashMap::new();
        let next = &mut self.next_id;
        el.walk_mut(&mut |e| {
            if e.name == "p:cNvPr"
                && let Some(old) = e.attr("id").map(str::to_string)
            {
                let new = next.to_string();
                *next += 1;
                e.set_attr("id", new.clone());
                map.insert(old, new);
            }
        });
        el.walk_mut(&mut |e| {
            if (e.name == "a:stCxn" || e.name == "a:endCxn")
                && let Some(new) = e.attr("id").and_then(|o| map.get(o)).cloned()
            {
                e.set_attr("id", new);
            }
        });
    }

    // -------------------------------------------------------------- tables

    fn process_graphic_frame(&mut self, frame: &mut Element, scope: &Scope<'_>) -> Result<()> {
        let mut height_delta: i64 = 0;
        {
            let Some(tbl) = frame.path_mut(&["a:graphic", "a:graphicData", "a:tbl"]) else {
                return Ok(());
            };
            let row_idx: Vec<usize> = element_indices(tbl, "a:tr");
            // which rows carry a control in their first cell?
            let mut controls: Vec<(usize, Control)> = Vec::new();
            for (k, &ri) in row_idx.iter().enumerate() {
                let row = elem(tbl, ri);
                if let Some(c) = row
                    .child("a:tc")
                    .and_then(|tc| data::find_control(&cell_text(tc)))
                {
                    controls.push((k, c));
                }
            }
            let template_rows: HashSet<usize> = controls.iter().map(|(k, _)| k + 1).collect();
            // phase 1: plain rows with the outer scope
            for (k, &ri) in row_idx.iter().enumerate() {
                if template_rows.contains(&k) {
                    continue;
                }
                let row = elem_mut(tbl, ri);
                if let Some((_, c)) = controls.iter().find(|(ck, _)| *ck == k)
                    && let Some(tc) = row.child_mut("a:tc")
                {
                    remove_literal_in_body(tc.child_mut("a:txBody"), &c.raw);
                }
                for tc in row.elements_mut().filter(|e| e.name == "a:tc") {
                    if let Some(body) = tc.child_mut("a:txBody") {
                        self.process_text_body(body, scope)?;
                    }
                }
            }
            // phase 2: expand template rows, bottom-up so indices stay valid
            for (k, ctrl) in controls.into_iter().rev() {
                let Some(&tpl_i) = row_idx.get(k + 1) else {
                    self.warn(format!(
                        "table repeat {} has no row below it to repeat",
                        ctrl.raw
                    ))?;
                    continue;
                };
                let items = match data::query(&ctrl.path, scope) {
                    Ok(v) => v,
                    Err(e) => {
                        self.warn(format!("table repeat {}: {e}", ctrl.raw))?;
                        Vec::new()
                    }
                };
                let items: Vec<_> = items
                    .into_iter()
                    .take(ctrl.max.unwrap_or(usize::MAX))
                    .collect();
                let Node::Element(template) = tbl.children.remove(tpl_i) else {
                    unreachable!()
                };
                let row_h: i64 = template.attr("h").and_then(|h| h.parse().ok()).unwrap_or(0);
                height_delta += row_h * (items.len() as i64 - 1);
                for (n, item) in items.into_iter().enumerate() {
                    let mut row = template.clone();
                    for tc in row.elements_mut().filter(|e| e.name == "a:tc") {
                        if let Some(body) = tc.child_mut("a:txBody") {
                            self.process_text_body(body, &scope.with(item))?;
                        }
                    }
                    // unique row ids (a16:rowId) so PowerPoint does not merge undo history
                    row.walk_mut(&mut |e| {
                        if e.name == "a16:rowId"
                            && let Some(v) = e.attr("val").and_then(|v| v.parse::<u64>().ok())
                        {
                            e.set_attr("val", ((v + n as u64 * 7919) % 4_294_967_295).to_string());
                        }
                    });
                    tbl.children.insert(tpl_i + n, Node::Element(row));
                }
            }
        }
        if height_delta != 0
            && let Some(ext) = frame.path_mut(&["p:xfrm", "a:ext"])
            && let Some(cy) = ext.attr("cy").and_then(|v| v.parse::<i64>().ok())
        {
            ext.set_attr("cy", (cy + height_delta).max(0).to_string());
        }
        Ok(())
    }

    // -------------------------------------------------------------- images

    fn process_image(&mut self, el: &mut Element, scope: &Scope<'_>) -> Result<()> {
        let nv = if el.name == "p:pic" {
            "p:nvPicPr"
        } else {
            "p:nvSpPr"
        };
        let Some(c_nv) = el.path(&[nv, "p:cNvPr"]) else {
            return Ok(());
        };
        let (attr, alt) = match (c_nv.attr("descr"), c_nv.attr("title")) {
            (Some(d), _) if d.contains("{{") => ("descr", d.to_string()),
            (_, Some(t)) if t.contains("{{") => ("title", t.to_string()),
            _ => return Ok(()),
        };
        let Some(m) = PLACEHOLDER.captures(&alt) else {
            return Ok(());
        };
        if !data::is_expression(&m[1]) {
            return Ok(());
        }
        let source = match data::query(&m[1], scope) {
            Ok(v) => data::render(&v),
            Err(e) => return self.warn(e.to_string()),
        };
        let new_alt = alt.replace(&m[0], "").trim().to_string();
        if let Some(c) = el.path_mut(&[nv, "p:cNvPr"]) {
            c.set_attr(attr, new_alt);
        }
        if source.trim().is_empty() {
            return self.warn(format!(
                "image `{}` has no value; template image kept",
                &m[0]
            ));
        }
        let r_id = match self.media.add_image(source.trim()) {
            Ok(r) => r,
            Err(e) => return self.warn(format!("image `{}` ({}): {e}", &m[0], source.trim())),
        };
        self.report.images += 1;
        if let Some(blip) = el.find_descendant_mut("a:blip") {
            blip.set_attr("r:embed", r_id);
            blip.remove_attr("r:link");
            // an SVG extension would take precedence over the new raster image
            if let Some(ext_lst) = blip.child_mut("a:extLst") {
                ext_lst.remove_children(|e| e.attr("uri") == Some(SVG_BLIP_EXT));
            }
            blip.remove_children(|e| {
                e.name == "a:extLst" && e.children.iter().all(|n| !matches!(n, Node::Element(_)))
            });
        } else if let Some(sp_pr) = el.child_mut("p:spPr") {
            // a plain shape: give it a picture fill
            const FILLS: [&str; 6] = [
                "a:noFill",
                "a:solidFill",
                "a:gradFill",
                "a:blipFill",
                "a:pattFill",
                "a:grpFill",
            ];
            sp_pr.remove_children(|e| FILLS.contains(&e.name.as_str()));
            let fill = Element::new("a:blipFill")
                .with_attr("rotWithShape", "1")
                .with_child(Element::new("a:blip").with_attr("r:embed", r_id))
                .with_child(Element::new("a:stretch").with_child(Element::new("a:fillRect")));
            let pos = sp_pr
                .children
                .iter()
                .position(|n| matches!(n, Node::Element(e) if e.name == "a:prstGeom" || e.name == "a:custGeom"))
                .map(|i| i + 1)
                .unwrap_or(0);
            sp_pr.children.insert(pos, Node::Element(fill));
        }
        Ok(())
    }

    // ------------------------------------------------------------ timing

    /// Animations referencing shapes that no longer exist make PowerPoint "repair" the file.
    fn fix_timing(&mut self, root: &mut Element) {
        let mut ids = HashSet::new();
        root.walk(&mut |e| {
            if e.name == "p:cNvPr"
                && let Some(id) = e.attr("id")
            {
                ids.insert(id.to_string());
            }
        });
        let mut broken = false;
        for t in root.elements().filter(|e| e.name == "p:timing") {
            t.walk(&mut |e| {
                if let Some(spid) = e.attr("spid")
                    && !ids.contains(spid)
                {
                    broken = true;
                }
            });
        }
        if broken {
            root.remove_children(|e| e.name == "p:timing");
            let msg = format!(
                "{}: animations referenced removed shapes and were dropped",
                self.location
            );
            log::warn!("{msg}");
            self.report.warnings.push(msg);
        }
    }
}

// ------------------------------------------------------------------ helpers

fn elem(p: &Element, i: usize) -> &Element {
    match &p.children[i] {
        Node::Element(e) => e,
        _ => unreachable!(),
    }
}

fn elem_mut(p: &mut Element, i: usize) -> &mut Element {
    match &mut p.children[i] {
        Node::Element(e) => e,
        _ => unreachable!(),
    }
}

fn element_indices(p: &Element, name: &str) -> Vec<usize> {
    p.children
        .iter()
        .enumerate()
        .filter_map(|(i, n)| matches!(n, Node::Element(e) if e.name == name).then_some(i))
        .collect()
}

/// Groups of consecutive `a:r` children (separated by breaks, fields, etc.).
fn run_segments(p: &Element) -> Vec<Vec<usize>> {
    let mut segs = Vec::new();
    let mut cur = Vec::new();
    for (i, n) in p.children.iter().enumerate() {
        match n {
            Node::Element(e) if e.name == "a:r" => cur.push(i),
            Node::Element(_) if !cur.is_empty() => {
                segs.push(std::mem::take(&mut cur));
            }
            _ => {}
        }
    }
    if !cur.is_empty() {
        segs.push(cur);
    }
    segs
}

pub fn run_text(r: &Element) -> String {
    r.child("a:t").map(|t| t.text()).unwrap_or_default()
}

fn set_run_text(r: &mut Element, text: &str) {
    if let Some(t) = r.child_mut("a:t") {
        t.set_text(text);
    } else if !text.is_empty() {
        r.children.push(Node::Element(Element::new("a:t")));
        r.child_mut("a:t").unwrap().set_text(text);
    }
}

/// Apply non-overlapping (start, end, replacement) edits over the concatenation of `texts`,
/// keeping each replacement in the run where its placeholder started.
fn apply_edits(texts: &mut [String], edits: &[(usize, usize, String)]) {
    let mut bounds = Vec::with_capacity(texts.len());
    let mut acc = 0;
    for t in texts.iter() {
        bounds.push((acc, acc + t.len()));
        acc += t.len();
    }
    for (start, end, repl) in edits.iter().rev() {
        let si = bounds
            .iter()
            .position(|&(a, b)| a <= *start && *start < b)
            .unwrap_or(0);
        let ei = bounds
            .iter()
            .position(|&(a, b)| a < *end && *end <= b)
            .unwrap_or(texts.len() - 1);
        let (sa, _) = bounds[si];
        let (ea, _) = bounds[ei];
        if si == ei {
            let t = &texts[si];
            let new = format!("{}{}{}", &t[..start - sa], repl, &t[end - sa..]);
            texts[si] = new;
        } else {
            let head = texts[si][..start - sa].to_string();
            texts[si] = format!("{head}{repl}");
            for t in texts.iter_mut().take(ei).skip(si + 1) {
                t.clear();
            }
            let tail = texts[ei][end - ea..].to_string();
            texts[ei] = tail;
        }
    }
}

fn split_run_on_newlines(r: Element) -> Vec<Element> {
    let text = run_text(&r).replace("\r\n", "\n");
    let rpr = r.child("a:rPr").cloned();
    let mut out = Vec::new();
    for (i, line) in text.split('\n').enumerate() {
        if i > 0 {
            let mut br = Element::new("a:br");
            if let Some(rp) = &rpr {
                br.children.push(Node::Element(rp.clone()));
            }
            out.push(br);
        }
        let mut nr = r.clone();
        set_run_text(&mut nr, line);
        out.push(nr);
    }
    out
}

/// Text of a shape / cell body: paragraphs joined with '\n'.
pub fn body_text(body: &Element) -> String {
    body.elements()
        .filter(|e| e.name == "a:p")
        .map(|p| {
            p.elements()
                .map(|e| match e.name.as_str() {
                    "a:r" | "a:fld" => e.child("a:t").map(|t| t.text()).unwrap_or_default(),
                    "a:br" => "\n".into(),
                    _ => String::new(),
                })
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n")
}

pub fn shape_text(sp: &Element) -> String {
    sp.child("p:txBody").map(body_text).unwrap_or_default()
}

fn cell_text(tc: &Element) -> String {
    tc.child("a:txBody").map(body_text).unwrap_or_default()
}

/// Remove a literal string from a text body, even when it spans several runs.
fn remove_literal_in_body(body: Option<&mut Element>, needle: &str) {
    let Some(body) = body else { return };
    for p in body.elements_mut().filter(|e| e.name == "a:p") {
        for seg in run_segments(p) {
            let mut texts: Vec<String> = seg.iter().map(|&i| run_text(elem(p, i))).collect();
            let full = texts.concat();
            if let Some(pos) = full.find(needle) {
                apply_edits(&mut texts, &[(pos, pos + needle.len(), String::new())]);
                for (k, &i) in seg.iter().enumerate() {
                    set_run_text(elem_mut(p, i), &texts[k]);
                }
                return;
            }
        }
    }
}

/// A control tag inside a group: `(child index of the control shape, control)`.
fn group_control(grp: &Element) -> Option<(usize, Control)> {
    grp.children.iter().enumerate().find_map(|(i, n)| match n {
        Node::Element(e) if e.name == "p:sp" => data::find_control(&shape_text(e)).map(|c| (i, c)),
        _ => None,
    })
}

/// Top-level slide control: `(child index in spTree, control)`.
pub fn slide_control(sp_tree: &Element) -> Option<(usize, Control)> {
    sp_tree
        .children
        .iter()
        .enumerate()
        .find_map(|(i, n)| match n {
            Node::Element(e) if e.name == "p:sp" => {
                data::find_control(&shape_text(e)).map(|c| (i, c))
            }
            _ => None,
        })
}

fn group_ext(grp: &Element) -> (i64, i64) {
    let ext = grp.path(&["p:grpSpPr", "a:xfrm", "a:ext"]);
    let get = |k: &str| {
        ext.and_then(|e| e.attr(k))
            .and_then(|v| v.parse().ok())
            .unwrap_or(0)
    };
    (get("cx"), get("cy"))
}

fn translate_group(grp: &mut Element, dx: i64, dy: i64) {
    if let Some(off) = grp.path_mut(&["p:grpSpPr", "a:xfrm", "a:off"]) {
        let x: i64 = off.attr("x").and_then(|v| v.parse().ok()).unwrap_or(0);
        let y: i64 = off.attr("y").and_then(|v| v.parse().ok()).unwrap_or(0);
        off.set_attr("x", (x + dx).to_string());
        off.set_attr("y", (y + dy).to_string());
    }
}

pub fn max_shape_id(root: &Element) -> u32 {
    let mut max = 0;
    root.walk(&mut |e| {
        if e.name == "p:cNvPr"
            && let Some(id) = e.attr("id").and_then(|v| v.parse::<u32>().ok())
        {
            max = max.max(id);
        }
    });
    max
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml::Document;
    use serde_json::json;

    struct NoMedia;
    impl MediaSink for NoMedia {
        fn add_image(&mut self, _: &str) -> Result<String> {
            Err(Error::Image("none".into()))
        }
    }

    fn render(xml: &str, data: serde_json::Value) -> (String, Report) {
        let mut doc = Document::parse_str(xml).unwrap();
        let mut report = Report::default();
        let mut media = NoMedia;
        let mut eng = Engine::new(&mut report, &mut media, false, "test".into());
        eng.render_part(&mut doc.root, &Scope::root(&data)).unwrap();
        (doc.root.to_xml(), report)
    }

    const NS: &str = r#"xmlns:a="a" xmlns:p="p" xmlns:r="r""#;

    #[test]
    fn split_runs_keep_first_run_style() {
        let xml = format!(
            r#"<p:sld {NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/></p:nvSpPr><p:txBody><a:p><a:r><a:rPr b="1"/><a:t>Hi {{{{$.na</a:t></a:r><a:r><a:rPr i="1"/><a:t>me}}}}!</a:t></a:r><a:r><a:t> and {{{{ $.x }}}} {{{{$.y}}}}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
        );
        let (out, rep) = render(&xml, json!({"name": "Bob & Co", "x": 1, "y": [1, 2]}));
        assert!(out.contains(r#"<a:r><a:rPr b="1"/><a:t>Hi Bob &amp; Co</a:t></a:r><a:r><a:rPr i="1"/><a:t>!</a:t></a:r>"#), "{out}");
        assert!(out.contains("<a:t> and 1 1, 2</a:t>"), "{out}");
        assert_eq!(rep.replacements, 3);
    }

    #[test]
    fn newline_values_become_breaks() {
        let xml = format!(
            r#"<p:sld {NS}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:rPr sz="1200"/><a:t>{{{{$.v}}}}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
        );
        let (out, _) = render(&xml, json!({"v": "a\nb"}));
        assert!(out.contains(r#"<a:t>a</a:t></a:r><a:br><a:rPr sz="1200"/></a:br><a:r><a:rPr sz="1200"/><a:t>b</a:t>"#), "{out}");
    }

    #[test]
    fn values_with_braces_are_not_reprocessed() {
        let xml = format!(
            r#"<p:sld {NS}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>{{{{$.v}}}}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#
        );
        let (out, _) = render(&xml, json!({"v": "{{$.v}}"}));
        assert!(out.contains("<a:t>{{$.v}}</a:t>"), "{out}");
    }

    #[test]
    fn group_repeat_with_direction_and_fresh_ids() {
        let xml = format!(
            r#"<p:sld {NS}><p:cSld><p:spTree><p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="g"/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="100" y="200"/><a:ext cx="1000" cy="500"/><a:chOff x="0" y="0"/><a:chExt cx="1000" cy="500"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="6" name="c"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>{{context=@.xs[*] </a:t></a:r><a:r><a:t>dir</a:t></a:r><a:r><a:t>=0 gap=10emu}}</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="7" name="v"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>{{{{@}}}}</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp></p:spTree></p:cSld></p:sld>"#
        );
        let (out, _) = render(&xml, json!({"xs": ["a", "b", "c"]}));
        let doc = Document::parse_str(&out).unwrap();
        let groups = doc.root.descendants_named("p:grpSp");
        assert_eq!(groups.len(), 3);
        let offs: Vec<_> = groups
            .iter()
            .map(|g| {
                g.path(&["p:grpSpPr", "a:xfrm", "a:off"])
                    .unwrap()
                    .attr("x")
                    .unwrap()
                    .to_string()
            })
            .collect();
        assert_eq!(offs, ["100", "1110", "2120"]);
        assert!(!out.contains("context="));
        let ids: Vec<_> = doc
            .root
            .descendants_named("p:cNvPr")
            .iter()
            .map(|e| e.attr("id").unwrap().to_string())
            .collect();
        let uniq: HashSet<_> = ids.iter().collect();
        assert_eq!(ids.len(), uniq.len(), "{ids:?}");
        assert!(out.contains("<a:t>a</a:t>") && out.contains("<a:t>c</a:t>"));
    }

    #[test]
    fn table_repeat_rows_and_height() {
        let xml = format!(
            r#"<p:sld {NS}><p:cSld><p:spTree><p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="600"/></p:xfrm><a:graphic><a:graphicData><a:tbl><a:tr h="200"><a:tc><a:txBody><a:p><a:r><a:t>{{context=$.rows[*]}}Name</a:t></a:r></a:p></a:txBody></a:tc></a:tr><a:tr h="200"><a:tc><a:txBody><a:p><a:r><a:rPr b="1"/><a:t>{{{{@.n}}}}</a:t></a:r></a:p></a:txBody></a:tc></a:tr><a:tr h="200"><a:tc><a:txBody><a:p><a:r><a:t>{{{{$.total}}}}</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>"#
        );
        let (out, _) = render(
            &xml,
            json!({"rows": [{"n": "x"}, {"n": "y"}, {"n": "z"}], "total": 3}),
        );
        assert!(out.contains("<a:t>Name</a:t>"), "{out}");
        assert_eq!(out.matches("<a:tr ").count(), 5);
        assert!(out.contains(r#"<a:rPr b="1"/><a:t>z</a:t>"#));
        assert!(out.contains("<a:t>3</a:t>"));
        assert!(out.contains(r#"cy="1000""#), "{out}");
    }

    #[test]
    fn broken_timing_is_dropped() {
        let xml = format!(
            r#"<p:sld {NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/></p:nvSpPr></p:sp></p:spTree></p:cSld><p:timing><p:spTgt spid="9"/></p:timing></p:sld>"#
        );
        let (out, rep) = render(&xml, json!({}));
        assert!(!out.contains("p:timing"));
        assert_eq!(rep.warnings.len(), 1);
    }
}
