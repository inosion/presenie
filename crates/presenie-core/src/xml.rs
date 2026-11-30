//! A small, lossless XML DOM for OOXML parts.
//!
//! Namespaces are *not* resolved: element and attribute names are stored verbatim
//! (`a:t`, `r:id`, `xmlns:p14`). OOXML parts use stable prefixes, and working on the
//! raw names means a parse→serialize round trip keeps every namespace declaration,
//! `mc:Ignorable` list and extension block exactly as PowerPoint wrote it.

use crate::error::{Error, Result};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

#[derive(Debug, Clone, PartialEq)]
pub enum Node {
    Element(Element),
    Text(String),
    CData(String),
    Comment(String),
    /// Processing instruction (raw contents between `<?` and `?>`).
    PI(String),
}

#[derive(Debug, Clone, PartialEq, Default)]
pub struct Element {
    pub name: String,
    pub attrs: Vec<(String, String)>,
    pub children: Vec<Node>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Document {
    /// Raw XML declaration contents (e.g. `version="1.0" encoding="UTF-8" standalone="yes"`).
    pub decl: Option<String>,
    pub prolog: Vec<Node>,
    pub root: Element,
}

impl Element {
    pub fn new(name: impl Into<String>) -> Self {
        Element {
            name: name.into(),
            attrs: Vec::new(),
            children: Vec::new(),
        }
    }

    pub fn with_attr(mut self, k: &str, v: impl Into<String>) -> Self {
        self.set_attr(k, v);
        self
    }

    pub fn with_child(mut self, child: Element) -> Self {
        self.children.push(Node::Element(child));
        self
    }

    /// Local part of the element name (`a:t` → `t`).
    pub fn local(&self) -> &str {
        local_name(&self.name)
    }

    pub fn is(&self, name: &str) -> bool {
        self.name == name
    }

    pub fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(k, _)| k == name)
            .map(|(_, v)| v.as_str())
    }

    pub fn set_attr(&mut self, name: &str, value: impl Into<String>) {
        let value = value.into();
        if let Some(slot) = self.attrs.iter_mut().find(|(k, _)| k == name) {
            slot.1 = value;
        } else {
            self.attrs.push((name.to_string(), value));
        }
    }

    pub fn remove_attr(&mut self, name: &str) -> Option<String> {
        let idx = self.attrs.iter().position(|(k, _)| k == name)?;
        Some(self.attrs.remove(idx).1)
    }

    pub fn elements(&self) -> impl Iterator<Item = &Element> {
        self.children.iter().filter_map(|n| match n {
            Node::Element(e) => Some(e),
            _ => None,
        })
    }

    pub fn elements_mut(&mut self) -> impl Iterator<Item = &mut Element> {
        self.children.iter_mut().filter_map(|n| match n {
            Node::Element(e) => Some(e),
            _ => None,
        })
    }

    pub fn child(&self, name: &str) -> Option<&Element> {
        self.elements().find(|e| e.name == name)
    }

    pub fn child_mut(&mut self, name: &str) -> Option<&mut Element> {
        self.elements_mut().find(|e| e.name == name)
    }

    /// Follow a path of direct child names.
    pub fn path(&self, path: &[&str]) -> Option<&Element> {
        let mut cur = self;
        for p in path {
            cur = cur.child(p)?;
        }
        Some(cur)
    }

    pub fn path_mut(&mut self, path: &[&str]) -> Option<&mut Element> {
        let mut cur = self;
        for p in path {
            cur = cur.child_mut(p)?;
        }
        Some(cur)
    }

    /// Get (or create, appended) a direct child.
    pub fn child_or_insert(&mut self, name: &str) -> &mut Element {
        let idx = match self
            .children
            .iter()
            .position(|n| matches!(n, Node::Element(e) if e.name == name))
        {
            Some(i) => i,
            None => {
                self.children.push(Node::Element(Element::new(name)));
                self.children.len() - 1
            }
        };
        match &mut self.children[idx] {
            Node::Element(e) => e,
            _ => unreachable!(),
        }
    }

    /// Remove all direct child elements matching the predicate; returns how many were removed.
    pub fn remove_children(&mut self, mut pred: impl FnMut(&Element) -> bool) -> usize {
        let before = self.children.len();
        self.children
            .retain(|n| !matches!(n, Node::Element(e) if pred(e)));
        before - self.children.len()
    }

    /// Visit every descendant element (pre-order, including self).
    pub fn walk<'a>(&'a self, f: &mut impl FnMut(&'a Element)) {
        f(self);
        for c in self.elements() {
            c.walk(f);
        }
    }

    pub fn walk_mut(&mut self, f: &mut impl FnMut(&mut Element)) {
        f(self);
        for c in self.elements_mut() {
            c.walk_mut(f);
        }
    }

    /// All descendants (not including self) with a given name.
    pub fn descendants_named<'a>(&'a self, name: &str) -> Vec<&'a Element> {
        let mut out = Vec::new();
        for c in self.elements() {
            c.walk(&mut |e| {
                if e.name == name {
                    out.push(e)
                }
            });
        }
        out
    }

    pub fn find_descendant(&self, name: &str) -> Option<&Element> {
        for c in self.elements() {
            if c.name == name {
                return Some(c);
            }
            if let Some(f) = c.find_descendant(name) {
                return Some(f);
            }
        }
        None
    }

    pub fn find_descendant_mut(&mut self, name: &str) -> Option<&mut Element> {
        for c in self.elements_mut() {
            if c.name == name {
                return Some(c);
            }
            if let Some(f) = c.find_descendant_mut(name) {
                return Some(f);
            }
        }
        None
    }

    /// Concatenated text content of all text nodes below this element.
    pub fn text(&self) -> String {
        let mut s = String::new();
        fn rec(e: &Element, s: &mut String) {
            for c in &e.children {
                match c {
                    Node::Text(t) | Node::CData(t) => s.push_str(t),
                    Node::Element(e) => rec(e, s),
                    _ => {}
                }
            }
        }
        rec(self, &mut s);
        s
    }

    /// Replace all children with a single text node.
    pub fn set_text(&mut self, text: impl Into<String>) {
        self.children.clear();
        let t = text.into();
        if !t.is_empty() {
            self.children.push(Node::Text(t));
        }
    }

    pub fn to_xml(&self) -> String {
        let mut s = String::new();
        write_element(self, &mut s);
        s
    }
}

pub fn local_name(name: &str) -> &str {
    match name.rfind(':') {
        Some(i) => &name[i + 1..],
        None => name,
    }
}

impl Document {
    pub fn parse(bytes: &[u8]) -> Result<Document> {
        parse_document(bytes)
    }

    pub fn parse_str(s: &str) -> Result<Document> {
        parse_document(s.as_bytes())
    }

    pub fn to_bytes(&self) -> Vec<u8> {
        self.to_string().into_bytes()
    }
}

impl std::fmt::Display for Document {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let mut s = String::new();
        if let Some(d) = &self.decl {
            s.push_str("<?xml ");
            s.push_str(d);
            s.push_str("?>\r\n");
        }
        for n in &self.prolog {
            write_node(n, &mut s);
        }
        write_element(&self.root, &mut s);
        f.write_str(&s)
    }
}

fn parse_err(e: impl std::fmt::Display) -> Error {
    Error::Xml(e.to_string())
}

fn start_to_element(start: &BytesStart) -> Result<Element> {
    let name = start.name().as_ref().to_string();
    let mut attrs = Vec::new();
    for a in start.attributes().with_checks(false) {
        let a = a.map_err(parse_err)?;
        let k = a.key.as_ref().to_string();
        let v = unescape(&a.value)?;
        attrs.push((k, v));
    }
    Ok(Element {
        name,
        attrs,
        children: Vec::new(),
    })
}

fn unescape(raw: &str) -> Result<String> {
    if !raw.contains('&') {
        return Ok(raw.to_string());
    }
    quick_xml::escape::unescape(raw)
        .map(|c| c.into_owned())
        .map_err(parse_err)
}

fn parse_document(bytes: &[u8]) -> Result<Document> {
    // Strip a UTF-8 BOM if present.
    let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(bytes);
    let mut reader = Reader::from_reader(bytes);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;

    let mut decl = None;
    let mut prolog = Vec::new();
    let mut stack: Vec<Element> = Vec::new();
    let mut root: Option<Element> = None;
    let mut buf = Vec::new();

    let push_node = |stack: &mut Vec<Element>, prolog: &mut Vec<Node>, node: Node| {
        if let Some(top) = stack.last_mut() {
            top.children.push(node);
        } else if !matches!(&node, Node::Text(t) if t.trim().is_empty()) {
            prolog.push(node);
        }
    };

    loop {
        let ev = reader.read_event_into(&mut buf).map_err(parse_err)?;
        match ev {
            Event::Decl(d) => {
                let raw: &str = &d;
                decl = Some(raw.trim().trim_start_matches("xml").trim().to_string());
            }
            Event::Start(s) => {
                stack.push(start_to_element(&s)?);
            }
            Event::Empty(s) => {
                let el = start_to_element(&s)?;
                if stack.is_empty() {
                    root = Some(el);
                } else {
                    push_node(&mut stack, &mut prolog, Node::Element(el));
                }
            }
            Event::End(_) => {
                let el = stack
                    .pop()
                    .ok_or_else(|| Error::Xml("unbalanced end tag".into()))?;
                if let Some(parent) = stack.last_mut() {
                    parent.children.push(Node::Element(el));
                } else {
                    root = Some(el);
                }
            }
            Event::Text(t) => {
                let raw: &str = &t;
                let s = unescape(raw)?;
                // merge adjacent text nodes
                if let Some(top) = stack.last_mut()
                    && let Some(Node::Text(prev)) = top.children.last_mut()
                {
                    prev.push_str(&s);
                    continue;
                }
                push_node(&mut stack, &mut prolog, Node::Text(s));
            }
            Event::GeneralRef(r) => {
                let name: &str = &r;
                let s = unescape(&format!("&{name};"))?;
                if let Some(top) = stack.last_mut() {
                    if let Some(Node::Text(prev)) = top.children.last_mut() {
                        prev.push_str(&s);
                    } else {
                        top.children.push(Node::Text(s));
                    }
                }
            }
            Event::CData(c) => {
                let s = c.into_inner().into_owned();
                push_node(&mut stack, &mut prolog, Node::CData(s));
            }
            Event::Comment(c) => {
                let s = c.into_inner().into_owned();
                push_node(&mut stack, &mut prolog, Node::Comment(s));
            }
            Event::PI(p) => {
                let s = p.into_inner().into_owned();
                push_node(&mut stack, &mut prolog, Node::PI(s));
            }
            Event::DocType(_) => {}
            Event::Eof => break,
        }
        buf.clear();
    }
    if !stack.is_empty() {
        return Err(Error::Xml("unexpected end of document".into()));
    }
    let root = root.ok_or_else(|| Error::Xml("document has no root element".into()))?;
    Ok(Document { decl, prolog, root })
}

pub fn escape_text(s: &str, out: &mut String) {
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            // XML 1.0 forbids most C0 controls; drop them rather than emit invalid XML.
            c if (c as u32) < 0x20 && c != '\t' && c != '\n' && c != '\r' => {}
            c => out.push(c),
        }
    }
}

pub fn escape_attr(s: &str, out: &mut String) {
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            '\t' => out.push_str("&#9;"),
            c if (c as u32) < 0x20 => {}
            c => out.push(c),
        }
    }
}

fn write_node(n: &Node, out: &mut String) {
    match n {
        Node::Element(e) => write_element(e, out),
        Node::Text(t) => escape_text(t, out),
        Node::CData(t) => {
            out.push_str("<![CDATA[");
            out.push_str(t);
            out.push_str("]]>");
        }
        Node::Comment(t) => {
            out.push_str("<!--");
            out.push_str(t);
            out.push_str("-->");
        }
        Node::PI(t) => {
            out.push_str("<?");
            out.push_str(t);
            out.push_str("?>");
        }
    }
}

fn write_element(e: &Element, out: &mut String) {
    out.push('<');
    out.push_str(&e.name);
    for (k, v) in &e.attrs {
        out.push(' ');
        out.push_str(k);
        out.push_str("=\"");
        escape_attr(v, out);
        out.push('"');
    }
    if e.children.is_empty() {
        out.push_str("/>");
        return;
    }
    out.push('>');
    for c in &e.children {
        write_node(c, out);
    }
    out.push_str("</");
    out.push_str(&e.name);
    out.push('>');
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn roundtrip_preserves_prefixes_and_whitespace() {
        let src = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="urn:a" xmlns:p="urn:p"><a:t> </a:t><a:t>M &amp; F &lt;x&gt;</a:t><a:br/><x y="a&quot;b"/></p:sld>"#;
        let d = Document::parse_str(src).unwrap();
        assert_eq!(d.root.name, "p:sld");
        assert_eq!(d.root.elements().next().unwrap().text(), " ");
        let out = d.to_string();
        assert!(out.contains("<a:t> </a:t>"));
        assert!(out.contains("M &amp; F &lt;x&gt;"));
        assert!(out.contains(r#"y="a&quot;b""#));
        assert_eq!(Document::parse_str(&out).unwrap(), d);
    }

    #[test]
    fn numeric_references_decode() {
        let d = Document::parse_str("<r><t>a&#x2019;b&#8211;c</t></r>").unwrap();
        assert_eq!(d.root.text(), "a\u{2019}b\u{2013}c");
    }
}
