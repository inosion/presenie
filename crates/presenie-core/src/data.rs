//! Data loading (JSON / YAML) and template expressions.

use crate::error::{Error, Result};
use regex::Regex;
use serde_json::Value;
use serde_json_path::JsonPath;
use std::sync::LazyLock;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DataFormat {
    Json,
    Yaml,
    /// JSON if it parses as JSON, otherwise YAML.
    Auto,
}

impl std::str::FromStr for DataFormat {
    type Err = String;
    fn from_str(s: &str) -> std::result::Result<Self, String> {
        match s.to_ascii_lowercase().as_str() {
            "json" => Ok(DataFormat::Json),
            "yaml" | "yml" => Ok(DataFormat::Yaml),
            "auto" => Ok(DataFormat::Auto),
            o => Err(format!("unknown data format `{o}` (json, yaml, auto)")),
        }
    }
}

impl DataFormat {
    pub fn from_path(path: &str) -> DataFormat {
        let p = path.to_ascii_lowercase();
        if p.ends_with(".json") {
            DataFormat::Json
        } else if p.ends_with(".yaml") || p.ends_with(".yml") {
            DataFormat::Yaml
        } else {
            DataFormat::Auto
        }
    }
}

pub fn parse_data(text: &str, format: DataFormat) -> Result<Value> {
    let text = text.trim_start_matches('\u{feff}');
    match format {
        DataFormat::Json => {
            serde_json::from_str(text).map_err(|e| Error::Data(format!("invalid JSON: {e}")))
        }
        DataFormat::Yaml => parse_yaml(text),
        DataFormat::Auto => match serde_json::from_str(text) {
            Ok(v) => Ok(v),
            Err(_) => parse_yaml(text),
        },
    }
}

fn parse_yaml(text: &str) -> Result<Value> {
    // A file of several YAML documents is treated as the last non-empty document,
    // so a leading `---` separator works the same as none.
    let mut last = None;
    for doc in serde_yaml::Deserializer::from_str(text) {
        let v: Value = serde::Deserialize::deserialize(doc)
            .map_err(|e| Error::Data(format!("invalid YAML: {e}")))?;
        if !v.is_null() {
            last = Some(v);
        }
    }
    Ok(last.unwrap_or(Value::Null))
}

/// Normalize text typed into PowerPoint so it can be parsed as an expression:
/// autocorrect turns quotes into curly quotes, and spaces may be non-breaking.
pub fn normalize_expr(s: &str) -> String {
    s.chars()
        .map(|c| match c {
            '\u{2018}' | '\u{2019}' | '\u{201A}' | '\u{201B}' | '\u{2032}' => '\'',
            '\u{201C}' | '\u{201D}' | '\u{201E}' | '\u{201F}' | '\u{2033}' => '"',
            '\u{00A0}' | '\u{2007}' | '\u{202F}' | '\u{2009}' | '\u{200A}' => ' ',
            '\u{200B}' | '\u{FEFF}' => '\0',
            c => c,
        })
        .filter(|c| *c != '\0')
        .collect::<String>()
        .trim()
        .to_string()
}

/// The data a template is evaluated against: the document root and the current loop item.
#[derive(Clone, Copy)]
pub struct Scope<'a> {
    pub root: &'a Value,
    pub current: Option<&'a Value>,
}

impl<'a> Scope<'a> {
    pub fn root(root: &'a Value) -> Self {
        Scope {
            root,
            current: None,
        }
    }
    pub fn with(&self, current: &'a Value) -> Scope<'a> {
        Scope {
            root: self.root,
            current: Some(current),
        }
    }
}

/// Is this text something we treat as a data expression? (`$…` or `@…`)
pub fn is_expression(expr: &str) -> bool {
    let e = normalize_expr(expr);
    e.starts_with('$') || e.starts_with('@')
}

/// Evaluate a `$…` / `@…` JSONPath expression, returning the matched nodes.
///
/// `@` refers to the current loop item (falling back to the root when outside a loop).
pub fn query<'a>(expr: &str, scope: &Scope<'a>) -> Result<Vec<&'a Value>> {
    let expr = normalize_expr(expr);
    let (target, path) = if let Some(rest) = expr.strip_prefix('@') {
        (scope.current.unwrap_or(scope.root), format!("${rest}"))
    } else if expr.starts_with('$') {
        (scope.root, expr.clone())
    } else {
        return Err(Error::JsonPath {
            path: expr,
            message: "expressions must start with `$` or `@`".into(),
        });
    };
    let jp = JsonPath::parse(&path).or_else(|e| {
        // Common legacy (Goessner / Jayway) syntax: `.length()` style functions are not
        // supported, but `$.a.b[?(@.x == 1)]` parses fine. Try a lenient rewrite of `$..x[n]`
        // etc. Fall back to the original error.
        lenient(&path).ok_or(e)
    });
    let jp = jp.map_err(|e| Error::JsonPath {
        path: expr.clone(),
        message: e.to_string(),
    })?;
    Ok(jp.query(target).all())
}

fn lenient(path: &str) -> Option<JsonPath> {
    // `$.a.0` → `$.a[0]`
    static DOT_INDEX: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\.(\d+)").unwrap());
    let rewritten = DOT_INDEX.replace_all(path, "[$1]");
    if rewritten != path {
        return JsonPath::parse(&rewritten).ok();
    }
    None
}

/// Render a value as slide text.
pub fn to_text(v: &Value) -> String {
    match v {
        Value::Null => String::new(),
        Value::String(s) => s.clone(),
        Value::Bool(b) => b.to_string(),
        Value::Number(n) => n.to_string(),
        // a list of plain values reads naturally as "a, b, c"
        Value::Array(a) if a.iter().all(|v| !v.is_object() && !v.is_array()) => {
            a.iter().map(to_text).collect::<Vec<_>>().join(", ")
        }
        other => other.to_string(),
    }
}

/// Render the result of a query: several matches are joined with ", ".
pub fn render(values: &[&Value]) -> String {
    values
        .iter()
        .map(|v| to_text(v))
        .collect::<Vec<_>>()
        .join(", ")
}

/// A loop / control tag: `{context=$.path dir=90 gap=6pt}`.
#[derive(Debug, Clone, PartialEq)]
pub struct Control {
    /// The exact control text as found (for removal).
    pub raw: String,
    pub path: String,
    /// Direction in degrees for group repetition (0 = right, 90 = down).
    pub dir: Option<f64>,
    /// Gap between repeated groups in EMU.
    pub gap_emu: Option<i64>,
    /// Optional cap on iterations.
    pub max: Option<usize>,
}

static CONTROL_START: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\{\s*context\s*=").unwrap());
static OPTION_TAIL: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r"(?i)\s+(dir|gap|max)\s*=\s*(-?\d+(?:\.\d+)?)\s*(pt|mm|cm|in|px|emu)?\s*$").unwrap()
});

/// Find the first control tag in `text`.
pub fn find_control(text: &str) -> Option<Control> {
    // `\s` is Unicode-aware, so non-breaking spaces typed in PowerPoint match too.
    let text_n = text;
    let m = CONTROL_START.find(text_n)?;
    // scan to the matching close brace, honouring nesting and quotes
    let body_start = m.end();
    let mut depth = 1;
    let mut quote: Option<char> = None;
    let mut end = None;
    for (i, c) in text_n[body_start..].char_indices() {
        match (quote, c) {
            (Some(q), c) if c == q => quote = None,
            (Some(_), _) => {}
            (None, '\'' | '"') => quote = Some(c),
            (None, '{') => depth += 1,
            (None, '}') => {
                depth -= 1;
                if depth == 0 {
                    end = Some(body_start + i);
                    break;
                }
            }
            _ => {}
        }
    }
    let end = end?;
    let raw = text_n[m.start()..=end].to_string();
    let mut body = text_n[body_start..end].trim().to_string();
    let (mut dir, mut gap, mut max) = (None, None, None);
    while let Some(c) = OPTION_TAIL.captures(&body) {
        let key = c[1].to_ascii_lowercase();
        let num: f64 = c[2].parse().ok()?;
        match key.as_str() {
            "dir" => dir = Some(num),
            "gap" => gap = Some(to_emu(num, c.get(3).map(|u| u.as_str()).unwrap_or("pt"))),
            "max" => max = Some(num.max(0.0) as usize),
            _ => {}
        }
        let cut = c.get(0).unwrap().start();
        body.truncate(cut);
    }
    Some(Control {
        raw,
        path: normalize_expr(&body),
        dir,
        gap_emu: gap,
        max,
    })
}

pub fn to_emu(v: f64, unit: &str) -> i64 {
    let f = match unit.to_ascii_lowercase().as_str() {
        "emu" => 1.0,
        "mm" => 36_000.0,
        "cm" => 360_000.0,
        "in" => 914_400.0,
        "px" => 9_525.0,
        _ => 12_700.0, // pt
    };
    (v * f).round() as i64
}

/// `{{ expr }}` placeholders.
pub static PLACEHOLDER: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\{\{(.*?)\}\}").unwrap());

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn controls() {
        let c = find_control("{context=$.pets[*]}").unwrap();
        assert_eq!(c.path, "$.pets[*]");
        assert_eq!(c.dir, None);
        let c = find_control("x {context=@.food[*] dir=90 gap=2}Food").unwrap();
        assert_eq!(c.path, "@.food[*]");
        assert_eq!(c.dir, Some(90.0));
        assert_eq!(c.gap_emu, Some(2 * 12_700));
        assert_eq!(c.raw, "{context=@.food[*] dir=90 gap=2}");
        let c =
            find_control("{ context = $.pets[?(@.type == ‘dog’)] gap=5mm dir=0 max=2 }").unwrap();
        assert_eq!(c.path, "$.pets[?(@.type == 'dog')]");
        assert_eq!(c.gap_emu, Some(180_000));
        assert_eq!(c.max, Some(2));
        assert!(find_control("{{ $.x }}").is_none());
    }

    #[test]
    fn queries() {
        let root = json!({"meta": 1.5, "pets": [{"name": "Harry", "type": "Dog", "food": ["a", "b"]}, {"name": "Fudge", "type": "dog", "food": []}]});
        let s = Scope::root(&root);
        assert_eq!(render(&query("$.meta", &s).unwrap()), "1.5");
        let pets = query("$.pets[*]", &s).unwrap();
        assert_eq!(pets.len(), 2);
        let s2 = s.with(pets[0]);
        assert_eq!(render(&query("@.name", &s2).unwrap()), "Harry");
        assert_eq!(render(&query("@.food[*]", &s2).unwrap()), "a, b");
        assert_eq!(render(&query("@", &s2.with(&json!("x"))).unwrap()), "x");
        assert_eq!(
            render(&query("$.pets[?(@.type == “dog”)].name", &s).unwrap()),
            "Fudge"
        );
        assert_eq!(render(&query("$.pets.0.name", &s).unwrap()), "Harry");
    }

    #[test]
    fn yaml_and_json() {
        let v = parse_data("---\npets:\n- name: a\n", DataFormat::Auto).unwrap();
        assert_eq!(v["pets"][0]["name"], "a");
        let v = parse_data("{\"a\": 1}", DataFormat::Auto).unwrap();
        assert_eq!(v["a"], 1);
    }
}
