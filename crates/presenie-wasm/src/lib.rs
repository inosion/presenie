//! WebAssembly bindings for the PowerPoint add-in (and any browser / Node user).
//!
//! ```js
//! import init, { merge, inspect, check, version } from "./pkg/presenie_wasm.js";
//! await init();
//! const { pptx, report } = merge(templateBytes, dataText, "auto", false, images);
//! ```

use presenie_core::data::DataFormat;
use presenie_core::{MergeOptions, check as core_check, inspect as core_inspect};
use std::collections::HashMap;
use wasm_bindgen::prelude::*;

fn err(e: impl std::fmt::Display) -> JsError {
    JsError::new(&e.to_string())
}

#[wasm_bindgen]
pub fn version() -> String {
    presenie_core::VERSION.to_string()
}

/// Merge data into a template.
///
/// * `template` – .pptx bytes
/// * `data` – JSON or YAML text
/// * `format` – "json", "yaml" or "auto"
/// * `strict` – fail on warnings
/// * `images` – optional object mapping image references used in the data (file names / URLs)
///   to their bytes (`Uint8Array`), for images that are not `data:` URIs.
///
/// Returns `{ pptx: Uint8Array, report: object }`.
#[wasm_bindgen]
pub fn merge(
    template: &[u8],
    data: &str,
    format: &str,
    strict: bool,
    images: JsValue,
) -> Result<JsValue, JsError> {
    let fmt: DataFormat = format.parse().map_err(err)?;
    let value = presenie_core::parse_data(data, fmt).map_err(err)?;

    let mut map: HashMap<String, Vec<u8>> = HashMap::new();
    if images.is_object() {
        let obj: js_sys::Object = images.unchecked_into();
        for entry in js_sys::Object::entries(&obj).iter() {
            let pair: js_sys::Array = entry.unchecked_into();
            if let Some(k) = pair.get(0).as_string() {
                let bytes = js_sys::Uint8Array::new(&pair.get(1)).to_vec();
                map.insert(k, bytes);
            }
        }
    }
    let loader = |src: &str| -> Result<Vec<u8>, String> {
        map.get(src).cloned().ok_or_else(|| {
            format!("image `{src}` was not supplied (pass it in `images` or use a data: URI)")
        })
    };
    let opts = MergeOptions {
        strict,
        image_loader: Some(&loader),
    };
    let out = presenie_core::merge(template, &value, &opts).map_err(err)?;

    let result = js_sys::Object::new();
    js_sys::Reflect::set(
        &result,
        &"pptx".into(),
        &js_sys::Uint8Array::from(out.pptx.as_slice()).into(),
    )
    .map_err(|_| JsError::new("cannot build result"))?;
    let report = serde_json::to_string(&out.report).map_err(err)?;
    js_sys::Reflect::set(
        &result,
        &"report".into(),
        &js_sys::JSON::parse(&report).map_err(|_| JsError::new("report"))?,
    )
    .map_err(|_| JsError::new("cannot build result"))?;
    Ok(result.into())
}

/// Describe a template (slides, fields, repeat controls) as a JSON object.
#[wasm_bindgen]
pub fn inspect(template: &[u8]) -> Result<JsValue, JsError> {
    let info = core_inspect::inspect(template).map_err(err)?;
    let s = serde_json::to_string(&info).map_err(err)?;
    js_sys::JSON::parse(&s).map_err(|_| JsError::new("inspect: JSON"))
}

/// Validate a .pptx; returns an array of `{ part, message }` issues (empty = OK).
#[wasm_bindgen]
pub fn check(pptx: &[u8]) -> Result<JsValue, JsError> {
    let issues = core_check::check(pptx).map_err(err)?;
    let s = serde_json::to_string(&issues).map_err(err)?;
    js_sys::JSON::parse(&s).map_err(|_| JsError::new("check: JSON"))
}
