//! # presenie-core
//!
//! Render PowerPoint templates with JSON / YAML data.
//!
//! ```text
//! {{ $.title }}                 text from the data root (JSONPath, RFC 9535)
//! {{ @.name }}                  text from the current repeat item
//! {context=$.items[*]}          (text box on a slide) repeat the slide per item
//! {context=@.rows[*]}           (first cell of a table row) repeat the next row per item
//! {context=@.xs[*] dir=0 gap=6pt}  (text box in a group) repeat the group in a direction
//! alt text {{ @.photo }}        replace a picture (file, URL or data: URI)
//! ```
//!
//! The engine edits the OOXML directly, so every style, effect and extension survives.

pub mod check;
pub mod data;
pub mod error;
pub mod inspect;
pub mod merge;
pub mod opc;
pub mod pptx;
pub mod resize;
pub mod template;
pub mod xml;

pub use data::{DataFormat, parse_data};
pub use error::{Error, Result};
pub use merge::{MergeOptions, MergeOutput, merge};
pub use template::Report;

pub const VERSION: &str = env!("CARGO_PKG_VERSION");

/// Re-save a package through the engine without data (normalises and drops orphaned parts).
pub fn roundtrip(template: &[u8]) -> Result<Vec<u8>> {
    let mut p = pptx::Pptx::from_bytes(template)?;
    p.finish()?;
    p.to_bytes()
}
