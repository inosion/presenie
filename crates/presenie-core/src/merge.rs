//! Render a whole presentation: slide repetition, per-slide templating, notes and media.

use crate::data::{self, Scope};
use crate::error::{Error, Result};
use crate::opc::{self, Package, rel_type};
use crate::pptx::{Pptx, SlideRef};
use crate::template::{self, Engine, MediaSink, Report};
use base64::Engine as _;
use serde_json::Value;
use std::collections::HashMap;

/// Loads image bytes for a value found in the data (file path or URL).
/// `data:` URIs are decoded by the engine itself.
pub type ImageLoader<'a> = dyn Fn(&str) -> std::result::Result<Vec<u8>, String> + 'a;

#[derive(Default)]
pub struct MergeOptions<'a> {
    /// Turn every warning (missing value, bad path, …) into an error.
    pub strict: bool,
    pub image_loader: Option<&'a ImageLoader<'a>>,
}

pub struct MergeOutput {
    pub pptx: Vec<u8>,
    pub report: Report,
}

/// Merge `data` into the template, returning the rendered .pptx bytes.
pub fn merge(template: &[u8], data: &Value, opts: &MergeOptions<'_>) -> Result<MergeOutput> {
    let mut pptx = Pptx::from_bytes(template)?;
    let mut report = Report::default();
    let mut media = MediaStore::default();
    let root = Scope::root(data);

    let slides = pptx.slides()?;
    report.template_slides = slides.len();
    for (n, slide) in slides.iter().enumerate() {
        let loc = format!("slide {}", n + 1);
        let doc = pptx.pkg.xml(&slide.part)?;
        let control = doc
            .root
            .path(&["p:cSld", "p:spTree"])
            .and_then(template::slide_control);
        match control {
            None => render_slide(
                &mut pptx,
                slide,
                &root,
                &mut report,
                &mut media,
                opts,
                &loc,
                false,
            )?,
            Some((_, ctrl)) => {
                let items = match data::query(&ctrl.path, &root) {
                    Ok(v) => v,
                    Err(e) => {
                        let msg = format!("{loc}: slide repeat {}: {e}", ctrl.raw);
                        if opts.strict {
                            return Err(Error::Template(msg));
                        }
                        report.warnings.push(msg);
                        Vec::new()
                    }
                };
                let items: Vec<_> = items
                    .into_iter()
                    .take(ctrl.max.unwrap_or(usize::MAX))
                    .collect();
                log::info!(
                    "{loc}: repeating for {} item(s) of {}",
                    items.len(),
                    ctrl.path
                );
                let mut after = slide.sld_id;
                for (i, item) in items.into_iter().enumerate() {
                    let copy = pptx.duplicate_slide(slide, after)?;
                    after = copy.sld_id;
                    let loc = format!("{loc} (item {})", i + 1);
                    render_slide(
                        &mut pptx,
                        &copy,
                        &root.with(item),
                        &mut report,
                        &mut media,
                        opts,
                        &loc,
                        true,
                    )?;
                }
                pptx.remove_slide(slide)?;
            }
        }
    }
    pptx.finish()?;
    report.output_slides = pptx.slides()?.len();
    Ok(MergeOutput {
        pptx: pptx.to_bytes()?,
        report,
    })
}

#[allow(clippy::too_many_arguments)]
fn render_slide(
    pptx: &mut Pptx,
    slide: &SlideRef,
    scope: &Scope<'_>,
    report: &mut Report,
    media: &mut MediaStore,
    opts: &MergeOptions<'_>,
    loc: &str,
    is_copy: bool,
) -> Result<()> {
    let mut doc = pptx.pkg.xml(&slide.part)?;
    // remove the slide-repeat control shape
    if let Some(tree) = doc.root.path_mut(&["p:cSld", "p:spTree"])
        && let Some((idx, _)) = template::slide_control(tree)
    {
        tree.children.remove(idx);
    }
    if is_copy {
        // each slide needs its own creation id (used by co-authoring, Morph and slide reuse)
        let seed = fnv(slide.part.as_bytes()) ^ slide.sld_id;
        doc.root.walk_mut(&mut |e| {
            if e.name == "p14:creationId" {
                e.set_attr("val", (seed % 4_000_000_000 + 1).to_string());
            }
        });
    }
    render_part(pptx, &slide.part, &mut doc, scope, report, media, opts, loc)?;

    if let Some(notes) = pptx.notes_of(&slide.part)? {
        let mut ndoc = pptx.pkg.xml(&notes)?;
        render_part(
            pptx,
            &notes,
            &mut ndoc,
            scope,
            report,
            media,
            opts,
            &format!("{loc} notes"),
        )?;
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn render_part(
    pptx: &mut Pptx,
    part: &str,
    doc: &mut crate::xml::Document,
    scope: &Scope<'_>,
    report: &mut Report,
    media: &mut MediaStore,
    opts: &MergeOptions<'_>,
    loc: &str,
) -> Result<()> {
    let mut sink = PartMedia {
        pkg: &mut pptx.pkg,
        part: part.to_string(),
        store: media,
        loader: opts.image_loader,
    };
    let mut eng = Engine::new(report, &mut sink, opts.strict, loc.to_string());
    eng.render_part(&mut doc.root, scope)?;
    pptx.pkg.put_xml(part, doc);
    Ok(())
}

/// Image parts created during this render, keyed by content hash, so a repeated image is stored once.
#[derive(Default)]
struct MediaStore {
    by_hash: HashMap<(u64, usize), String>,
    by_source: HashMap<String, (Vec<u8>, &'static str)>,
}

struct PartMedia<'a, 'o> {
    pkg: &'a mut Package,
    part: String,
    store: &'a mut MediaStore,
    loader: Option<&'o ImageLoader<'o>>,
}

impl MediaSink for PartMedia<'_, '_> {
    fn add_image(&mut self, source: &str) -> Result<String> {
        let (bytes, ext) = match self.store.by_source.get(source) {
            Some(v) => v.clone(),
            None => {
                let bytes = if let Some(rest) = source.strip_prefix("data:") {
                    decode_data_uri(rest)?
                } else {
                    let loader = self.loader.ok_or_else(|| {
                        Error::Image(
                            "loading images from paths/URLs is not available here; use a data: URI"
                                .into(),
                        )
                    })?;
                    loader(source).map_err(Error::Image)?
                };
                let ext = sniff_image(&bytes)?;
                self.store
                    .by_source
                    .insert(source.to_string(), (bytes.clone(), ext));
                (bytes, ext)
            }
        };
        let key = (fnv64(&bytes), bytes.len());
        let media_part = match self.store.by_hash.get(&key) {
            Some(p) if self.pkg.has(p) => p.clone(),
            _ => {
                let p = self.pkg.unique_name("ppt/media", "image", ext);
                self.pkg.put(&p, bytes);
                self.pkg
                    .content_types
                    .ensure_default(ext, image_content_type(ext));
                self.store.by_hash.insert(key, p.clone());
                p
            }
        };
        let mut rels = self.pkg.rels(&self.part)?;
        let target = opc::relative(&self.part, &media_part);
        let id = match rels
            .rels
            .iter()
            .find(|r| r.rel_type == rel_type::IMAGE && r.target == target)
        {
            Some(r) => r.id.clone(),
            None => rels.add(rel_type::IMAGE, &target),
        };
        self.pkg.put_rels(&self.part, &rels);
        Ok(id)
    }
}

fn decode_data_uri(rest: &str) -> Result<Vec<u8>> {
    let (meta, payload) = rest
        .split_once(',')
        .ok_or_else(|| Error::Image("malformed data: URI".into()))?;
    if meta.ends_with(";base64") {
        let clean: String = payload.chars().filter(|c| !c.is_whitespace()).collect();
        base64::engine::general_purpose::STANDARD
            .decode(clean)
            .map_err(|e| Error::Image(format!("bad base64 in data: URI: {e}")))
    } else {
        Ok(payload.as_bytes().to_vec())
    }
}

/// Identify an image by its magic bytes; returns the file extension.
pub fn sniff_image(b: &[u8]) -> Result<&'static str> {
    Ok(match b {
        [0x89, b'P', b'N', b'G', ..] => "png",
        [0xFF, 0xD8, 0xFF, ..] => "jpeg",
        [b'G', b'I', b'F', b'8', ..] => "gif",
        [b'B', b'M', ..] => "bmp",
        [b'I', b'I', 0x2A, 0x00, ..] | [b'M', b'M', 0x00, 0x2A, ..] => "tiff",
        [0x01, 0x00, 0x00, 0x00, ..] if b.len() > 44 && &b[40..44] == b" EMF" => "emf",
        [0xD7, 0xCD, 0xC6, 0x9A, ..] => "wmf",
        _ => {
            let head = String::from_utf8_lossy(&b[..b.len().min(512)]).to_ascii_lowercase();
            if head.contains("<svg") {
                return Err(Error::Image(
                    "SVG images are not supported; supply a PNG or JPEG".into(),
                ));
            }
            if b.len() > 12 && &b[0..4] == b"RIFF" && &b[8..12] == b"WEBP" {
                return Err(Error::Image("WebP images are not supported by all PowerPoint versions; supply a PNG or JPEG".into()));
            }
            return Err(Error::Image(
                "unrecognised image format (supported: png, jpeg, gif, bmp, tiff, emf, wmf)".into(),
            ));
        }
    })
}

pub fn image_content_type(ext: &str) -> &'static str {
    match ext {
        "png" => "image/png",
        "jpeg" | "jpg" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" => "image/bmp",
        "tiff" => "image/tiff",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf",
        _ => "application/octet-stream",
    }
}

fn fnv64(b: &[u8]) -> u64 {
    let mut h: u64 = 0xcbf29ce484222325;
    for x in b {
        h ^= *x as u64;
        h = h.wrapping_mul(0x100000001b3);
    }
    h
}

fn fnv(b: &[u8]) -> u32 {
    (fnv64(b) & 0xffff_ffff) as u32
}
