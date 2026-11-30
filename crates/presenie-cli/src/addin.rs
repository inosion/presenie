//! `presenie addin …`: everything needed to run the PowerPoint add-in, in this one binary.
//!
//! Office loads add-ins only over HTTPS (even from localhost). The hosted build lives on
//! GitHub Pages; `serve` is for running it locally (development, air-gapped or corporate use).

use anyhow::{Context, Result, bail};
use std::io::{BufRead, BufReader, Write};
use std::net::{TcpListener, TcpStream};
use std::path::{Component, Path, PathBuf};
use std::sync::Arc;

/// The manifest as published (points at GitHub Pages).
pub const MANIFEST: &str = include_str!("../../../addin/manifest.xml");
pub const HOSTED_BASE: &str = "https://inosion.github.io/presenie/addin";
const HOSTED_ORIGIN: &str = "https://inosion.github.io";
const ADDIN_ID: &str = "9878c569-0ca0-40d2-bfee-bf126e86502f";
const DEV_ADDIN_ID: &str = "9878c569-0ca0-40d2-bfee-bf126e86502e";

/// The manifest rewritten to load the add-in from `base` (e.g. `https://localhost:3000`).
pub fn manifest_for(base: &str) -> Result<String> {
    let base = base.trim_end_matches('/');
    if !base.starts_with("https://") {
        bail!("Office only loads add-ins over https; got `{base}`");
    }
    if base == HOSTED_BASE {
        return Ok(MANIFEST.to_string());
    }
    let origin = origin_of(base);
    Ok(MANIFEST
        .replace(HOSTED_BASE, base)
        .replace(
            &format!("<AppDomain>{HOSTED_ORIGIN}</AppDomain>"),
            &format!("<AppDomain>{origin}</AppDomain>"),
        )
        // a different id lets the local and hosted add-ins be installed side by side
        .replace(ADDIN_ID, DEV_ADDIN_ID)
        .replace(
            r#"<DisplayName DefaultValue="Presenie"/>"#,
            r#"<DisplayName DefaultValue="Presenie (local)"/>"#,
        ))
}

fn origin_of(url: &str) -> String {
    let after = url.find("://").map(|i| i + 3).unwrap_or(0);
    match url[after..].find('/') {
        Some(i) => url[..after + i].to_string(),
        None => url.to_string(),
    }
}

/// Where the add-in files are: `--dir`, next to the executable, or ./addin.
pub fn find_dir(explicit: Option<PathBuf>) -> Result<PathBuf> {
    let mut candidates = Vec::new();
    if let Some(d) = explicit {
        candidates.push(d);
    } else {
        if let Ok(exe) = std::env::current_exe()
            && let Some(p) = exe.parent()
        {
            candidates.push(p.join("addin"));
        }
        candidates.push(PathBuf::from("addin"));
    }
    for c in &candidates {
        if c.join("taskpane.html").exists() {
            if !c.join("pkg/presenie_wasm_bg.wasm").exists() {
                bail!(
                    "{} has no WebAssembly build (pkg/); run `cargo xtask wasm` first",
                    c.display()
                );
            }
            return Ok(c.clone());
        }
    }
    bail!(
        "add-in files not found (looked in {}); pass --dir, or use the release archive which ships an addin/ folder",
        candidates
            .iter()
            .map(|c| c.display().to_string())
            .collect::<Vec<_>>()
            .join(", ")
    )
}

fn home() -> Result<PathBuf> {
    std::env::var_os("HOME")
        .or_else(|| std::env::var_os("USERPROFILE"))
        .map(PathBuf::from)
        .context("cannot find the home directory")
}

/// Load or create the self-signed localhost certificate.
fn dev_cert() -> Result<(PathBuf, Vec<u8>, Vec<u8>)> {
    let dir = home()?.join(".presenie").join("dev-certs");
    let crt = dir.join("localhost.crt");
    let key = dir.join("localhost.key");
    if !crt.exists() || !key.exists() {
        std::fs::create_dir_all(&dir)?;
        let ck = rcgen::generate_simple_self_signed(vec!["localhost".into(), "127.0.0.1".into()])
            .context("cannot create a localhost certificate")?;
        std::fs::write(&crt, ck.cert.pem())?;
        std::fs::write(&key, ck.signing_key.serialize_pem())?;
        eprintln!("created {}", crt.display());
    }
    Ok((crt.clone(), std::fs::read(&crt)?, std::fs::read(&key)?))
}

pub fn trust_hint(crt: &Path) -> String {
    let c = crt.display();
    if cfg!(target_os = "macos") {
        format!(
            "sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain {c}"
        )
    } else if cfg!(windows) {
        format!("certutil -user -addstore Root \"{c}\"")
    } else {
        format!(
            "sudo cp {c} /usr/local/share/ca-certificates/presenie-localhost.crt && sudo update-ca-certificates"
        )
    }
}

/// Serve the add-in directory over HTTPS on localhost.
pub fn serve(dir: &Path, port: u16) -> Result<()> {
    let (crt_path, crt, key) = dev_cert()?;
    let certs: Vec<rustls::pki_types::CertificateDer<'static>> =
        rustls_pemfile_certs(&crt).context("bad certificate file")?;
    let key = rustls_pemfile_key(&key).context("bad key file")?;
    let provider = Arc::new(rustls::crypto::ring::default_provider());
    let config = rustls::ServerConfig::builder_with_provider(provider)
        .with_safe_default_protocol_versions()?
        .with_no_client_auth()
        .with_single_cert(certs, key)?;
    let config = Arc::new(config);

    let base = format!("https://localhost:{port}");
    let listener = TcpListener::bind(("127.0.0.1", port))
        .with_context(|| format!("cannot listen on port {port}"))?;
    eprintln!("Serving {} at {base}/taskpane.html", dir.display());
    eprintln!(
        "Manifest for this server: {base}/manifest.xml  (or `presenie addin install --local`)"
    );
    eprintln!(
        "If Office rejects the certificate, trust it once:\n  {}",
        trust_hint(&crt_path)
    );
    let dir = Arc::new(dir.to_path_buf());
    let manifest = Arc::new(manifest_for(&base)?);
    for stream in listener.incoming() {
        let Ok(stream) = stream else { continue };
        let (config, dir, manifest) = (config.clone(), dir.clone(), manifest.clone());
        std::thread::spawn(move || {
            if let Err(e) = handle(stream, config, &dir, &manifest) {
                log::debug!("connection: {e:#}");
            }
        });
    }
    Ok(())
}

fn handle(
    tcp: TcpStream,
    config: Arc<rustls::ServerConfig>,
    dir: &Path,
    manifest: &str,
) -> Result<()> {
    tcp.set_read_timeout(Some(std::time::Duration::from_secs(30)))?;
    let conn = rustls::ServerConnection::new(config)?;
    let mut tls = rustls::StreamOwned::new(conn, tcp);
    let mut reader = BufReader::new(&mut tls);
    let mut request_line = String::new();
    reader.read_line(&mut request_line)?;
    loop {
        let mut h = String::new();
        if reader.read_line(&mut h)? == 0 || h == "\r\n" || h == "\n" {
            break;
        }
    }
    let mut parts = request_line.split_whitespace();
    let method = parts.next().unwrap_or("");
    let raw_path = parts.next().unwrap_or("/");
    let path = raw_path.split(['?', '#']).next().unwrap_or("/");
    let path = percent_decode(path);

    let (status, ctype, body): (&str, &str, Vec<u8>) = if method != "GET" && method != "HEAD" {
        (
            "405 Method Not Allowed",
            "text/plain",
            b"method not allowed".to_vec(),
        )
    } else if path == "/manifest.xml" {
        ("200 OK", "application/xml", manifest.as_bytes().to_vec())
    } else {
        let rel = if path == "/" {
            "taskpane.html"
        } else {
            path.trim_start_matches('/')
        };
        match safe_join(dir, rel).and_then(|p| std::fs::read(&p).ok().map(|b| (p, b))) {
            Some((p, b)) => ("200 OK", content_type(&p), b),
            None => ("404 Not Found", "text/plain", b"not found".to_vec()),
        }
    };
    log::info!("{method} {path} {status}");
    let head = format!(
        "HTTP/1.1 {status}\r\nContent-Type: {ctype}\r\nContent-Length: {}\r\nCache-Control: no-store\r\nAccess-Control-Allow-Origin: *\r\nX-Content-Type-Options: nosniff\r\nConnection: close\r\n\r\n",
        body.len()
    );
    tls.write_all(head.as_bytes())?;
    if method != "HEAD" {
        tls.write_all(&body)?;
    }
    tls.flush()?;
    tls.conn.send_close_notify();
    let _ = tls.flush();
    Ok(())
}

/// Join a request path under `dir`, refusing anything that could escape it.
fn safe_join(dir: &Path, rel: &str) -> Option<PathBuf> {
    let rel = Path::new(rel);
    if rel.components().any(|c| !matches!(c, Component::Normal(_))) {
        return None;
    }
    let p = dir.join(rel);
    p.is_file().then_some(p)
}

fn percent_decode(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'%'
            && i + 2 < b.len()
            && let Ok(v) = u8::from_str_radix(&s[i + 1..i + 3], 16)
        {
            out.push(v);
            i += 3;
            continue;
        }
        out.push(b[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

fn content_type(p: &Path) -> &'static str {
    match p.extension().and_then(|e| e.to_str()).unwrap_or("") {
        "html" => "text/html; charset=utf-8",
        "js" | "mjs" => "text/javascript; charset=utf-8",
        "css" => "text/css; charset=utf-8",
        "wasm" => "application/wasm",
        "json" => "application/json",
        "xml" => "application/xml",
        "png" => "image/png",
        "svg" => "image/svg+xml",
        "ico" => "image/x-icon",
        _ => "application/octet-stream",
    }
}

fn pem_blocks(pem: &[u8], label: &str) -> Vec<Vec<u8>> {
    use base64::Engine as _;
    let text = String::from_utf8_lossy(pem);
    let begin = format!("-----BEGIN {label}-----");
    let end = format!("-----END {label}-----");
    let mut out = Vec::new();
    let mut rest = text.as_ref();
    while let Some(s) = rest.find(&begin) {
        let after = &rest[s + begin.len()..];
        let Some(e) = after.find(&end) else { break };
        let b64: String = after[..e].chars().filter(|c| !c.is_whitespace()).collect();
        if let Ok(der) = base64::engine::general_purpose::STANDARD.decode(b64) {
            out.push(der);
        }
        rest = &after[e + end.len()..];
    }
    out
}

fn rustls_pemfile_certs(pem: &[u8]) -> Result<Vec<rustls::pki_types::CertificateDer<'static>>> {
    let v: Vec<_> = pem_blocks(pem, "CERTIFICATE")
        .into_iter()
        .map(rustls::pki_types::CertificateDer::from)
        .collect();
    if v.is_empty() {
        bail!("no certificate found");
    }
    Ok(v)
}

fn rustls_pemfile_key(pem: &[u8]) -> Result<rustls::pki_types::PrivateKeyDer<'static>> {
    let k = pem_blocks(pem, "PRIVATE KEY")
        .into_iter()
        .next()
        .context("no PKCS#8 private key found")?;
    Ok(rustls::pki_types::PrivateKeyDer::Pkcs8(k.into()))
}

/// Sideload the add-in into PowerPoint desktop (macOS) or explain how (other platforms).
pub fn install(manifest: &str) -> Result<String> {
    if cfg!(target_os = "macos") {
        let wef = home()?.join("Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef");
        std::fs::create_dir_all(&wef)
            .with_context(|| format!("cannot create {}", wef.display()))?;
        let name = if manifest.contains(DEV_ADDIN_ID) {
            "presenie-local.xml"
        } else {
            "presenie.xml"
        };
        let f = wef.join(name);
        std::fs::write(&f, manifest)?;
        Ok(format!(
            "Installed {}.\nRestart PowerPoint, then Home → Add-ins (or Insert → My Add-ins → Developer Add-ins) → Presenie.",
            f.display()
        ))
    } else {
        let f = std::env::temp_dir().join("presenie-manifest.xml");
        std::fs::write(&f, manifest)?;
        Ok(format!(
            "Wrote {}.\n\
             PowerPoint on the web / Microsoft 365: Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in → choose that file.\n\
             Whole organisation: Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps.\n\
             Windows desktop: put the file in a shared folder, add it under File → Options → Trust Center → Trust Center Settings → \
             Trusted Add-in Catalogs (tick \"Show in Menu\"), restart PowerPoint, then Insert → My Add-ins → Shared Folder.",
            f.display()
        ))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn manifest_rewrite() {
        let m = manifest_for("https://localhost:3000/").unwrap();
        assert!(m.contains("https://localhost:3000/taskpane.html"));
        assert!(m.contains("<AppDomain>https://localhost:3000</AppDomain>"));
        assert!(!m.contains("inosion.github.io/presenie/addin"));
        assert!(m.contains(DEV_ADDIN_ID));
        assert!(manifest_for("http://x").is_err());
        assert_eq!(manifest_for(HOSTED_BASE).unwrap(), MANIFEST);
        assert_eq!(origin_of("https://a.b/c/d"), "https://a.b");
    }

    #[test]
    fn path_safety() {
        let d = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../addin");
        assert!(safe_join(&d, "taskpane.html").is_some());
        assert!(safe_join(&d, "../Cargo.toml").is_none());
        assert!(safe_join(&d, "/etc/passwd").is_none());
        assert_eq!(percent_decode("/a%20b"), "/a b");
    }

    #[test]
    fn pem_roundtrip() {
        let ck = rcgen::generate_simple_self_signed(vec!["localhost".into()]).unwrap();
        assert_eq!(
            rustls_pemfile_certs(ck.cert.pem().as_bytes())
                .unwrap()
                .len(),
            1
        );
        rustls_pemfile_key(ck.signing_key.serialize_pem().as_bytes()).unwrap();
    }
}
