//! Project automation, in Rust (`cargo xtask <command>`):
//!
//!   wasm                 build the WebAssembly engine into addin/pkg
//!   addin [--port N]     build wasm, then serve the add-in locally over HTTPS
//!   dist <target>        build `presenie` for a target triple and package
//!                        dist/presenie-<version>-<target>.{tar.gz|zip} (+ .sha256)
//!   site                 assemble the GitHub Pages site (add-in + docs) in dist/site
//!   bundle               zip the add-in and the agent skill as release assets

use sha2::{Digest, Sha256};
use std::fs;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, exit};

type R<T = ()> = Result<T, Box<dyn std::error::Error>>;

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let res = match args.first().map(String::as_str) {
        Some("wasm") => wasm(),
        Some("addin") => wasm().and_then(|_| {
            let port = flag(&args, "--port").unwrap_or_else(|| "3000".into());
            run(Command::new(cargo()).args([
                "run",
                "--release",
                "-p",
                "presenie",
                "--",
                "addin",
                "serve",
                "--dir",
                "addin",
                "--port",
                &port,
            ]))
        }),
        Some("dist") => match args.get(1) {
            Some(t) => dist(t),
            None => Err("usage: cargo xtask dist <target-triple>".into()),
        },
        Some("site") => site(),
        Some("bundle") => bundle(),
        _ => {
            eprintln!(
                "usage: cargo xtask <wasm | addin [--port N] | dist <target> | site | bundle>"
            );
            exit(2);
        }
    };
    if let Err(e) = res {
        eprintln!("xtask: {e}");
        exit(1);
    }
}

fn flag(args: &[String], name: &str) -> Option<String> {
    args.iter()
        .position(|a| a == name)
        .and_then(|i| args.get(i + 1).cloned())
}

fn root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .unwrap()
        .to_path_buf()
}

fn cargo() -> String {
    std::env::var("CARGO").unwrap_or_else(|_| "cargo".into())
}

fn run(cmd: &mut Command) -> R {
    eprintln!("+ {cmd:?}");
    let st = cmd.current_dir(root()).status()?;
    if !st.success() {
        return Err(format!("command failed ({st})").into());
    }
    Ok(())
}

fn version() -> R<String> {
    let toml = fs::read_to_string(root().join("Cargo.toml"))?;
    let line = toml
        .lines()
        .skip_while(|l| l.trim() != "[workspace.package]")
        .find(|l| l.trim_start().starts_with("version"))
        .ok_or("no workspace version")?;
    Ok(line
        .split('"')
        .nth(1)
        .ok_or("bad version line")?
        .to_string())
}

fn locked_version(krate: &str) -> R<String> {
    let lock = fs::read_to_string(root().join("Cargo.lock"))?;
    let mut lines = lock.lines();
    while let Some(l) = lines.next() {
        if l == format!("name = \"{krate}\"")
            && let Some(v) = lines.next()
        {
            return Ok(v.split('"').nth(1).unwrap_or_default().to_string());
        }
    }
    Err(format!("{krate} not in Cargo.lock").into())
}

fn wasm() -> R {
    let want = locked_version("wasm-bindgen")?;
    let have = Command::new("wasm-bindgen")
        .arg("--version")
        .output()
        .ok()
        .map(|o| String::from_utf8_lossy(&o.stdout).to_string());
    if !have.as_deref().unwrap_or("").contains(&want) {
        run(Command::new(cargo()).args([
            "install",
            "wasm-bindgen-cli",
            "--locked",
            "--version",
            &want,
        ]))?;
    }
    let _ = Command::new("rustup")
        .args(["target", "add", "wasm32-unknown-unknown"])
        .status();
    run(Command::new(cargo()).args([
        "build",
        "--release",
        "-p",
        "presenie-wasm",
        "--target",
        "wasm32-unknown-unknown",
    ]))?;
    run(Command::new("wasm-bindgen").args([
        "--target",
        "web",
        "--no-typescript",
        "--out-dir",
        "addin/pkg",
        "target/wasm32-unknown-unknown/release/presenie_wasm.wasm",
    ]))?;
    eprintln!("built addin/pkg");
    Ok(())
}

fn copy_dir(from: &Path, to: &Path, skip: &[&str]) -> R {
    fs::create_dir_all(to)?;
    for e in fs::read_dir(from)? {
        let e = e?;
        let name = e.file_name().to_string_lossy().to_string();
        if skip.contains(&name.as_str()) || name.starts_with('.') {
            continue;
        }
        let dst = to.join(&name);
        if e.file_type()?.is_dir() {
            copy_dir(&e.path(), &dst, skip)?;
        } else {
            fs::copy(e.path(), dst)?;
        }
    }
    Ok(())
}

fn sha256_file(p: &Path) -> R {
    let mut h = Sha256::new();
    let mut f = fs::File::open(p)?;
    let mut buf = vec![0u8; 1 << 16];
    loop {
        let n = f.read(&mut buf)?;
        if n == 0 {
            break;
        }
        h.update(&buf[..n]);
    }
    let name = p.file_name().unwrap().to_string_lossy();
    let line = format!("{:x}  {name}\n", h.finalize());
    fs::write(p.with_file_name(format!("{name}.sha256")), &line)?;
    eprint!("{line}");
    Ok(())
}

/// Zip a directory so the archive contains `prefix/…`.
fn zip_dir(dir: &Path, prefix: &str, out: &Path) -> R {
    let f = fs::File::create(out)?;
    let mut z = zip::ZipWriter::new(f);
    let opts = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    fn add(
        z: &mut zip::ZipWriter<fs::File>,
        base: &Path,
        cur: &Path,
        prefix: &str,
        opts: zip::write::SimpleFileOptions,
    ) -> R {
        let mut entries: Vec<_> = fs::read_dir(cur)?.collect::<Result<_, _>>()?;
        entries.sort_by_key(|e| e.file_name());
        for e in entries {
            let p = e.path();
            let rel = p.strip_prefix(base)?.to_string_lossy().replace('\\', "/");
            let name = if prefix.is_empty() {
                rel
            } else {
                format!("{prefix}/{rel}")
            };
            if p.is_dir() {
                add(z, base, &p, prefix, opts)?;
            } else {
                #[cfg(unix)]
                let opts = {
                    use std::os::unix::fs::PermissionsExt;
                    opts.unix_permissions(fs::metadata(&p)?.permissions().mode())
                };
                z.start_file(name, opts)?;
                z.write_all(&fs::read(&p)?)?;
            }
        }
        Ok(())
    }
    add(&mut z, dir, dir, prefix, opts)?;
    z.finish()?;
    Ok(())
}

fn targz_dir(dir: &Path, prefix: &str, out: &Path) -> R {
    let f = fs::File::create(out)?;
    let gz = flate2::write::GzEncoder::new(f, flate2::Compression::best());
    let mut t = tar::Builder::new(gz);
    t.mode(tar::HeaderMode::Deterministic);
    t.append_dir_all(prefix, dir)?;
    t.into_inner()?.finish()?;
    Ok(())
}

fn dist(target: &str) -> R {
    let v = version()?;
    let r = root();
    run(Command::new(cargo()).args([
        "build",
        "--release",
        "--locked",
        "-p",
        "presenie",
        "--target",
        target,
    ]))?;
    let exe = if target.contains("windows") {
        "presenie.exe"
    } else {
        "presenie"
    };
    let name = format!("presenie-v{v}-{target}");
    let stage = r.join("dist/stage").join(&name);
    let _ = fs::remove_dir_all(&stage);
    fs::create_dir_all(&stage)?;
    fs::copy(
        r.join("target").join(target).join("release").join(exe),
        stage.join(exe),
    )?;
    for f in ["README.md", "LICENSE"] {
        if r.join(f).exists() {
            fs::copy(r.join(f), stage.join(f))?;
        }
    }
    // the add-in (served by `presenie addin serve`), the agent skill and the samples
    if r.join("addin/pkg/presenie_wasm_bg.wasm").exists() {
        copy_dir(
            &r.join("addin"),
            &stage.join("addin"),
            &["manifest.dev.xml"],
        )?;
    } else {
        eprintln!(
            "warning: addin/pkg missing (run `cargo xtask wasm`); archive will not include the add-in"
        );
    }
    copy_dir(&r.join("skills"), &stage.join("skills"), &[])?;
    copy_dir(&r.join("samples"), &stage.join("samples"), &[])?;

    let out = if target.contains("windows") {
        let p = r.join("dist").join(format!("{name}.zip"));
        zip_dir(&stage, &name, &p)?;
        p
    } else {
        let p = r.join("dist").join(format!("{name}.tar.gz"));
        targz_dir(&stage, &name, &p)?;
        p
    };
    sha256_file(&out)?;
    eprintln!("packaged {}", out.display());
    Ok(())
}

fn site() -> R {
    let r = root();
    if !r.join("addin/pkg/presenie_wasm_bg.wasm").exists() {
        wasm()?;
    }
    let site = r.join("dist/site");
    let _ = fs::remove_dir_all(&site);
    copy_dir(&r.join("addin"), &site.join("addin"), &["manifest.dev.xml"])?;
    copy_dir(&r.join("docs/site"), &site, &[])?;
    fs::copy(r.join("skills/presenie/SKILL.md"), site.join("SKILL.md"))?;
    for f in ["install.sh", "install.ps1"] {
        fs::copy(r.join(f), site.join(f))?;
    }
    fs::write(site.join(".nojekyll"), "")?;
    eprintln!("site in {}", site.display());
    Ok(())
}

fn bundle() -> R {
    let v = version()?;
    let r = root();
    if !r.join("addin/pkg/presenie_wasm_bg.wasm").exists() {
        wasm()?;
    }
    fs::create_dir_all(r.join("dist"))?;
    let stage = r.join("dist/stage/addin");
    let _ = fs::remove_dir_all(&stage);
    copy_dir(&r.join("addin"), &stage, &["manifest.dev.xml"])?;
    let a = r.join("dist").join(format!("presenie-addin-v{v}.zip"));
    zip_dir(&stage, "presenie-addin", &a)?;
    sha256_file(&a)?;
    let s = r.join("dist").join(format!("presenie-skill-v{v}.zip"));
    zip_dir(&r.join("skills/presenie"), "presenie", &s)?;
    sha256_file(&s)?;
    fs::copy(r.join("addin/manifest.xml"), r.join("dist/manifest.xml"))?;
    Ok(())
}
