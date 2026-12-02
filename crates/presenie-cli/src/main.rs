use anyhow::{Context, Result, bail};
use clap::{Args, Parser, Subcommand, ValueEnum};
use presenie_core::{MergeOptions, check, data::DataFormat, inspect, merge};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::process::ExitCode;
use std::time::Duration;

mod addin;

#[derive(Parser)]
#[command(
    name = "presenie",
    version,
    about = "Render PowerPoint (.pptx) templates with JSON or YAML data",
    long_about = "Render PowerPoint (.pptx) templates with JSON or YAML data.\n\n\
Template syntax (typed into the slides in PowerPoint):\n  \
{{ $.title }}                     value from the data root (JSONPath)\n  \
{{ @.name }}                      value from the current repeat item\n  \
{context=$.items[*]}              text box on a slide: repeat the slide per item\n  \
{context=@.rows[*]}               first cell of a table row: repeat the next row per item\n  \
{context=@.xs[*] dir=0 gap=6pt}   text box inside a group: repeat the group (0=right, 90=down)\n  \
alt text {{ @.photo }}            on a picture: replace the image (path, URL or data: URI)\n\n\
Docs: https://github.com/inosion/presenie"
)]
struct Cli {
    /// More logging (-v info, -vv debug)
    #[arg(short, long, action = clap::ArgAction::Count, global = true)]
    verbose: u8,
    /// Only print errors
    #[arg(short, long, global = true)]
    quiet: bool,
    #[command(subcommand)]
    command: Command,
}

#[derive(Subcommand)]
enum Command {
    /// Merge data into a template and write a new .pptx
    #[command(visible_alias = "render")]
    Merge(MergeArgs),
    /// Describe a template: slides, layouts, fields and repeat controls
    #[command(visible_alias = "list")]
    Inspect {
        /// Template .pptx
        #[arg(value_name = "TEMPLATE", required_unless_present = "template_flag")]
        template: Option<PathBuf>,
        #[arg(short = 't', long = "template", hide = true)]
        template_flag: Option<PathBuf>,
        /// Output JSON (for scripts and agents)
        #[arg(long)]
        json: bool,
    },
    /// Validate a .pptx for problems that make PowerPoint ask to repair the file
    Check {
        /// .pptx file to check
        file: PathBuf,
        #[arg(long)]
        json: bool,
    },
    /// Change the slide size, e.g. convert an old 4:3 template to 16:9, without distorting shapes
    Resize {
        /// Input .pptx
        #[arg(short, long)]
        input: PathBuf,
        /// Output .pptx
        #[arg(short, long)]
        out: PathBuf,
        /// Target: 16:9 (default), 16:10, 4:3, or WIDTHxHEIGHT in EMU
        #[arg(long, default_value = "16:9")]
        size: String,
    },
    /// The PowerPoint add-in: serve it locally, write its manifest, or install it
    #[command(subcommand)]
    Addin(AddinCmd),
    /// Re-save a .pptx through the engine (normalises it and drops orphaned parts)
    Clone {
        #[arg(short, long)]
        template: PathBuf,
        #[arg(short, long, alias = "outFile", alias = "out-file")]
        out: PathBuf,
    },
}

#[derive(Subcommand)]
enum AddinCmd {
    /// Serve the add-in over HTTPS on localhost (Office requires HTTPS, even locally)
    Serve {
        /// Add-in folder (default: `addin/` next to this executable, else ./addin)
        #[arg(long)]
        dir: Option<PathBuf>,
        #[arg(long, default_value_t = 3000)]
        port: u16,
    },
    /// Print (or write) the add-in manifest, optionally for a self-hosted copy
    Manifest {
        /// Base URL the add-in files are served from (https)
        #[arg(long, default_value = addin::HOSTED_BASE)]
        url: String,
        /// Use https://localhost:PORT (what `addin serve` uses)
        #[arg(long, conflicts_with = "url")]
        local: bool,
        #[arg(long, default_value_t = 3000)]
        port: u16,
        #[arg(short, long)]
        out: Option<PathBuf>,
    },
    /// Install the add-in into PowerPoint (macOS desktop), or explain how (Windows, web, Microsoft 365)
    Install {
        #[arg(long, default_value = addin::HOSTED_BASE)]
        url: String,
        /// Install the copy served by `presenie addin serve`
        #[arg(long, conflicts_with = "url")]
        local: bool,
        #[arg(long, default_value_t = 3000)]
        port: u16,
    },
}

#[derive(Args)]
struct MergeArgs {
    /// Template .pptx
    #[arg(short, long)]
    template: PathBuf,
    /// Data file (.json, .yaml, .yml) or `-` for stdin
    #[arg(short, long)]
    data: PathBuf,
    /// Output .pptx, or `-` for stdout
    #[arg(short, long, alias = "outFile", alias = "out-file")]
    out: PathBuf,
    /// Data format (default: from the file extension, else auto-detect)
    #[arg(short, long, value_enum)]
    format: Option<Format>,
    /// Fail on any warning (missing values, bad paths, unreadable images)
    #[arg(long)]
    strict: bool,
    /// Print a report of the merge: `text` (stderr) or `json` (stdout)
    #[arg(long, value_enum)]
    report: Option<ReportFormat>,
    /// Base directory for relative image paths (default: the data file's directory)
    #[arg(long)]
    assets: Option<PathBuf>,
    /// Do not download images from http(s) URLs
    #[arg(long)]
    offline: bool,
    /// Config file (accepted for compatibility with presenie 0.1; ignored)
    #[arg(short, long, hide = true)]
    config: Option<PathBuf>,
}

#[derive(Clone, Copy, ValueEnum)]
enum Format {
    Json,
    Yaml,
    Auto,
}

#[derive(Clone, Copy, ValueEnum, PartialEq)]
enum ReportFormat {
    Text,
    Json,
}

fn main() -> ExitCode {
    let cli = Cli::parse();
    let level = if cli.quiet {
        "error"
    } else {
        match cli.verbose {
            0 => "warn",
            1 => "info",
            _ => "debug",
        }
    };
    env_logger::Builder::from_env(env_logger::Env::default().filter_or("PRESENIE_LOG", level))
        .format_target(false)
        .format_timestamp(None)
        .init();

    match run(cli) {
        Ok(code) => code,
        Err(e) => {
            eprintln!("error: {e:#}");
            ExitCode::from(1)
        }
    }
}

fn read_input(path: &Path) -> Result<Vec<u8>> {
    if path.as_os_str() == "-" {
        let mut buf = Vec::new();
        std::io::stdin().read_to_end(&mut buf)?;
        Ok(buf)
    } else {
        std::fs::read(path).with_context(|| format!("cannot read {}", path.display()))
    }
}

fn run(cli: Cli) -> Result<ExitCode> {
    match cli.command {
        Command::Merge(a) => cmd_merge(a, cli.quiet),
        Command::Inspect {
            template,
            template_flag,
            json,
        } => {
            let path = template.or(template_flag).expect("clap enforces");
            let bytes = read_input(&path)?;
            let info = inspect::inspect(&bytes)
                .with_context(|| format!("cannot read template {}", path.display()))?;
            if json {
                println!("{}", serde_json::to_string_pretty(&info)?);
            } else {
                print!("{}", inspect::render_text(&info));
            }
            Ok(ExitCode::SUCCESS)
        }
        Command::Check { file, json } => {
            let bytes = read_input(&file)?;
            let issues = check::check(&bytes)?;
            if json {
                println!("{}", serde_json::to_string_pretty(&issues)?);
            } else if issues.is_empty() {
                println!("{}: OK", file.display());
            } else {
                for i in &issues {
                    println!("{}: {}", i.part, i.message);
                }
            }
            Ok(if issues.is_empty() {
                ExitCode::SUCCESS
            } else {
                ExitCode::from(2)
            })
        }
        Command::Resize { input, out, size } => {
            let bytes = read_input(&input)?;
            let info = inspect::inspect(&bytes)?;
            let cur = (
                info.slide_width_emu.unwrap_or(9_144_000),
                info.slide_height_emu.unwrap_or(6_858_000),
            );
            let target = presenie_core::resize::target_size(&size, cur)?;
            let res = presenie_core::resize::resize(&bytes, target)?;
            std::fs::write(&out, res).with_context(|| format!("cannot write {}", out.display()))?;
            if !cli.quiet {
                eprintln!(
                    "Resized {} {}x{} → {}x{} EMU: {}",
                    input.display(),
                    cur.0,
                    cur.1,
                    target.0,
                    target.1,
                    out.display()
                );
            }
            Ok(ExitCode::SUCCESS)
        }
        Command::Addin(cmd) => {
            let base = |local: bool, url: String, port: u16| {
                if local {
                    format!("https://localhost:{port}")
                } else {
                    url
                }
            };
            match cmd {
                AddinCmd::Serve { dir, port } => addin::serve(&addin::find_dir(dir)?, port)?,
                AddinCmd::Manifest {
                    url,
                    local,
                    port,
                    out,
                } => {
                    let m = addin::manifest_for(&base(local, url, port))?;
                    match out {
                        Some(o) => std::fs::write(&o, m)
                            .with_context(|| format!("cannot write {}", o.display()))?,
                        None => print!("{m}"),
                    }
                }
                AddinCmd::Install { url, local, port } => {
                    println!(
                        "{}",
                        addin::install(&addin::manifest_for(&base(local, url, port))?)?
                    );
                }
            }
            Ok(ExitCode::SUCCESS)
        }
        Command::Clone { template, out } => {
            let bytes = read_input(&template)?;
            let res = presenie_core::roundtrip(&bytes)?;
            std::fs::write(&out, res).with_context(|| format!("cannot write {}", out.display()))?;
            if !cli.quiet {
                eprintln!("Cloned {} --> {}", template.display(), out.display());
            }
            Ok(ExitCode::SUCCESS)
        }
    }
}

fn cmd_merge(a: MergeArgs, quiet: bool) -> Result<ExitCode> {
    if a.config.is_some() {
        log::warn!("--config is ignored (no longer needed)");
    }
    let template = read_input(&a.template)?;
    let data_text = String::from_utf8(read_input(&a.data)?).context("data file is not UTF-8")?;
    let format = match a.format {
        Some(Format::Json) => DataFormat::Json,
        Some(Format::Yaml) => DataFormat::Yaml,
        Some(Format::Auto) => DataFormat::Auto,
        None => DataFormat::from_path(&a.data.to_string_lossy()),
    };
    let data = presenie_core::parse_data(&data_text, format)
        .with_context(|| format!("cannot parse data {}", a.data.display()))?;

    let base = a.assets.clone().unwrap_or_else(|| {
        if a.data.as_os_str() == "-" {
            PathBuf::from(".")
        } else {
            a.data
                .parent()
                .map(Path::to_path_buf)
                .unwrap_or_else(|| PathBuf::from("."))
        }
    });
    let offline = a.offline;
    let loader = move |src: &str| -> std::result::Result<Vec<u8>, String> {
        load_image(src, &base, offline)
    };
    let opts = MergeOptions {
        strict: a.strict,
        image_loader: Some(&loader),
    };
    let out = merge(&template, &data, &opts)
        .with_context(|| format!("cannot render {}", a.template.display()))?;

    // never hand back a file PowerPoint will want to repair
    let issues = check::check(&out.pptx)?;
    for i in &issues {
        log::warn!("output check: {}: {}", i.part, i.message);
    }

    if a.out.as_os_str() == "-" {
        std::io::stdout().write_all(&out.pptx)?;
    } else {
        if let Some(dir) = a.out.parent().filter(|d| !d.as_os_str().is_empty()) {
            std::fs::create_dir_all(dir)
                .with_context(|| format!("cannot create {}", dir.display()))?;
        }
        std::fs::write(&a.out, &out.pptx)
            .with_context(|| format!("cannot write {}", a.out.display()))?;
    }

    match a.report {
        Some(ReportFormat::Json) => {
            let mut v = serde_json::to_value(&out.report)?;
            v["output"] = serde_json::Value::String(a.out.display().to_string());
            v["check_issues"] = serde_json::to_value(&issues)?;
            println!("{}", serde_json::to_string_pretty(&v)?);
        }
        Some(ReportFormat::Text) => {
            let r = &out.report;
            eprintln!(
                "template slides: {}\noutput slides:   {}\nfields filled:   {}\nimages:          {}\nwarnings:        {}",
                r.template_slides,
                r.output_slides,
                r.replacements,
                r.images,
                r.warnings.len()
            );
            for w in &r.warnings {
                eprintln!("  - {w}");
            }
        }
        None => {}
    }
    if !quiet && a.out.as_os_str() != "-" && a.report != Some(ReportFormat::Json) {
        eprintln!(
            "Wrote {} ({} slides)",
            a.out.display(),
            out.report.output_slides
        );
    }
    if a.strict && !issues.is_empty() {
        bail!("output failed validation ({} issue(s))", issues.len());
    }
    Ok(ExitCode::SUCCESS)
}

fn load_image(src: &str, base: &Path, offline: bool) -> std::result::Result<Vec<u8>, String> {
    if src.starts_with("http://") || src.starts_with("https://") {
        if offline {
            return Err("http(s) images disabled by --offline".into());
        }
        let agent: ureq::Agent = ureq::Agent::config_builder()
            .timeout_global(Some(Duration::from_secs(30)))
            .user_agent(concat!("presenie/", env!("CARGO_PKG_VERSION")))
            .build()
            .into();
        let mut resp = agent.get(src).call().map_err(|e| e.to_string())?;
        return resp
            .body_mut()
            .with_config()
            .limit(64 * 1024 * 1024)
            .read_to_vec()
            .map_err(|e| e.to_string());
    }
    let path = src.strip_prefix("file://").unwrap_or(src);
    let p = Path::new(path);
    let p = if p.is_absolute() {
        p.to_path_buf()
    } else {
        base.join(p)
    };
    std::fs::read(&p).map_err(|e| format!("{}: {e}", p.display()))
}
