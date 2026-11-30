use assert_cmd::Command;
use presenie_core::xml::Document;
use std::path::{Path, PathBuf};

fn root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../..")
}

fn bin() -> Command {
    Command::cargo_bin("presenie").unwrap()
}

#[test]
fn merge_inspect_check_end_to_end() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("nested/out.pptx");
    let r = root();
    let assert = bin()
        .args(["merge", "-t"])
        .arg(r.join("samples/sample_template1.pptx"))
        .arg("-d")
        .arg(r.join("samples/data.yml"))
        .arg("-o")
        .arg(&out)
        .args(["--report", "json", "--strict"])
        .assert()
        .success();
    let report: serde_json::Value = serde_json::from_slice(&assert.get_output().stdout).unwrap();
    assert_eq!(report["output_slides"], 6);
    assert_eq!(report["warnings"].as_array().unwrap().len(), 0);
    assert_eq!(report["check_issues"].as_array().unwrap().len(), 0);

    bin().arg("check").arg(&out).assert().success();
    let insp = bin()
        .args(["inspect", "--json"])
        .arg(r.join("samples/sample_template2.pptx"))
        .assert()
        .success();
    let info: serde_json::Value = serde_json::from_slice(&insp.get_output().stdout).unwrap();
    assert_eq!(info["slides"][1]["repeat"], "$.pets[*]");
}

#[test]
fn legacy_flag_names_still_work() {
    let dir = tempfile::tempdir().unwrap();
    let r = root();
    bin()
        .args(["merge", "--template"])
        .arg(r.join("samples/sample_template2.pptx"))
        .arg("--data")
        .arg(r.join("samples/data.json"))
        .arg("--outFile")
        .arg(dir.path().join("o.pptx"))
        .assert()
        .success();
    bin()
        .args(["list", "-t"])
        .arg(r.join("samples/sample_template2.pptx"))
        .assert()
        .success();
}

#[test]
fn check_fails_on_garbage() {
    let dir = tempfile::tempdir().unwrap();
    let f = dir.path().join("bad.pptx");
    std::fs::write(&f, b"not a zip").unwrap();
    bin().arg("check").arg(&f).assert().failure();
}

#[test]
fn addin_manifest_is_consistent() {
    let r = root();
    let text = std::fs::read_to_string(r.join("addin/manifest.xml")).unwrap();
    let doc = Document::parse_str(&text).unwrap();
    // version matches the crate (Office wants four parts)
    let v = doc.root.child("Version").unwrap().text();
    assert_eq!(
        v,
        format!("{}.0", env!("CARGO_PKG_VERSION")),
        "bump addin/manifest.xml <Version>"
    );
    // every URL is https and every hosted file exists in addin/
    let base = "https://inosion.github.io/presenie/addin/";
    let mut urls = Vec::new();
    doc.root.walk(&mut |e| {
        for (k, v) in &e.attrs {
            if (k == "DefaultValue" || k == "Value") && v.contains("://") {
                urls.push(v.clone());
            }
        }
    });
    assert!(!urls.is_empty());
    for u in urls {
        assert!(u.starts_with("https://"), "Office requires https: {u}");
        if let Some(rel) = u.strip_prefix(base) {
            assert!(
                r.join("addin").join(rel).exists(),
                "manifest references missing addin/{rel}"
            );
        }
    }
}

#[test]
fn plugin_version_matches() {
    let text = std::fs::read_to_string(root().join(".claude-plugin/plugin.json")).unwrap();
    let v: serde_json::Value = serde_json::from_str(&text).unwrap();
    assert_eq!(
        v["version"],
        env!("CARGO_PKG_VERSION"),
        "bump .claude-plugin/plugin.json"
    );
    assert!(root().join("skills/presenie/SKILL.md").exists());
}
