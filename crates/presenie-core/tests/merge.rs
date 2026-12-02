use presenie_core::check::check;
use presenie_core::opc::{self, Package, rel_type};
use presenie_core::pptx::Pptx;
use presenie_core::xml::{Document, Element, Node};
use presenie_core::{DataFormat, MergeOptions, merge, parse_data};
use serde_json::{Value, json};

const T1: &[u8] = include_bytes!("fixtures/sample_template1.pptx");
const T2: &[u8] = include_bytes!("fixtures/sample_template2.pptx");
const DATA: &str = include_str!("fixtures/data.json");

/// 1x1 transparent PNG
const PNG_B64: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";

fn data() -> Value {
    parse_data(DATA, DataFormat::Json).unwrap()
}

fn slide_texts(pptx: &[u8]) -> Vec<String> {
    let p = Pptx::from_bytes(pptx).unwrap();
    p.slides()
        .unwrap()
        .iter()
        .map(|s| {
            let d = p.pkg.xml(&s.part).unwrap();
            d.root
                .descendants_named("a:t")
                .iter()
                .map(|t| t.text())
                .collect::<Vec<_>>()
                .join("|")
        })
        .collect()
}

fn assert_clean(pptx: &[u8]) {
    let issues = check(pptx).unwrap();
    assert!(issues.is_empty(), "check issues: {issues:#?}");
    for t in slide_texts(pptx) {
        assert!(!t.contains("{{"), "unrendered placeholder: {t}");
        assert!(!t.contains("context="), "control left behind: {t}");
    }
}

#[test]
fn template1_repeats_slides_groups_and_tables() {
    let out = merge(T1, &data(), &MergeOptions::default()).unwrap();
    assert_eq!(out.report.template_slides, 4);
    assert_eq!(out.report.output_slides, 6);
    assert!(out.report.warnings.is_empty(), "{:?}", out.report.warnings);
    assert_clean(&out.pptx);
    let texts = slide_texts(&out.pptx);
    assert!(
        texts[1].contains("Harry") && texts[2].contains("Big Bird") && texts[3].contains("Fudge")
    );
    // split-run text: "{{@.name}}’s" in a hyperlinked run
    assert!(texts[1].contains("Harry’s"), "{}", texts[1]);
    // Big Bird has three foods → three repeated groups and three table rows
    assert_eq!(texts[2].matches("cuttlefish").count(), 2, "{}", texts[2]);
}

#[test]
fn template2_libreoffice_package_gets_content_types_for_new_parts() {
    // This template declares each .rels part with an Override and has no `rels` Default.
    let out = merge(T2, &data(), &MergeOptions::default()).unwrap();
    assert_eq!(out.report.output_slides, 4);
    assert_clean(&out.pptx);
    let pkg = Package::from_bytes(&out.pptx).unwrap();
    for name in pkg.part_names() {
        assert!(
            pkg.content_types.content_type(name).is_some(),
            "{name} has no content type"
        );
    }
}

#[test]
fn yaml_data_works_the_same() {
    let yaml = "pets:\n  - name: Rex\n    type: dog\n    food: [bones]\nmeta: 42\n";
    let v = parse_data(yaml, DataFormat::Auto).unwrap();
    let out = merge(T1, &v, &MergeOptions::default()).unwrap();
    assert_eq!(out.report.output_slides, 4);
    assert!(slide_texts(&out.pptx)[1].contains("Rex"));
}

#[test]
fn empty_list_removes_the_slide() {
    let out = merge(
        T1,
        &json!({"pets": [], "meta": 1}),
        &MergeOptions::default(),
    )
    .unwrap();
    assert_eq!(out.report.output_slides, 3);
    assert_clean(&out.pptx);
}

#[test]
fn strict_mode_fails_on_missing_values() {
    let err = merge(
        T1,
        &json!({"pets": [{"name": "x"}]}),
        &MergeOptions {
            strict: true,
            ..Default::default()
        },
    );
    assert!(err.is_err());
}

#[test]
fn output_can_be_used_as_a_template_again() {
    let out = merge(T1, &data(), &MergeOptions::default()).unwrap();
    let again = merge(&out.pptx, &data(), &MergeOptions::default()).unwrap();
    assert_eq!(again.report.output_slides, 6);
    assert_clean(&again.pptx);
}

// ---------------------------------------------------------------------------
// A richer template, built from sample 1: notes, sections, a chart, an image
// placeholder and animations that target the slide-repeat control shape.

fn enrich(template: &[u8]) -> Vec<u8> {
    let mut p = Pptx::from_bytes(template).unwrap();
    let slides = p.slides().unwrap();
    let s2 = slides[1].part.clone();

    // notes slide
    let notes = "ppt/notesSlides/notesSlide1.xml";
    p.pkg.put(
        notes,
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Talk about {{@.name}}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"#.to_vec(),
    );
    p.pkg
        .content_types
        .set_override(notes, opc::content_type::NOTES_SLIDE);
    let mut nrels = opc::Relationships::default();
    nrels.add(rel_type::SLIDE, &opc::relative(notes, &s2));
    p.pkg.put_rels(notes, &nrels);

    // chart (+ embedded workbook)
    let chart = "ppt/charts/chart1.xml";
    p.pkg.put(chart, br#"<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>"#.to_vec());
    p.pkg.content_types.set_override(
        chart,
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
    );
    let wb = "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx";
    p.pkg.put(wb, b"PK-not-really".to_vec());
    p.pkg.content_types.ensure_default(
        "xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    );
    let mut crels = opc::Relationships::default();
    crels.add(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
        "../embeddings/Microsoft_Excel_Worksheet1.xlsx",
    );
    p.pkg.put_rels(chart, &crels);

    let mut rels = p.pkg.rels(&s2).unwrap();
    rels.add(rel_type::NOTES_SLIDE, "../notesSlides/notesSlide1.xml");
    let chart_rid = rels.add(rel_type::CHART, "../charts/chart1.xml");
    let img_rid = rels.add(rel_type::IMAGE, "../media/image1.jpeg");
    p.pkg.put_rels(&s2, &rels);

    let mut doc = p.pkg.xml(&s2).unwrap();
    let tree = doc.root.path_mut(&["p:cSld", "p:spTree"]).unwrap();
    let frag = format!(
        r#"<w xmlns:a="a" xmlns:p="p" xmlns:r="r" xmlns:c="c"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="900" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{chart_rid}"/></a:graphicData></a:graphic></p:graphicFrame><p:pic><p:nvPicPr><p:cNvPr id="901" name="Photo" descr="{{{{@.photo}}}}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{img_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></w>"#
    );
    let w = Document::parse_str(&frag).unwrap().root;
    for e in w.elements() {
        tree.children.push(Node::Element(e.clone()));
    }
    // animation on the control text box (id 42 in the sample) → must not dangle after removal
    doc.root.remove_children(|e| e.name == "p:timing");
    doc.root
        .children
        .push(Node::Element(Element::new("p:timing").with_child(
            Element::new("p:tnLst").with_child(Element::new("p:spTgt").with_attr("spid", "42")),
        )));
    p.pkg.put_xml(&s2, &doc);

    // sections: slide 1 in "Intro", the rest in "Body"
    let mut pres = p.presentation().unwrap();
    let ids: Vec<String> = slides.iter().map(|s| s.sld_id.to_string()).collect();
    let mk = |name: &str, ids: &[String]| {
        let mut l = Element::new("p14:sldIdLst");
        for i in ids {
            l.children.push(Node::Element(
                Element::new("p14:sldId").with_attr("id", i.clone()),
            ));
        }
        Element::new("p14:section")
            .with_attr("name", name)
            .with_attr("id", format!("{{{name}}}"))
            .with_child(l)
    };
    let ext = Element::new("p:ext")
        .with_attr("uri", "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
        .with_child(
            Element::new("p14:sectionLst")
                .with_attr(
                    "xmlns:p14",
                    "http://schemas.microsoft.com/office/powerpoint/2010/main",
                )
                .with_child(mk("Intro", &ids[..1]))
                .with_child(mk("Body", &ids[1..])),
        );
    pres.root
        .child_or_insert("p:extLst")
        .children
        .push(Node::Element(ext));
    let pres_part = p.pres_part.clone();
    p.pkg.put_xml(&pres_part, &pres);
    p.to_bytes().unwrap()
}

#[test]
fn rich_template_notes_sections_charts_images_animations() {
    let rich = enrich(T1);
    assert!(
        check(&rich).unwrap().is_empty(),
        "{:#?}",
        check(&rich).unwrap()
    );
    let mut d = data();
    let png = format!("data:image/png;base64,{PNG_B64}");
    for pet in d["pets"].as_array_mut().unwrap() {
        pet["photo"] = Value::String(png.clone());
    }
    let out = merge(&rich, &d, &MergeOptions::default()).unwrap();
    assert_clean(&out.pptx);
    assert_eq!(out.report.images, 3);
    assert!(
        out.report.warnings.iter().any(|w| w.contains("animations")),
        "{:?}",
        out.report.warnings
    );

    let p = Pptx::from_bytes(&out.pptx).unwrap();
    let slides = p.slides().unwrap();
    assert_eq!(slides.len(), 6);
    // each repeated slide owns its notes (rendered) and its own chart copy
    let mut charts = std::collections::HashSet::new();
    for (i, name) in [(1, "Harry"), (2, "Big Bird"), (3, "Fudge")] {
        let notes = p.notes_of(&slides[i].part).unwrap().expect("notes");
        assert!(
            p.pkg
                .xml(&notes)
                .unwrap()
                .root
                .text()
                .contains(&format!("Talk about {name}"))
        );
        let chart = p
            .related(&slides[i].part, rel_type::CHART)
            .unwrap()
            .expect("chart");
        assert!(charts.insert(chart.clone()), "chart {chart} shared");
        assert!(
            p.related(
                &chart,
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
            )
            .unwrap()
            .is_some()
        );
    }
    // the identical image is stored once
    let pngs = p
        .pkg
        .part_names()
        .filter(|n| n.starts_with("ppt/media/") && n.ends_with(".png"))
        .count();
    assert_eq!(pngs, 1);
    // the template's original chart / notes are gone
    assert!(!p.pkg.has("ppt/charts/chart1.xml") || charts.contains("ppt/charts/chart1.xml"));
    // sections still cover every slide, with the copies in "Body"
    let pres = p.presentation().unwrap();
    let body = pres
        .root
        .descendants_named("p14:section")
        .into_iter()
        .find(|s| s.attr("name") == Some("Body"))
        .unwrap();
    assert_eq!(body.descendants_named("p14:sldId").len(), 5);
}
