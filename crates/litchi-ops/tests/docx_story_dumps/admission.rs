use super::{BatchMode, NS, blank, import, modify, paragraph, sample};
use serde_json::{Value, json};

pub(super) fn refuses(props: Value, key: &str, reason: &str) {
    let mut a = import(props);
    let mut add = litchi_ops::BatchItem::new("add");
    add.parent = Some("/body".into());
    add.kind = Some("paragraph".into());
    add.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "Independent"));
    a.push(add);
    let file = blank();
    let error = file.batch(&a, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1), "{error:?}");
    assert_eq!(error.property_wire(), Some(key), "{error:?}");
    assert!(error.message().contains(reason), "{error:?}");
    let best = file.batch(&a, BatchMode::BestEffort).unwrap();
    assert!(best.file().text().unwrap().contains("Independent"));
}

#[test]
fn named_keys_and_limits() {
    for (key, value, reason) in [
        ("MiXeD", "true", "key"),
        ("image", "x", "relationship"),
        ("link", "x", "relationship"),
        ("header/X", "<broken>", "XML"),
        ("block/0", &paragraph("x"), "position"),
        ("block/43", &paragraph("x"), "position"),
    ] {
        refuses(json!({"block/1":paragraph("Start"),key:value}), key, reason);
    }
    let mut props = json!({"block/1":paragraph("Start")});
    for i in 100..229 {
        props[format!("media/{i}.png")] = json!("YQ==");
    }
    refuses(props, "media/228.png", "128");
    refuses(
        json!({"block/1":paragraph("x"),"media/1.png":"a".repeat(4*1024*1024)}),
        "media/1.png",
        "4194304",
    );
}

#[test]
fn typed_references_and_consumed_parts() {
    let head =
        format!(r#"<w:sectPr {NS}><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>"#);
    refuses(json!({"section":head}), "section", "reference");
    for reference in [
        r#"<w:footnoteReference w:id="8"/>"#,
        r#"<w:endnoteReference w:id="8"/>"#,
        r#"<w:commentReference w:id="8"/>"#,
        r#"<w:hyperlink r:id="gone"/>"#,
    ] {
        refuses(
            json!({"block/1":format!("<w:p {NS}>{reference}</w:p>")}),
            "block/1",
            "reference",
        );
    }
    refuses(
        json!({"block/1":format!(r#"<w:p {NS}><w:footnoteReference w:id="8"/></w:p>"#),"footnotes/n":format!(r#"<w:footnotes {NS}><w:footnote w:id="9"><w:p/></w:footnote></w:footnotes>"#)}),
        "block/1",
        "reference",
    );
    refuses(
        json!({"block/1":paragraph("x"),"header/H":format!("<w:hdr {NS}><w:p/></w:hdr>")}),
        "header/H",
        "unused",
    );
    refuses(
        json!({"block/1":paragraph("x"),"link/body/u":"https://example.org"}),
        "link/body/u",
        "unused",
    );
    let broken = modify(&blank(), "word/document.xml", |s| {
        s.replace("<w:body>",r#"<w:body><w:p><w:hyperlink r:id="missing"><w:r><w:t>Original</w:t></w:r></w:hyperlink></w:p>"#)
    });
    let dump = broken.dump().unwrap();
    assert!(dump.items().iter().all(|i| i.command != "import"));
    assert!(!dump.warnings().is_empty());
}

#[test]
fn incompatible_payloads_and_external_files() {
    for (key, value) in [
        ("media/1.png", "YWJj"),
        ("embeddings/1.xlsx", "data:image/png;base64,YWJj"),
        (
            "embeddings/1.bin",
            "data:application/vnd.ms-office.vbaProject;base64,YWJj",
        ),
        (
            "embeddings/1.docm",
            "data:application/vnd.ms-word.document.macroEnabled.12;base64,YWJj",
        ),
    ] {
        refuses(json!({"block/1":paragraph("x"),key:value}), key, "payload");
    }
    refuses(
        json!({"block/1":format!(r#"<w:p {NS}><w:hyperlink r:id="go"/></w:p>"#),"link/body/go":"file:///example.docx"}),
        "link/body/go",
        "scheme",
    );
}

#[test]
fn damaged_svg_falls_back_before_publication() {
    let original = sample("microsoft-office/word/word-vector-diagram.docx");
    let damaged = modify(&original, "word/media/image2.svg", |s| s[..229].into());
    let dump = damaged.dump().unwrap();
    assert!(!dump.warnings().is_empty());
    assert!(dump.items().iter().all(|i| i.command != "import"));
    blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    let mut props = serde_json::to_value(original.dump().unwrap().items().last().unwrap()).unwrap()
        ["props"]
        .clone();
    let key = props
        .as_object()
        .unwrap()
        .keys()
        .find(|k| k.ends_with(".svg"))
        .unwrap()
        .clone();
    props[&key] = json!("PHN2Zz4=");
    refuses(props, &key, "SVG");
}

#[test]
fn fields_and_foreign_xml_cannot_bypass_relationship_checks() {
    for inner in [
        r#"<w:fldSimple w:instr="HYPERLINK &quot;file:///doc.docx&quot;"/>"#,
        r#"<w:fldSimple w:instr="HYPERL&#73;NK &quot;file:///doc.docx&quot;"/>"#,
        r#"<w:r><w:instrText> </w:instrText><w:t>x</w:t><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="beg&#105;n"/><w:instrText>INCLUDETEXT x</w:instrText></w:r>"#,
        r#"<w:r><w:instrText>INCLUDE</w:instrText><w:instrText>TEXT x</w:instrText></w:r>"#,
        r#"<x:script xmlns:x="urn:no"/>"#,
        r#"<w:bookmarkStart w:id="1" w:name="A"/><w:bookmarkStart w:id="1" w:name="B"/>"#,
    ] {
        refuses(
            json!({"block/1":format!("<w:p {NS}>{inner}</w:p>")}),
            "block/1",
            "XML",
        );
    }
}
