//! The style, the table look and the theme must reach Word together.
use super::{BatchMode, NS, admission::refuses, blank, modify, parts, replay, sample};
use litchi_ops::ItemResult;
use serde_json::json;

const MAIN: &str = "word/document.xml";
const STYLES: &str = "word/styles.xml";

fn styled() -> litchi_ops::File {
    let file = modify(&blank(), STYLES, |s| {
        s.replace("</w:styles>", r#"<w:style w:type="table" w:styleId="Report"><w:name w:val="Report"/>
        <w:tblPr><w:tblBorders><w:top w:val="double" w:sz="14"/></w:tblBorders>
        <w:tblCellMar><w:left w:w="520" w:type="dxa"/></w:tblCellMar></w:tblPr>
        <w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr><w:tcPr><w:shd w:val="clear" w:fill="FFD520"/></w:tcPr></w:tblStylePr>
        <w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="97E0EF"/></w:tcPr></w:tblStylePr></w:style></w:styles>"#)
    });
    modify(&file, MAIN, |s| {
        let row = "<w:tr><w:tc><w:p><w:r><w:t>Data</w:t></w:r></w:p></w:tc></w:tr>";
        let table = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Report"/><w:tblLook w:val="0420"/></w:tblPr>
           <w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>{}</w:tbl><w:p/>"#,
            row.repeat(4)
        );
        s.replace("<w:body>", &format!("<w:body>{table}{table}"))
    })
}

#[test]
fn styles_and_theme_are_shared_without_direct_borders_or_duplicate_edits() {
    for source in [
        styled(),
        sample("microsoft-office/word/word-tables-layout.docx"),
    ] {
        let dump = source.dump().unwrap();
        assert!(
            !dump
                .items()
                .iter()
                .any(|i| i.parent.as_deref() == Some("/styles")),
            "{:?}",
            dump.warnings()
        );
        let best = blank().batch(dump.items(), BatchMode::BestEffort).unwrap();
        assert!(
            !best
                .value()
                .iter()
                .any(|r| matches!(r, ItemResult::Failed(_)))
        );
        for result in [&replay(&source), best.file()] {
            for name in [STYLES, "word/theme/theme1.xml"] {
                assert!(parts(&source, name) == parts(result, name), "{name}");
            }
            let count = |file, tag: &str| {
                String::from_utf8(parts(file, MAIN).pop().unwrap())
                    .unwrap()
                    .matches(tag)
                    .count()
            };
            for tag in [
                "<w:tblStyle ",
                "<w:tblLook ",
                "<w:tblBorders>",
                "<w:tcMar>",
                "Data",
            ] {
                assert_eq!(count(&source, tag), count(result, tag), "{tag}");
            }
        }
    }
}

#[test]
fn oversized_styles_leave_the_cell_text_and_name_the_loss() {
    let file = modify(&styled(), STYLES, |s| {
        s.replace(
            "</w:styles>",
            &format!(
                "{}</w:styles>",
                format!("<!--{}-->", "x".repeat(4096)).repeat(1024)
            ),
        )
    });
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("table style"))
            .count(),
        1
    );
    assert_eq!(replay(&file).text().unwrap(), file.text().unwrap());
}

#[test]
fn styles_cannot_replace_staged_edits_or_link_to_external_parts() {
    let file = styled();
    let mut items = file.dump().unwrap().items().to_vec();
    let mut add = litchi_ops::BatchItem::new("add");
    add.parent = Some("/styles".into());
    add.kind = Some("style".into());
    add.props = Some(litchi_ops::Props::from_wire([
        ("id", "Keep"),
        ("type", "paragraph"),
    ]));
    items.insert(1, add);
    let err = blank().batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.property_wire(), Some("styles"), "{err:?}");
    let best = blank().batch(&items, BatchMode::BestEffort).unwrap();
    assert!(best.file().get("/styles/Keep").is_ok());
    let bad =
        format!(r#"<w:styles {NS}><w:style w:type="table" w:styleId="X" r:id="rId1"/></w:styles>"#);
    refuses(
        json!({"styles":bad,"block/1":super::paragraph("x")}),
        "styles",
        "XML",
    );
}

#[test]
fn page_and_text_defaults_travel_without_producer_metadata() {
    use litchi_ops::Props;
    let source = styled()
        .set(
            "/",
            Props::from_wire([
                ("orientation", "landscape"),
                ("pageWidth", "11in"),
                ("pageHeight", "8.5in"),
                ("marginLeft", "1cm"),
                ("docDefaults.font", "Garamond"),
                ("docDefaults.fontSize", "15pt"),
                ("locale", "it-IT"),
                ("compatibility.mode", "15"),
                ("application", "Producer"),
                ("template", "Personal.dotx"),
            ]),
        )
        .unwrap();
    let dump = source.dump().unwrap();
    let json = serde_json::to_string(&dump).unwrap();
    for omitted in [
        "Producer",
        "Personal.dotx",
        "lastModifiedBy",
        "revision",
        "editingTime",
    ] {
        assert!(!json.contains(omitted), "{omitted}");
    }
    for copy in [
        replay(&source),
        blank()
            .batch(dump.items(), BatchMode::BestEffort)
            .unwrap()
            .into_file(),
    ] {
        assert!(parts(&source, STYLES) == parts(&copy, STYLES));
        for key in [
            "pageHeight",
            "pageWidth",
            "orientation",
            "marginLeft",
            "locale",
            "compatibility.mode",
        ] {
            let value = |f: &litchi_ops::File| {
                f.get(if matches!(key, "locale" | "compatibility.mode") {
                    "/"
                } else {
                    "/section[1]"
                })
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap()
                .to_string()
            };
            assert_eq!(value(&source), value(&copy), "{key}");
        }
    }
}

#[test]
fn numbering_in_a_style_uses_the_same_replay_id_as_a_paragraph() {
    let num = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;
    let file = modify(&styled(), STYLES, |s| {
        s.replacen(
            r#"<w:spacing w:before="40""#,
            &format!(r#"{num}<w:spacing w:before="40""#),
            1,
        )
    });
    let file = modify(&file, MAIN, |s| {
        s.replace(
            "<w:body>",
            &format!(r#"<w:body><w:p><w:pPr>{num}</w:pPr><w:r><w:t>Numbered</w:t></w:r></w:p>"#),
        )
    });
    let copy = replay(&file);
    let id = |part| {
        let xml = String::from_utf8(parts(&copy, part).pop().unwrap()).unwrap();
        xml.split_once(r#"<w:numId w:val=""#)
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap()
            .to_owned()
    };
    assert_ne!(id(MAIN), "1");
    assert_eq!(id(STYLES), id(MAIN));
}
