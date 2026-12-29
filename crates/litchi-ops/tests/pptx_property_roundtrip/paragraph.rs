//! Paragraph formatting, preservation and replay.
use super::*;

#[test]
fn paragraph_add_reapply_and_undo_keep_the_insertion() {
    use litchi_ops::props::wire_entries;

    let bytes = fixture(SHAPES);
    let p = "/slide[1]/shape[1]/paragraph[2]";
    let values = [
        "level=2",
        "marginLeft=24pt",
        "marginRight=6pt",
        "indent=-12pt",
        "lineSpacing=125%",
        "tabs=720,1in:ctr,2in:r",
        "list=numbered",
        "lang=fr-CA",
    ];
    for file in owners(&bytes) {
        let commit = file
            .edit(|tx| {
                let path = tx.add(
                    SHAPE,
                    NewNode::wire("paragraph")
                        .with_props(wire_entries(&values[..]))?
                        .prop(Key::wire("text"), "Bonjour"),
                )?;
                assert_eq!(path.to_string(), p);
                tx.set(p, wire_entries(&values[..]))
            })
            .unwrap();
        let updated = commit.file().to_bytes().unwrap();
        let reopened = open_bytes(updated.clone()).unwrap();
        assert_eq!(
            reopened.get(p).unwrap().view().text().unwrap().as_deref(),
            Some("Bonjour")
        );
        for (key, expected) in [
            ("level", "2"),
            ("marginLeft", "24pt"),
            ("marginRight", "6pt"),
            ("indent", "-12pt"),
            ("lineSpacing", "1.25x"),
            ("tabs", "720, 1440:center, 2880:right"),
            ("list", "numbered"),
            ("lang", "fr-CA"),
        ] {
            assert_eq!(value(&reopened, p, key).as_deref(), Some(expected), "{key}");
            assert_exact_set_and_batch(&updated, p, key);
        }
        assert!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn paragraph_edit_preserves_local_markup_and_run_language() {
    use litchi_ops::props::wire_entries;
    let p = "/slide[1]/shape[1]/paragraph[1]";
    let keep = r#"<a:extLst><a:ext uri="custom"><x:item xmlns:x="urn:x"/></a:ext></a:extLst>"#;
    let bytes = edit_part(&fixture(SHAPES), SLIDE, |s| {
        replace(
            s,
            "<a:p><a:r>",
            &format!(
                r#"<a:p><a:pPr><a:buChar char="●"/><a:tabLst><a:tab pos="1"/></a:tabLst><a:defRPr b="1" lang="de"><a:latin typeface="Test"/></a:defRPr>{keep}</a:pPr><a:r>"#
            ),
        )
    });
    for file in owners(&bytes) {
        let edited = file
            .set(
                p,
                wire_entries(
                    &[
                        "list=bullet",
                        "tabs=360:decimal",
                        "lang=ja-JP",
                        "lineSpacing=18pt",
                    ][..],
                ),
            )
            .unwrap();
        let xml = slide_xml(&edited);
        assert!(xml.contains(&format!(r#"<a:lnSpc><a:spcPts val="1800"/></a:lnSpc><a:buChar char="●"/><a:tabLst><a:tab pos="228600" algn="dec"/></a:tabLst><a:defRPr b="1" lang="ja-JP"><a:latin typeface="Test"/></a:defRPr>{keep}"#)), "{xml}");
        assert_eq!(
            value(&edited, &format!("{p}/run[1]"), "lang").as_deref(),
            Some("en-US")
        );
        let cleared = edited
            .set(
                p,
                props! {
                   Key::wire("lang") => litchi_ops::PropValue::Null,
                   Key::wire("tabs") => litchi_ops::PropValue::Null
                },
            )
            .unwrap();
        assert_eq!(value(&cleared, p, "lang"), None);
        assert_eq!(value(&cleared, p, "tabs"), None);
        for bad in [
            &["level=2", "tabs=720,0.5in:r"][..],
            &["tabs=12,24:bad"],
            &["lineSpacing=0X"],
            &["list=bullet", "bullet=star"],
            &["tabs=12", "tablist=20"],
            &["level=0", "LEVEL=0"],
            &["lang=de", "text=changed"],
        ] {
            assert!(file.set(p, wire_entries(bad)).is_err(), "{bad:?}");
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn paragraph_tabs_and_spacing_replay_with_one_slide_warning() {
    use litchi_ops::{BatchMode, create};
    let file = open_bytes(fixture("ooxml/pptx/sample.pptx")).unwrap();
    let p = "/slide[1]/shape[1]/paragraph[1]";
    let edited = file
        .set(
            p,
            props! {
                Key::wire("tabs") => vec!["360:right", "120"],
                Key::wire("lineSpacing") => "0.25IN"
            },
        )
        .unwrap();
    assert_eq!(value(&edited, p, "tabs").as_deref(), Some("120, 360:right"));
    assert_eq!(value(&edited, p, "lineSpacing").as_deref(), Some("18pt"));
    let dump = edited.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("paragraph formatting on /slide[1]"))
            .count(),
        1
    );
    create(file.format().unwrap())
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
}

#[test]
fn mixed_edits_apply_the_character_properties_to_an_empty_paragraph() {
    for file in owners(&fixture(SHAPES)) {
        let added = file
            .add(
                SHAPE,
                NewNode::wire("paragraph")
                    .prop(Key::wire("level"), 2)
                    .prop(Key::wire("size"), "14pt"),
            )
            .unwrap();
        let path = added.path.to_string();
        for level in [2, 3] {
            let updated = added
                .file
                .set(
                    path.as_str(),
                    props! {
                        Key::wire("level") => level,
                        Key::wire("size") => "22pt",
                        Key::wire("bold") => true
                    },
                )
                .unwrap();
            let reopened = open_bytes(updated.to_bytes().unwrap()).unwrap();
            assert_eq!(value(&reopened, &path, "size").as_deref(), Some("22pt"));
            assert_eq!(value(&reopened, &path, "level"), Some(level.to_string()));
            let node = reopened.get(path.as_str()).unwrap();
            let paragraph = node.as_pptx().unwrap().paragraph().unwrap();
            assert_eq!(paragraph.end_properties.as_ref().unwrap().bold, Some(true));
            assert!(paragraph.runs.is_empty());
        }
    }
}

const ALIGNMENT: &str = "libreoffice-core/oox/qa/unit/data/shape-text-alignment.pptx";

fn paragraph_warnings(bytes: Vec<u8>) -> usize {
    open_bytes(bytes)
        .unwrap()
        .dump()
        .unwrap()
        .warnings()
        .iter()
        .filter(|w| w.message().contains("individual paragraph formatting"))
        .count()
}

fn with_paragraphs(properties: &[&str]) -> Vec<u8> {
    edit_part(&fixture(ALIGNMENT), SLIDE, |s| {
        let start = s.find("<a:p>").unwrap();
        let end = s[start..].find("</p:txBody>").unwrap() + start;
        let mut xml = s[..start].to_owned();
        for ppr in properties {
            xml.push_str(&format!("<a:p>{ppr}<a:r><a:t>Text</a:t></a:r></a:p>"));
        }
        xml.push_str(&s[end..]);
        xml
    })
}

#[test]
fn dump_preserves_uniform_shape_formatting_without_a_paragraph_warning() {
    let bullet = r#"<a:pPr marL="342900" indent="-342900"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buChar char="•"/></a:pPr>"#;
    let spacing = r#"<a:pPr algn="ctr" rtl="1"><a:spcBef><a:spcPts val="500"/></a:spcBef><a:spcAft><a:spcPts val="600"/></a:spcAft></a:pPr>"#;
    for ppr in [bullet, spacing] {
        assert_eq!(paragraph_warnings(with_paragraphs(&[ppr, ppr])), 0);
    }
    for name in [
        ALIGNMENT,
        "ooxml/pptx/shape-soft-edges.pptx",
        "poi/test-data/slideshow/prProps.pptx",
    ] {
        assert_eq!(paragraph_warnings(fixture(name)), 0, "{name}");
    }
}

#[test]
fn dump_warns_once_per_slide_for_unrepresented_paragraph_properties() {
    for ppr in [
        r#"<a:pPr><a:tabLst><a:tab pos="914400"/></a:tabLst></a:pPr>"#,
        r#"<a:pPr><a:buAutoNum type="arabicPeriod" startAt="3"/></a:pPr>"#,
        r#"<a:pPr><a:buBlip><a:blip r:embed="rId1"/></a:buBlip></a:pPr>"#,
    ] {
        assert_eq!(paragraph_warnings(with_paragraphs(&[ppr, ppr])), 1, "{ppr}");
    }
    // Only a whole box can take these.
    for ppr in [
        r#"<a:pPr rtl="1"/>"#,
        r#"<a:pPr><a:spcBef><a:spcPts val="500"/></a:spcBef></a:pPr>"#,
        r#"<a:pPr><a:spcAft><a:spcPts val="500"/></a:spcAft></a:pPr>"#,
    ] {
        for values in [[ppr, "", ppr], ["", ppr, ppr]] {
            assert_eq!(
                paragraph_warnings(with_paragraphs(&values)),
                1,
                "{values:?}"
            );
        }
    }
}

#[test]
fn replay_restores_the_formatting_of_each_paragraph_without_a_warning() {
    for (key, ppr) in [
        ("level", r#"<a:pPr lvl="0"/>"#),
        ("lang", r#"<a:pPr><a:defRPr lang="en-US"/></a:pPr>"#),
        ("marginLeft", r#"<a:pPr marL="342900"/>"#),
        ("list", r#"<a:pPr><a:buChar char="•"/></a:pPr>"#),
        ("align", r#"<a:pPr algn="ctr"/>"#),
    ] {
        for values in [[ppr, ppr, ppr], [ppr, "", ppr], ["", ppr, ppr]] {
            let bytes = with_paragraphs(&values);
            assert_eq!(paragraph_warnings(bytes.clone()), 0, "{values:?}");
            let source = open_bytes(bytes).unwrap();
            let blank = litchi_ops::create(litchi_core::FileFormat::Pptx).unwrap();
            let items = source.dump().unwrap().into_items();
            let output = blank.batch(items, litchi_ops::BatchMode::Atomic).unwrap();
            for (number, ppr) in (1..).zip(values) {
                let path = format!("/slide[1]/shape[1]/paragraph[{number}]");
                let expected = value(&source, &path, key);
                assert_eq!(expected.is_some(), !ppr.is_empty(), "{path} {key}");
                assert_eq!(value(output.file(), &path, key), expected, "{path} {key}");
            }
        }
    }
}

#[test]
fn omitted_placeholder_properties_warn_on_the_source_slide_after_a_skipped_layout() {
    // Only the first layout is available on replay. Remove the subtitle's
    // spacing so the tab stops of the title are the only paragraph property lost.
    let plain = edit_part(&fixture("ooxml/pptx/sample.pptx"), SLIDE, |xml| {
        replace(xml, r#"<a:spcAft><a:spcPct val="10000"/></a:spcAft>"#, "")
    });
    let tabs = edit_part(&plain, SLIDE, |xml| {
        let stops = r#"<a:pPr><a:tabLst><a:tab pos="914400"/></a:tabLst></a:pPr><a:r>"#;
        replace(xml, r#"<a:pPr hangingPunct="1"/><a:r>"#, stops)
    });
    assert_eq!(paragraph_warnings(plain), 0);
    let file = open_bytes(tabs)
        .unwrap()
        .swap("/slide[1]", "/slide[2]")
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(dump.warnings().iter().any(|w| {
        w.message()
            .contains("individual paragraph formatting on /slide[2]")
    }));
}

#[test]
fn clearing_the_only_default_run_property_removes_its_element() {
    let path = "/slide[1]/shape[1]/paragraph[1]";
    for file in owners(&fixture(SHAPES)) {
        let edited = file
            .set(path, props! {Key::wire("lang") => "fr-FR"})
            .unwrap();
        let cleared = edited
            .set(
                path,
                props! {Key::wire("lang") => litchi_ops::PropValue::Null},
            )
            .unwrap();
        assert_eq!(value(&cleared, path, "lang"), None);
        assert!(
            !slide_xml(&cleared)
                .split_once("</a:p>")
                .unwrap()
                .0
                .contains("defRPr")
        );
    }
}

#[test]
fn compact_tab_text_preserves_unsorted_stops() {
    let path = "/slide[1]/shape[1]/paragraph[1]";
    let bytes = with_paragraphs(&[
        r#"<a:pPr><a:tabLst><a:tab pos="914401"/><a:tab pos="100" algn="dec"/></a:tabLst></a:pPr>"#,
    ]);
    for file in owners(&bytes) {
        let reported = value(&file, path, "tabs").unwrap();
        assert_eq!(reported, "914401emu, 100emu:decimal");
        for compact in [
            "914401emu,100emu:decimal",
            "914401emu ,   100emu:decimal",
            " 914401emu,\t100emu : decimal ",
        ] {
            let edited = file
                .set(path, props! {Key::wire("tabs") => compact})
                .unwrap();
            assert!(edited.to_bytes().unwrap() == bytes);
        }
    }
}
