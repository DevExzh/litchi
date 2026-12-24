//! Form controls with previously displayed content.
use super::{
    BatchItem, BatchMode, Code, File, ItemResult, NewNode, Options, Props, Unsupported, add,
    document_xml, open, package, property, reopen, text,
};

const BLOCK: &str = "/body/sdt[1]";
const INLINE: &str = "/body/p[1]/sdt[1]";
const BOX: &str = r#"<c:checkbox><c:checked c:val="0"/></c:checkbox>"#;
const STYLE: &str = r#"<w:rPr><w:rStyle w:val="PlaceholderText"/><w:b/></w:rPr>"#;

fn source(properties: &str, runs: &str, inline: bool) -> File {
    let content = if inline {
        runs.to_owned()
    } else {
        format!("<w:p>{runs}</w:p>")
    };
    let sdt = format!(
        "<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"
    );
    let body = if inline {
        format!("<w:p>{sdt}</w:p>")
    } else {
        sdt
    };
    open(
        false,
        package(&format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:c="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}<w:sectPr/></w:body></w:document>"#
        )),
    )
}

fn unchanged(file: &File, path: &str, key: &str, value: &str) {
    let same = file.set(path, Props::from_wire([(key, value)])).unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn checking_changes_only_the_symbol_at_the_start_of_a_run() {
    for (path, inline) in [(BLOCK, false), (INLINE, true)] {
        for runs in [
            "<w:r><w:t>☐ I agree</w:t></w:r>",
            "<w:r><w:t>I agree</w:t></w:r><w:r><w:t>☐</w:t></w:r>",
            "<w:r><w:t>&#x2610;</w:t></w:r><w:r><w:t>I agree</w:t></w:r>",
        ] {
            let file = source(BOX, runs, inline);
            unchanged(&file, path, "checked", "false");
            let before = file.to_bytes().unwrap();
            let edit = file
                .edit(|tx| {
                    tx.set(path, Props::from_wire([("checked", true)]))?;
                    Ok(())
                })
                .unwrap();
            let f = reopen(edit.file(), true);
            assert_eq!(text(&f, path), text(&file, path).replace('☐', "☒"));
            unchanged(&f, path, "checked", "true");
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
        for runs in [
            "<w:r><w:t>not a box</w:t></w:r>",
            "<w:r><w:t>after ☒</w:t></w:r>",
            "<w:r><w:t>☐</w:t></w:r><w:r><w:t>☐</w:t></w:r>",
        ] {
            let file = source(BOX, runs, inline);
            unchanged(&file, path, "checked", "false");
            warns(&file, path, ("ChEcKeD", "true"), ("tag", "ok"));
        }
    }
}

#[test]
fn symbol_runs_keep_their_fonts_and_labels() {
    let states = r#"<c:checkbox><c:checked c:val="1"/><c:checkedState c:font="Wingdings" c:val="00FE"/><c:uncheckedState c:font="Wingdings" c:val="00A8"/></c:checkbox>"#;
    let file = source(
        states,
        r#"<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>"#,
        false,
    );
    unchanged(&file, BLOCK, "checked", "true");
    assert_eq!(text(&file, BLOCK), "\u{f0fe}");
    let f = file
        .set(BLOCK, Props::from_wire([("checked", false)]))
        .unwrap();
    assert_eq!(text(&f, BLOCK), "\u{f0a8}");
    unchanged(&f, BLOCK, "checked", "false");
    let mixed = states.replace(r#"c:val="1""#, r#"c:val="0""#).replace(
        r#"c:font="Wingdings" c:val="00A8""#,
        r#"c:font="MS Gothic" c:val="2610""#,
    );
    let file = source(
        &mixed,
        r#"<w:r><w:rPr><w:rFonts w:ascii="MS Gothic"/></w:rPr><w:t>☐ Label</w:t></w:r>"#,
        true,
    );
    let f = file
        .set(INLINE, Props::from_wire([("checked", true)]))
        .unwrap();
    assert!(document_xml(&f).contains(r#"w:font="Wingdings" w:char="F0FE""#));
    assert_eq!(text(&f, INLINE), "\u{f0fe} Label");
    unchanged(&f, INLINE, "checked", "true");
}

#[test]
fn filling_a_prompt_honors_explicit_placeholder_in_both_orders() {
    for (marker, key, value, initial) in [
        ("<w:text/>", "text", "New", "Prompt"),
        ("<w:date/>", "date.fullDate", "2026-01-01", "Prompt"),
        ("<w:comboBox/>", "comboBox.lastValue", "x", "Prompt"),
        ("<w:dropDownList/>", "dropDown.lastValue", "x", "Prompt"),
        (BOX, "checked", "true", "☐"),
    ] {
        let file = source(
            &format!("<w:showingPlcHdr/>{marker}"),
            &format!("<w:r>{STYLE}<w:t>{initial}</w:t></w:r>"),
            false,
        );
        for flag in [None, Some("true"), Some("false")] {
            let mut props = vec![(key, value)];
            if let Some(flag) = flag {
                props.push(("placeholder", flag));
            }
            for _ in 0..2 {
                let filled = file
                    .set(BLOCK, Props::from_wire(props.iter().copied()))
                    .unwrap();
                let xml = document_xml(&filled);
                assert_eq!(xml.contains("showingPlcHdr"), flag == Some("true"), "{xml}");
                assert_eq!(
                    xml.contains("PlaceholderText"),
                    flag == Some("true"),
                    "{xml}"
                );
                assert!(xml.contains("<w:b/>"));
                if key == "date.fullDate" {
                    assert_eq!(
                        property(&filled, BLOCK, key).unwrap(),
                        "2026-01-01T00:00:00Z"
                    );
                }
                unchanged(&filled, BLOCK, key, value);
                props.reverse();
            }
        }
    }
}

#[test]
fn text_breaks_list_choices_and_empty_placeholder_references_round_trip() {
    let file = source(
        r#"<w:placeholder><w:docPart w:val="Prompt"/></w:placeholder><w:text w:multiLine="0"/>"#,
        "<w:r><w:t>A</w:t></w:r>",
        false,
    );
    let f = file
        .set(
            BLOCK,
            Props::from_wire([("text", " A\tB\nC "), ("placeholderText", "")]),
        )
        .unwrap();
    let xml = document_xml(&f);
    for name in ["<w:tab/>", "<w:br/>", r#"w:multiLine="1""#] {
        assert!(xml.contains(name), "{xml}");
    }
    assert!(!xml.contains("w:placeholder"));
    unchanged(&f, BLOCK, "text", " A\tB\nC ");
    let f = f.set(BLOCK, Props::from_wire([("text", "")])).unwrap();
    assert_eq!(text(&f, BLOCK), "");
    let f = add(
        &f,
        "/body",
        "/body/sdt[2]",
        &[("type", "dropdown"), ("items", "A, , B|2,,")],
    );
    assert_eq!(property(&f, "/body/sdt[2]", "items").unwrap(), "A,B|2");
    let f = source(
        r#"<w:comboBox><w:listItem w:value=" B"/></w:comboBox>"#,
        "<w:r/>",
        false,
    );
    unchanged(&f, BLOCK, "items", " B");
}

fn warns(file: &File, path: &str, bad: (&str, &str), good: (&str, &str)) {
    for values in [[bad, good], [good, bad]] {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire(values));
        assert_eq!(
            file.apply(&item).unwrap_err().code(),
            Code::UnsupportedProperty
        );
        let options = Options::new().unsupported(Unsupported::Warn);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file
                .batch_with([item.clone()], &options.mode(mode))
                .unwrap();
            let ItemResult::Applied(applied) = &edit.value()[0] else {
                panic!("warning dropped the command")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(bad.0));
            assert_eq!(property(edit.file(), path, good.0).unwrap(), good.1);
            assert_eq!(text(edit.file(), path), text(file, path));
        }
    }
}

#[test]
fn nested_controls_honor_ancestor_binding_and_content_models() {
    for marker in [
        "<w:text/>",
        "<w:picture/>",
        "<w:date/>",
        "<w:dropDownList/>",
        "<w:comboBox/>",
        BOX,
        r#"<w:dataBinding w:xpath="/x"/>"#,
    ] {
        let f = source(marker, "<w:r><w:t>here</w:t></w:r>", false);
        assert!(f.add("/body/sdt[1]/p[1]", NewNode::wire("sdt")).is_err());
    }
    let f = source(
        r#"<w:dataBinding w:xpath="/x"/>"#,
        "<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>old</w:t></w:r></w:sdtContent></w:sdt>",
        false,
    );
    warns(
        &f,
        "/body/sdt[1]/p[1]/sdt[1]",
        ("TeXt", "next"),
        ("lock", "sdtLocked"),
    );
}
