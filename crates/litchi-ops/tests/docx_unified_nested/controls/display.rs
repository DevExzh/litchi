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
    assert_eq!(text(&f, "/body/p[1]"), "\u{f0fe} Label");
    assert!(f.text().unwrap().contains('\u{f0fe}'));
    unchanged(&f, INLINE, "checked", "true");
    let f = f
        .set(INLINE, Props::from_wire([("checked", false)]))
        .unwrap();
    assert_eq!(text(&f, INLINE), "☐ Label");
    assert_eq!(text(&f, "/body/p[1]"), text(&file, "/body/p[1]"));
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
                // A date or a list choice alone leaves the prompt on show.
                let prompt =
                    flag == Some("true") || (flag.is_none() && !matches!(key, "text" | "checked"));
                assert_eq!(xml.contains("showingPlcHdr"), prompt, "{xml}");
                assert_eq!(xml.contains("PlaceholderText"), prompt, "{xml}");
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
fn filling_a_prompt_replaces_every_run_and_a_localized_style() {
    let style = STYLE.replace("PlaceholderText", "Platzhaltertext");
    let run = |s: &str| format!("<w:r>{style}<w:t>{s}</w:t></w:r>");
    let file = source(
        "<w:showingPlcHdr/><w:date/>",
        &format!("{}{}{}", run("Click "), run("a "), run("date")),
        true,
    );
    for props in [
        [("date.fullDate", "2020-02-02"), ("text", "2/2/2020")],
        [("text", "2/2/2020"), ("date.fullDate", "2020-02-02")],
    ] {
        let f = file.set(INLINE, Props::from_wire(props)).unwrap();
        let xml = document_xml(&f);
        assert_eq!(text(&f, INLINE), "2/2/2020");
        assert!(!xml.contains("showingPlcHdr") && !xml.contains("Platzhaltertext"));
        assert_eq!(xml.matches("<w:b/>").count(), 1, "{xml}");
    }
    // Several runs of real content still keep their formatting.
    let file = source("<w:text/>", &format!("{}{}", run("a"), run("b")), true);
    warns(&file, INLINE, ("TeXt", "x"), ("tag", "ok"));
}

#[test]
fn an_ordinary_state_font_keeps_the_box_as_text() {
    let states = r#"<c:checkbox><c:checked c:val="1"/><c:checkedState c:font="MS Mincho" c:val="2612"/><c:uncheckedState c:font="MS Mincho" c:val="2610"/></c:checkbox>"#;
    let runs = r#"<w:r><w:rPr><w:rFonts w:ascii="MS Gothic"/></w:rPr><w:t>☒</w:t></w:r>"#;
    let file = source(states, runs, true);
    unchanged(&file, INLINE, "checked", "true");
    let f = file
        .set(INLINE, Props::from_wire([("checked", false)]))
        .unwrap();
    assert!(document_xml(&f).contains(&runs.replace('☒', "☐")));
    unchanged(&f, INLINE, "checked", "false");
    let back = f
        .set(INLINE, Props::from_wire([("checked", true)]))
        .unwrap();
    assert_eq!(document_xml(&back), document_xml(&file));

    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let mut boxes = 0;
    let mut folders = vec![root];
    while let Some(folder) = folders.pop() {
        for entry in std::fs::read_dir(folder).unwrap() {
            let path = entry.unwrap().path();
            if path.is_dir() {
                folders.push(path);
                continue;
            }
            if path.extension().is_none_or(|e| e != "docx") {
                continue;
            }
            let Ok(file) = litchi_ops::open_bytes(std::fs::read(&path).unwrap()) else {
                continue;
            };
            let Ok(controls) = file.query("sdt") else {
                continue;
            };
            for control in controls.flatten() {
                let at = control.path().to_string();
                if let Some(value) = property(&file, &at, "checked") {
                    unchanged(&file, &at, "checked", &value);
                    boxes += 1;
                }
            }
        }
    }
    assert!(boxes > 0);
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
        &[
            ("text", "a\r\nb"),
            ("type", "dropdown"),
            ("items", "A, , B | 2,,"),
        ],
    );
    assert_eq!(property(&f, "/body/sdt[2]", "items").unwrap(), "A,B|2");
    assert_eq!(text(&f, "/body/sdt[2]"), "a\nb");
    for (kind, path) in [("sdt", "/body/sdt[3]"), ("contentControl", "/body/sdt[3]")] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/body".into());
        item.kind = Some(kind.into());
        item.props = Some(Props::from_wire([("text", "a\nb"), ("tag", "q")]));
        let edit = f.batch([item], BatchMode::Atomic).unwrap();
        assert_eq!(text(edit.file(), path), "a\nb");
    }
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

#[test]
fn word_control_values_are_noops_even_when_editing_the_wrapper_is_unsafe() {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for (fixture, path) in [
        ("microsoft-office/word/word-math-navigation.docx", BLOCK),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/multi-page-toc.docx",
            BLOCK,
        ),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/testTOCFlag_u.docx",
            BLOCK,
        ),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/custom-styles-TOC-comma.docx",
            BLOCK,
        ),
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/tdf157011_ins_del_empty_cols.docx",
            "/body/tbl[1]/tr[1]/tc[1]/sdt[1]/p[1]/sdt[1]",
        ),
    ] {
        let file = open(false, std::fs::read(root.join(fixture)).unwrap());
        unchanged(&file, path, "text", &text(&file, path));
    }
}

#[test]
fn dump_replays_controls_in_hyperlinks_but_ignores_plain_letters() {
    let paragraph = |body: &str| {
        open(
            false,
            package(&format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>{body}</w:p><w:sectPr/></w:body></w:document>"#
            )),
        )
    };
    let plain = paragraph("<w:r><w:t>the word sdt and w:sdt here</w:t></w:r>");
    assert!(plain.dump().unwrap().warnings().is_empty());
    let link = r#"<w:hyperlink w:anchor="x"><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>link</w:t></w:r></w:sdtContent></w:sdt></w:hyperlink>"#;
    let dump = paragraph(&link.repeat(2)).dump().unwrap();
    assert!(dump.warnings().is_empty());
    let blank = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    let copy = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let xml = document_xml(copy.file());
    assert_eq!(xml.matches("<w:sdt>").count(), 2);
    assert_eq!(xml.matches(r#"<w:hyperlink w:anchor="x">"#).count(), 2);
}

#[test]
fn batch_adds_reserve_word_story_ids_after_an_unrelated_edit() {
    use std::io::{Cursor, Read as _, Write as _};
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    let input = std::fs::File::open(root.join("poi/test-data/document/Bug54849.docx")).unwrap();
    let mut original = zip::ZipArchive::new(input).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    // Put the four existing story controls in the allocator's first slots.
    let stories = [
        "word/header1.xml",
        "word/footer1.xml",
        "word/footnotes.xml",
        "word/endnotes.xml",
    ];
    for i in 0..original.len() {
        let mut member = original.by_index(i).unwrap();
        let name = member.name().unwrap().into_owned();
        out.start_file(&name, zip::write::SimpleFileOptions::default())
            .unwrap();
        if let Some(n) = stories.iter().position(|&s| s == name) {
            let mut xml = String::new();
            member.read_to_string(&mut xml).unwrap();
            let start = xml.find(r#"<w:id w:val=""#).unwrap() + r#"<w:id w:val=""#.len();
            let end = start + xml[start..].find('"').unwrap();
            xml.replace_range(start..end, &(n + 1).to_string());
            out.write_all(xml.as_bytes()).unwrap();
        } else {
            std::io::copy(&mut member, &mut out).unwrap();
        }
    }
    let input = out.finish().unwrap().into_inner();
    for eager in [false, true] {
        let file = open(eager, input.clone());
        let items = litchi_ops::batch::from_bytes(
            br#"[
          {"command":"set","path":"/body/sdt[1]","props":{"alias":"Name"}},
          {"command":"add","parent":"/body","type":"sdt"},
          {"command":"add","parent":"/body","type":"sdt"}
        ]"#,
            &Default::default(),
        )
        .unwrap();
        let edit = file.batch(items, BatchMode::Atomic).unwrap();
        let xml = document_xml(edit.file());
        for id in [5, 6] {
            assert!(xml.contains(&format!(r#"<w:id w:val="{id}"/>"#)));
        }
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}
