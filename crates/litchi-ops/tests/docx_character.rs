//! DOCX formatting aliases share one direct value across add, set and replay.
#![cfg(feature = "docx")]

#[path = "docx_character/effective.rs"]
mod effective;
#[path = "docx_character/table_regions.rs"]
mod table_regions;

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, Props};

const RUN: &str = "/body/p[1]/r[1]";

fn props<'a>(inputs: &[(&'a str, &'a str)]) -> Props<'a> {
    let mut props = Props::new();
    for &(name, value) in inputs {
        props.push(Key::wire(name), value);
    }
    props
}

fn assert_value(file: &File, path: &str, name: &str, value: &str) {
    let node = file.get(path).unwrap();
    let v = node.view().format().unwrap().find(|p| p.key() == name);
    assert_eq!(
        v.map(|v| v.to_string()).as_deref(),
        Some(value),
        "{path} {name}"
    );
}

fn sample() -> File {
    litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph")
                .with_props(props(&[
                    ("text", "x"),
                    ("font", "Arial"),
                    ("rtl", "true"),
                    ("vertAlign", "super"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file
}

#[test]
fn run_and_style_formatting_reopen_replay_and_undo() {
    let file = sample();
    assert_value(&file, RUN, "font.latin", "Arial");
    assert_value(&file, RUN, "font.ea", "Arial");
    assert_value(&file, RUN, "superscript", "true");
    let initial = file.to_bytes().unwrap();
    let values = [
        ("rtl", "false"),
        ("vertAlign", "subscript"),
        ("kern", "3276"),
        ("em", "underDot"),
        ("bdr", "single;8;112233;2"),
        ("fill", "#223344"),
        ("snapToGrid", "true"),
        ("specVanish", "false"),
    ];
    let commit = file
        .edit(|tx| {
            tx.set(RUN, props(&values))?;
            Ok(())
        })
        .unwrap();
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(initial, restored.to_bytes().unwrap());
    let mut file = commit.file().clone();
    let style = [
        ("rtl", "true"),
        ("vertAlign", "superscript"),
        ("shading", "#AAEEFF"),
        ("bidi", "false"),
        ("kinsoku", "false"),
        ("snapToGrid", "false"),
        ("wordWrap", "true"),
        ("autoSpaceDE", "true"),
        ("autoSpaceDN", "false"),
        ("overflowPunct", "true"),
        ("topLinePunct", "false"),
        ("suppressAutoHyphens", "true"),
        ("suppressLineNumbers", "false"),
    ];
    file = file
        .add(
            "/styles",
            NewNode::wire("style")
                .with_props(
                    props(&style)
                        .with(Key::wire("id"), "BodyFormat")
                        .with(Key::wire("name"), "Body Format")
                        .with(Key::wire("pbdr.bottom"), "single:6:#FF0000"),
                )
                .unwrap(),
        )
        .unwrap()
        .file;
    let bytes = file.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let dump = reopened.dump().unwrap();
    let replayed = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for f in [&reopened, replayed.file()] {
        for (path, keys) in [
            (RUN, values.as_slice()),
            ("/styles/BodyFormat", style.as_slice()),
        ] {
            for &(key, value) in keys {
                assert_value(f, path, key, value);
            }
            let before = f.to_bytes().unwrap();
            assert_eq!(
                f.set(path, props(keys)).unwrap().to_bytes().unwrap(),
                before
            );
        }
        assert_value(f, "/styles/BodyFormat", "pbdr.bottom", "single;6;FF0000;0");
    }
}

#[test]
fn conflicting_aliases_fail_atomically_in_both_orders() {
    let file = sample();
    let before = file.to_bytes().unwrap();
    for (a, b) in [
        (("rtl", "true"), ("direction", "ltr")),
        (("vertAlign", "super"), ("subscript", "true")),
        (("font", "Arial"), ("font.ea", "Other")),
        (("kern", "0"), ("KERN", "28")),
        (("shading", "clear;112233;auto"), ("fill", "#456789")),
    ] {
        for input in [[a, b], [b, a]] {
            assert!(file.set(RUN, props(&input)).is_err());
            assert!(
                file.add(
                    "/body/p[1]",
                    NewNode::wire("run").with_props(props(&input)).unwrap()
                )
                .is_err()
            );
        }
    }
    for bad in ["-1", "3277", "15pt"] {
        assert!(
            file.set(RUN, props(&[("rtl", "false"), ("kern", bad)]))
                .is_err()
        );
    }
    assert_eq!(before, file.to_bytes().unwrap());
}

#[test]
fn paragraph_font_reaches_each_run_and_an_empty_mark() {
    let file = sample()
        .add(
            "/body/p[1]",
            NewNode::wire("run")
                .prop(Key::wire("text"), "y")
                .prop(Key::wire("font.ea"), "Other"),
        )
        .unwrap()
        .file
        .add("/body", NewNode::wire("paragraph"))
        .unwrap()
        .file;
    let changed = file.set("/body > p", props(&[("font", "Arial")])).unwrap();
    for r in [RUN, "/body/p[1]/r[2]"] {
        for key in ["font.latin", "font.ea"] {
            assert_value(&changed, r, key, "Arial");
        }
    }
    assert_value(&changed, "/body/p[2]", "markRPr.font.ea", "Arial");
    let before = changed.to_bytes().unwrap();
    assert_eq!(
        changed
            .set("/body > p", props(&[("font", "Arial")]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    for input in [
        [("font", "A"), ("text", "new")],
        [("text", "new"), ("font", "A")],
    ] {
        let result = file.set("/body/p[2]", props(&input)).unwrap();
        assert_value(&result, "/body/p[2]/r[1]", "font.latin", "A");
    }
}

#[test]
fn patterned_shading_replays_and_clears() {
    let value = "pct25;FFFFFF;112233";
    let file = sample().set(RUN, props(&[("shading", value)])).unwrap();
    let dump = file.dump().unwrap();
    let out = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_value(out.file(), RUN, "shading", value);
    let cleared = file
        .set(
            RUN,
            Props::new().with(Key::wire("shading"), litchi_ops::PropValue::Null),
        )
        .unwrap();
    assert!(
        !cleared
            .get(RUN)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|prop| matches!(prop.key(), "fill" | "shading"))
    );
}

/// A new document whose body and styles hold `body` and `styles`.
fn document(body: &str, styles: &str) -> File {
    let bytes = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .to_bytes()
        .unwrap();
    let mut source = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut target = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for index in 0..source.len() {
        use std::io::{Read as _, Write as _};
        let mut part = source.by_index(index).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut content = Vec::new();
        part.read_to_end(&mut content).unwrap();
        let (marker, added) = match name.as_str() {
            "word/document.xml" => ("<w:sectPr", body),
            "word/styles.xml" => ("</w:styles>", styles),
            _ => ("", ""),
        };
        if !added.is_empty() {
            let mut text = String::from_utf8(content).unwrap();
            let at = text.find(marker).unwrap();
            text.insert_str(at, added);
            content = text.into_bytes();
        }
        target
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        target.write_all(&content).unwrap();
    }
    litchi_ops::open_bytes(target.finish().unwrap().into_inner()).unwrap()
}

fn replay(file: &File) -> (File, Vec<String>) {
    let dump = file.dump().unwrap();
    let warnings = dump
        .warnings()
        .iter()
        .map(|warning| warning.message().to_owned())
        .collect();
    let commit = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    (commit.file().clone(), warnings)
}

#[test]
fn style_and_run_shading_keep_colors_patterns_and_name_lost_themes() {
    let cases = [
        // (markup, what `get` reports, what a replay stores, warnings)
        (
            r#"<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3" w:themeFill="accent1" w:themeFillTint="33"/>"#,
            "#D9E2F3;themeColor=accent1;themeTint=33",
            Some("#D9E2F3"),
            1,
        ),
        (
            r#"<w:shd w:val="clear" w:color="auto" w:fill="2F5496" w:themeFill="accent1" w:themeFillShade="BF"/>"#,
            "#2F5496;themeColor=accent1;themeShade=BF",
            Some("#2F5496"),
            1,
        ),
        (
            r#"<w:shd w:val="solid" w:color="000000" w:fill="auto"/>"#,
            "solid;auto;000000",
            Some("solid;auto;000000"),
            0,
        ),
        (
            r#"<w:shd w:val="pct25" w:color="FF0000" w:fill="FFFF00"/>"#,
            "pct25;FFFF00;FF0000",
            Some("pct25;FFFF00;FF0000"),
            0,
        ),
        (
            r#"<w:shd w:val="pct25" w:color="112233" w:themeColor="accent2" w:fill="DEEAF6" w:themeFill="accent1" w:themeFillTint="33"/>"#,
            "pct25;DEEAF6;112233;themeColor=accent2;themeFill=accent1;themeFillTint=33",
            Some("pct25;DEEAF6;112233"),
            1,
        ),
        (
            r#"<w:shd w:val="pct25" w:color="auto" w:fill="auto" w:themeFill="accent1"/>"#,
            "pct25;auto;auto;themeFill=accent1",
            None,
            1,
        ),
        (
            r#"<w:shd w:val="clear" w:color="auto" w:fill="auto" w:themeFill="accent1" w:themeFillTint="33"/>"#,
            "auto;themeColor=accent1;themeTint=33",
            None,
            1,
        ),
        (
            r#"<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>"#,
            "#FFFF00",
            Some("#FFFF00"),
            0,
        ),
    ];
    for (markup, read, stored, count) in cases {
        let file = document(
            &format!(r"<w:p><w:r><w:rPr>{markup}</w:rPr><w:t>x</w:t></w:r></w:p>"),
            &format!(
                r#"<w:style w:type="paragraph" w:styleId="P1"><w:name w:val="P1"/><w:pPr>{markup}</w:pPr></w:style><w:style w:type="character" w:styleId="C1"><w:name w:val="C1"/><w:rPr>{markup}</w:rPr></w:style>"#
            ),
        );
        let (replayed, warnings) = replay(&file);
        assert_eq!(warnings.len(), 3 * count, "{markup}: {warnings:?}");
        for path in [RUN, "/styles/P1", "/styles/C1"] {
            assert_value(&file, path, "shading", read);
            assert_eq!(
                count,
                usize::from(warnings.iter().any(|w| w.contains(path)))
            );
            let node = replayed.get(path).unwrap();
            let value = node
                .view()
                .format()
                .unwrap()
                .find(|property| property.key() == "shading")
                .map(|property| property.to_string());
            assert_eq!(value.as_deref(), stored, "{path} {markup}");
        }
    }
}

#[test]
fn plain_word_shading_is_a_fill() {
    let file = document(
        r#"<w:p><w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        "",
    );
    let before = file.to_bytes().unwrap();
    for key in ["fill", "shading"] {
        assert_value(&file, RUN, key, "#FFFF00");
        let same = file.set(RUN, props(&[(key, "#FFFF00")])).unwrap();
        assert_eq!(same.to_bytes().unwrap(), before);
        let changed = file.set(RUN, props(&[(key, "#00FF00")])).unwrap();
        assert_value(&changed, RUN, "fill", "#00FF00");
        assert_value(&changed, RUN, "shading", "#00FF00");
        let cleared = file
            .set(
                RUN,
                Props::new().with(Key::wire(key), litchi_ops::PropValue::Null),
            )
            .unwrap();
        let node = cleared.get(RUN).unwrap();
        assert!(
            !node
                .view()
                .format()
                .unwrap()
                .any(|property| matches!(property.key(), "fill" | "shading"))
        );
    }
    assert_eq!(file.query("run[fill=#FFFF00]").unwrap().count(), 1);
    // A theme fill without its tint is another color.
    let tinted = document(
        r#"<w:p><w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="D9E2F3" w:themeFill="accent1" w:themeFillTint="33"/></w:rPr><w:t>x</w:t></w:r></w:p>"#,
        "",
    );
    let plain = tinted.set(RUN, props(&[("fill", "accent1")])).unwrap();
    assert_value(&plain, RUN, "fill", "accent1");
}

#[test]
fn refused_paragraph_formatting_names_the_paragraph() {
    for (content, named) in [
        (
            r"<w:sdt><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt>",
            "content control",
        ),
        (
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
            "simple field",
        ),
    ] {
        let file = document(&format!("<w:p>{content}</w:p>"), "");
        let error = file
            .set("/body/p[1]", props(&[("font", "Arial")]))
            .unwrap_err();
        let error = std::error::Error::source(&error).unwrap().to_string();
        assert!(error.contains(named), "{error}");
        assert!(error.contains("paragraph"), "{error}");
        assert!(!error.contains("cell"), "{error}");
    }
}

#[test]
fn control_properties_are_direct_and_locked_or_bound_writes_fail() {
    let file = document(
        r#"
        <w:sdt><w:sdtPr><w:dropDownList w:lastValue="D"><w:listItem w:displayText="Draft" w:value="D"/><w:listItem w:value="X"/></w:dropDownList></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Draft</w:t></w:r></w:p></w:sdtContent></w:sdt>
        <w:sdt><w:sdtPr><w:lock w:val="contentLocked"/><w:date w:fullDate="2026-01-01T00:00:00Z"><w:dateFormat w:val="yyyy"/><w:lid w:val="en-US"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr></w:sdt>
        <w:sdt><w:sdtPr><w:dataBinding w:xpath="/n" w:storeItemID="{00000000-0000-0000-0000-000000000000}"/></w:sdtPr></w:sdt>"#,
        "",
    );
    let path = "/body/sdt[1]";
    assert_value(&file, path, "dropDown.lastValue", "D");
    assert_value(&file, path, "items", "Draft|D,X");
    assert_value(&file, "/body/sdt[2]", "editable", "false");
    assert_value(&file, "/body/sdt[2]", "date.lid", "en-US");
    let attrs = props(&[("tag", "a&b"), ("alias", "Label")]);
    let edit = file.set(path, attrs.clone()).unwrap();
    assert_value(&edit, path, "tag", "a&b");
    assert_value(&edit, path, "alias", "Label");
    assert_eq!(
        edit.set(path, attrs.clone()).unwrap().to_bytes().unwrap(),
        edit.to_bytes().unwrap()
    );
    for (target, reason) in [("/body/sdt[2]", "locked"), ("/body/sdt[3]", "data-bound")] {
        assert!(
            file.set(target, attrs.clone())
                .unwrap_err()
                .message()
                .contains(reason)
        );
    }
}

#[test]
fn control_warnings_keep_supported_properties_in_either_order() {
    use litchi_ops::batch::{Options, Unsupported};
    let file = document(
        "<w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
        "",
    );
    let mut keys = [("alias", "Label"), ("unknownName", "value")];
    for _ in 0..2 {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some("/body/sdt[1]".into());
        item.props = Some(props(&keys));
        let commit = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(commit.value().warnings.len(), 1);
        assert_eq!(
            commit.value().warnings[0].property_wire(),
            Some("unknownName")
        );
        assert_value(commit.file(), "/body/sdt[1]", "alias", "Label");
        keys.reverse();
    }
}

#[test]
fn paragraph_characters_apply_to_every_run_and_existing_marks() {
    let file = sample()
        .add(
            "/body/p[1]",
            NewNode::wire("run")
                .prop(Key::wire("text"), "y")
                .prop(Key::wire("bold"), true),
        )
        .unwrap()
        .file
        .add("/body", NewNode::wire("paragraph"))
        .unwrap()
        .file;
    let input = [
        ("bold", "true"),
        ("italic", "true"),
        ("strike", "true"),
        ("size", "14pt"),
        ("underline", "double"),
        ("color", "#AABBCC"),
        ("highlight", "yellow"),
    ];
    let before = file.to_bytes().unwrap();
    let commit = file
        .edit(|edit| {
            edit.set("/body > p", props(&input))?;
            Ok(())
        })
        .unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    for (name, value) in input {
        for path in [RUN, "/body/p[1]/r[2]"] {
            assert_value(&reopened, path, name, value);
        }
        assert_value(&reopened, "/body/p[2]", &format!("markRPr.{name}"), value);
    }
    assert!(
        !reopened
            .get("/body/p[1]")
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|p| p.key().starts_with("markRPr."))
    );
    assert_eq!(
        reopened
            .set("/body > p", props(&input))
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    for mut keys in [
        [
            ("bold", "false"),
            ("text", "new"),
            ("italic", "false"),
            ("markRPr.bold", "true"),
        ],
        [
            ("markRPr.bold", "true"),
            ("italic", "false"),
            ("text", "new"),
            ("bold", "false"),
        ],
    ] {
        let changed = reopened.set("/body/p[2]", props(&keys)).unwrap();
        assert_value(&changed, "/body/p[2]/r[1]", "bold", "false");
        assert_value(&changed, "/body/p[2]", "markRPr.bold", "true");
        assert_value(&changed, "/body/p[2]", "markRPr.italic", "false");
        keys[0] = ("Italic", "true");
        // The last of several values for one property wins.
        let changed = reopened.set("/body/p[2]", props(&keys)).unwrap();
        assert_value(&changed, "/body/p[2]/r[1]", "italic", "false");
    }
}

#[test]
fn styles_accept_the_shd_alias_without_duplicating_shading() {
    let path = "/styles/Ink";
    let file = sample()
        .add(
            "/styles",
            NewNode::wire("style")
                .with_props(props(&[("id", "Ink"), ("name", "Ink"), ("shd", "red")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    assert_value(&file, path, "shading", "#FF0000");
    let changed = file
        .set(path, props(&[("ShD", "pct25;FFFFFF;112233")]))
        .unwrap();
    assert_value(&changed, path, "shading", "pct25;FFFFFF;112233");
    assert_eq!(
        changed
            .query(r#"style[shd="pct25;FFFFFF;112233"]"#)
            .unwrap()
            .count(),
        1
    );
    for [a, b] in [["shd", "shading"], ["shading", "SHD"]] {
        let error = file
            .set(path, props(&[(a, "red"), (b, "blue")]))
            .unwrap_err();
        assert_eq!(error.property_wire(), Some(b));
    }
}
