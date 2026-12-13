//! A formatting assignment covers the original address and must be stable
//! under a second application to that same address.
use super::fixtures::case;
use litchi_ops::{Code, File, Key, open_bytes, props};

const FIRST: &str = "/body/p[1]/r[1]";

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn owner_is_selected_by_the_paragraph_mark() {
    for row in include_str!("paper.cases").lines() {
        let (name, bytes) = case(row);
        let file = open_bytes(bytes.clone()).unwrap();
        let key = name.split('-').nth(3).unwrap();
        let on = name.starts_with("pap-0-");
        assert_eq!(
            property(&file, FIRST, key).as_deref() == Some("true"),
            on,
            "{name}"
        );
        let change = props! {Key::wire(key)=>!on};
        let output = file.set(FIRST, change.clone()).unwrap().to_bytes().unwrap();
        assert!(output != bytes, "{name}");
        let result = open_bytes(output.clone()).unwrap();
        assert_eq!(
            property(&result, FIRST, key).as_deref() == Some("true"),
            !on,
            "{name}"
        );
        assert!(result.set(FIRST, change).unwrap().to_bytes().unwrap() == output);
    }
}

#[test]
fn table_cells_keep_the_native_table_cascade() {
    let path = "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]";
    for row in include_str!("tab.cases").lines() {
        let (name, bytes) = case(row);
        let file = open_bytes(bytes).unwrap();
        let (key, value) = match name.rsplit('-').next().unwrap() {
            "350801" => ("bold", "true"),
            "360801" => ("italic", "true"),
            "3c0801" => ("hidden", "true"),
            "532a01" => ("dstrike", "true"),
            "0c2a07" => ("highlight", "yellow"),
            "3e2a03" => ("underline", "double"),
            _ => panic!("unexpected table fixture {name}"),
        };
        assert_eq!(property(&file, path, key).as_deref(), Some(value), "{name}");
    }
}

#[test]
fn a_style_selection_cannot_hide_an_earlier_override() {
    for (name, key, value) in [
        ("space-1-0", "charSpacing", "0pt"),
        ("lid-1-0", "lang.latin", "en-US"),
        ("oldlid-0-0", "lang.latin", "en-US"),
        ("ul-1-0", "underline", "none"),
        ("size-0-2", "size", "11pt"),
        ("color-0-0", "color", "auto"),
    ] {
        let row = include_str!("mix.cases")
            .lines()
            .find(|s| s.split('\t').next() == Some(name))
            .unwrap();
        let (_, bytes) = case(row);
        let file = open_bytes(bytes.clone()).unwrap();
        let change = props! {Key::wire(key)=>value};
        let output = file.set(FIRST, change.clone()).unwrap().to_bytes().unwrap();
        assert!(output != bytes, "{name}");
        let result = open_bytes(output.clone()).unwrap();
        assert!(
            result.set(FIRST, change).unwrap().to_bytes().unwrap() == output,
            "{name}"
        );
        let doc = litchi_doc::Package::from_bytes(&output).unwrap().document();
        let paragraphs = doc.paragraphs().unwrap();
        for run in paragraphs[0].iter_runs() {
            for span in doc.formatting_spans(run).unwrap() {
                let p = span.properties();
                match key {
                    "charSpacing" => assert_eq!(p.char_spacing, Some(0)),
                    "lang.latin" => assert_eq!(p.language_id, Some(0x409)),
                    "underline" => {
                        assert_eq!(p.underline, litchi_doc::parts::chp::UnderlineStyle::None)
                    },
                    "size" => assert_eq!(p.font_size, Some(22)),
                    "color" => assert_eq!(p.color, None),
                    _ => unreachable!(),
                }
            }
        }
    }
}

#[test]
fn a_language_hidden_by_a_character_style_is_refused_atomically() {
    let mut refused = 0;
    for row in include_str!("locale.cases").lines() {
        let (name, bytes) = case(row);
        let file = open_bytes(bytes.clone()).unwrap();
        let mut parts = name.split('-');
        let opcode = parts.nth(2).unwrap();
        let style = parts.next().unwrap();
        for language in ["en-US", "fr-FR", "de-DE"] {
            let assignment = props! {Key::wire("lang.latin")=>language};
            let result = file.set(FIRST, assignment.clone());
            let masked = opcode != "414a"
                && matches!(
                    (style, language),
                    ("0", "en-US") | ("1", "fr-FR") | ("2", "en-US" | "fr-FR")
                );
            if masked {
                assert_eq!(
                    result.unwrap_err().code(),
                    Code::UnsupportedCapability,
                    "{name} {language}"
                );
                assert!(file.to_bytes().unwrap() == bytes);
                refused += 1;
            } else {
                let written = result.unwrap().to_bytes().unwrap();
                let reopened = open_bytes(written.clone()).unwrap();
                assert_eq!(
                    property(&reopened, FIRST, "lang.latin").as_deref(),
                    Some(language),
                    "{name}"
                );
                assert!(reopened.set(FIRST, assignment).unwrap().to_bytes().unwrap() == written);
            }
        }
    }
    assert_eq!(refused, 48);
}

#[test]
fn repeating_a_set_cannot_format_an_unselected_neighbor() {
    let mut refused = 0;
    for row in include_str!("join.cases").lines() {
        let (name, bytes) = case(row);
        let input = open_bytes(bytes.clone()).unwrap();
        let path = if name.starts_with("field-") {
            "/body/p[1]/r[6]"
        } else {
            FIRST
        };
        let key = name.trim_start_matches("field-").split('-').nth(1).unwrap();
        let variant = name.rsplit('-').nth(1).unwrap();
        for value in [false, true] {
            let op = props! {Key::wire(key)=>value};
            let result = input.set(path, op.clone());
            if variant != "3" && value == (variant != "1") {
                assert_eq!(
                    result.unwrap_err().code(),
                    Code::UnsupportedCapability,
                    "{name}"
                );
                assert!(input.to_bytes().unwrap() == bytes);
                refused += 1;
            } else if let Ok(file) = result {
                let written = file.to_bytes().unwrap();
                let repeated = open_bytes(written.clone()).unwrap().set(path, op).unwrap();
                assert!(repeated.to_bytes().unwrap() == written, "{name} {value}");
            } else {
                assert_eq!(variant, "3");
                assert_eq!(result.unwrap_err().code(), Code::UnsupportedCapability);
            }
        }
    }
    assert_eq!(refused, 36);
}

#[test]
fn a_leading_section_mark_keeps_the_heading_editable() {
    let row = include_str!("paper.cases")
        .lines()
        .find(|line| line.starts_with("pap-0-2-bold-single\t"))
        .unwrap();
    let (_, mut bytes) = case(row);
    assert_eq!(bytes[2560..2562], *b"T\0");
    bytes[2560..2562].copy_from_slice(&[0x0c, 0]);
    let file = open_bytes(bytes.clone()).unwrap();
    assert_eq!(property(&file, FIRST, "bold").as_deref(), Some("true"));
    let assignment = props! {Key::wire("bold")=>false};
    let edited = file.set(FIRST, assignment.clone()).unwrap();
    assert_eq!(file.text().unwrap(), edited.text().unwrap());
    let out = edited.to_bytes().unwrap();
    assert!(out != bytes);
    let reopened = open_bytes(out.clone()).unwrap();
    assert_eq!(property(&reopened, FIRST, "bold").as_deref(), Some("false"));
    assert!(reopened.set(FIRST, assignment).unwrap().to_bytes().unwrap() == out);
}

#[test]
fn a_late_language_conflict_rolls_back_the_transaction() {
    let row = include_str!("locale.cases")
        .lines()
        .find(|line| line.starts_with("locale-6d48-6d48-0-1\t"))
        .unwrap();
    let (_, bytes) = case(row);
    let file = open_bytes(bytes.clone()).unwrap();
    let result = file.edit(|edit| {
        edit.set("/body/p[2]", props! {Key::wire("italic")=>true})?;
        edit.set(FIRST, props! {Key::wire("lang.latin")=>"en-US"})?;
        Ok(())
    });
    assert_eq!(result.unwrap_err().code(), Code::UnsupportedCapability);
    assert!(file.to_bytes().unwrap() == bytes);
}
