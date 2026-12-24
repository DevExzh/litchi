//! Character styles as written and rendered by Calc.

use super::{Must, NewNode, content_xml, json, props, styled_inputs, text};
use litchi_ops::{Code, Key, PropValue, open_bytes};

const PATH: &str = "/S/A1/run[2]";

fn input(attrs: &str, run: &str) -> [Vec<u8>; 2] {
    styled_inputs(
        &format!(
            r#"<style:style style:name="T" style:family="text"><style:text-properties {attrs}/></style:style>"#
        ),
        &format!(
            r#"<table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>q<text:span text:style-name="T">{run}</text:span></text:p></table:table-cell></table:table-row>"#
        ),
    )
}

#[test]
fn overrides_and_decorations_move_together() {
    let source = r##"style:use-window-font-color="true" fo:color="#00aa11" style:text-line-through-type="double" style:text-line-through-text="X" style:text-line-through-width="bold" style:text-line-through-mode="skip-white-space" style:text-line-through-color="#ffffff" style:text-underline-style="none" style:text-underline-type="double" style:text-underline-width="bold" fo:font-size="1cm""##;
    for bytes in input(source, "x") {
        let file = open_bytes(bytes.clone()).must();
        let format = &json(&file, PATH)["format"];
        assert!(format["color"].is_null());
        assert_eq!(format["strike"], true);
        assert_eq!(format["underline"], "double");
        assert_eq!(format["size"], "28.35pt");
        let same = file
            .set(
                PATH,
                props! {
                    Key::wire("size") => "28.35pt",
                    Key::wire("strike") => true,
                    Key::wire("underline") => "double"
                },
            )
            .must();
        assert_eq!(same.to_bytes().must(), bytes);
        let off = file
            .set(
                PATH,
                props! {
                    Key::wire("color") => "#00AA11",
                    Key::wire("strike") => false,
                    Key::wire("underline") => "none"
                },
            )
            .must();
        let f = &json(&off, PATH)["format"];
        assert_eq!(f["color"], "#00AA11");
        assert_eq!(f["strike"], false);
        assert_eq!(f["underline"], "none");
        let xml = content_xml(&off);
        let style = xml
            .split("style:name=\"Litchi_T")
            .nth(1)
            .unwrap()
            .split("</style:style>")
            .next()
            .unwrap();
        for stale in [
            "use-window-font-color",
            "-width=\"bold\"",
            "line-through-color",
            "line-through-text",
            "line-through-mode",
        ] {
            assert!(!style.contains(stale), "{style}");
        }
        let cleared = file
            .set(
                PATH,
                props! {
                    Key::wire("strike") => PropValue::Null,
                    Key::wire("underline") => PropValue::Null
                },
            )
            .must();
        let f = &json(&cleared, PATH)["format"];
        assert!(f["strike"].is_null() && f["underline"].is_null());
    }
}

#[test]
fn script_changes_use_the_requested_format_in_both_orders() {
    let attrs = r#"fo:font-weight="bold" style:font-weight-asian="normal" style:font-weight-complex="normal" fo:font-size="20pt" style:font-size-asian="11pt" style:font-size-complex="12pt" style:font-style-asian="italic" style:font-name-asian="Sans" style:font-name-complex="Arabic""#;
    for (word, size, font) in [("東京", "11pt", "Sans"), ("سلام", "12pt", "Arabic")] {
        for bytes in input(attrs, word) {
            let file = open_bytes(bytes.clone()).must();
            let f = &json(&file, PATH)["format"];
            assert_eq!(f["size"], size);
            assert_eq!(f["font"], font);
            assert_eq!(f["bold"], false);
            let same = file
                .set(
                    PATH,
                    props! {
                        Key::wire("size") => size,
                        Key::wire("bold") => false,
                        Key::wire("font") => font
                    },
                )
                .must();
            assert_eq!(same.to_bytes().must(), bytes);
        }
        for bytes in input(attrs, "Latin") {
            let file = open_bytes(bytes).must();
            for props in [
                props! {Key::wire("text")=>word,Key::wire("bold")=>true,Key::wire("size")=>"20pt"},
                props! {Key::wire("size")=>"20pt",Key::wire("bold")=>true,Key::wire("text")=>word},
            ] {
                let edited = file.set(PATH, props).must();
                assert_eq!(text(&edited, PATH), word);
                let f = &json(&edited, PATH)["format"];
                assert_eq!(f["bold"], true);
                assert_eq!(f["size"], "20pt");
            }
        }
    }
}

#[test]
fn run_whitespace_survives_styles_adds_and_repeated_edits() {
    for bytes in input("fo:language=\"en\"", "plain") {
        let file = open_bytes(bytes.clone()).must();
        for value in ["a\nb", "a\rb", "a\tb", " a  b ", "\t\n x \t\t"] {
            for props in [
                props! {Key::wire("bold")=>true,Key::wire("text")=>value},
                props! {Key::wire("text")=>value,Key::wire("bold")=>true},
            ] {
                let set = file.set(PATH, props).must();
                assert_eq!(text(&set, PATH), value);
                assert_eq!(text(&set, "/S/A1"), format!("q{value}"));
                let same = set.set(PATH, props! {Key::wire("text")=>value}).must();
                assert_eq!(set.to_bytes().must(), same.to_bytes().must());
                let styled = same.set(PATH, props! {Key::wire("italic")=>true}).must();
                assert_eq!(text(&styled, PATH), value);
                let replaced = styled.set(PATH, props! {Key::wire("text")=>"other"}).must();
                assert_eq!(text(&replaced, "/S/A1"), "qother");
            }
            let added = file
                .add("/S/A1", NewNode::wire("run").prop(Key::wire("text"), value))
                .must();
            assert_eq!(text(&added.file, "/S/A1/run[3]"), value);
        }
        assert_eq!(file.to_bytes().must(), bytes);
    }
}

#[cfg(feature = "xlsx")]
#[test]
#[ignore = "requires LibreOffice Calc and GNU timeout"]
fn calc_exports_visible_run_properties() {
    use std::{fs, process::Command};
    let styles = r##"<style:style style:name="T" style:family="text"><style:text-properties style:use-window-font-color="true" fo:color="#00aa11" style:text-line-through-type="single" style:text-underline-style="solid" style:text-underline-width="bold" style:font-size-asian="11pt" style:font-size-complex="11pt" style:font-weight-asian="normal" style:font-weight-complex="normal"/></style:style>"##;
    let mut rows = String::from("<table:table-column/>");
    for word in ["R", "東京", "سلام", "clear"] {
        rows.push_str(&format!(r#"<table:table-row><table:table-cell office:value-type="string"><text:p>q<text:span text:style-name="T">{word}</text:span></text:p></table:table-cell></table:table-row>"#));
    }
    rows.push_str(r#"<table:table-row><table:table-cell office:value-type="string"><text:p>q<text:span>add</text:span></text:p></table:table-cell></table:table-row>"#);
    for (ext, bytes) in ["ods", "fods"]
        .into_iter()
        .zip(styled_inputs(styles, &rows))
    {
        // Calc uses the XML declaration to recognize flat ODF on import.
        let bytes = if ext == "fods" {
            [
                b"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n".as_slice(),
                &bytes,
            ]
            .concat()
        } else {
            bytes
        };
        let mut file = open_bytes(bytes).must();
        for row in 1..=3 {
            let props = props! {
                Key::wire("bold") => true,
                Key::wire("italic") => true,
                Key::wire("size") => "20pt",
                Key::wire("font") => "DejaVu Sans",
                Key::wire("color") => "#00AA11",
                Key::wire("strike") => false,
                Key::wire("underline") => "none"
            };
            file = file.set(format!("/S/A{row}/run[2]").as_str(), props).must();
        }
        file = file
            .set(
                "/S/A4/run[2]",
                props! {
                    Key::wire("strike") => PropValue::Null,
                    Key::wire("underline") => PropValue::Null,
                    Key::wire("color") => "#00AA11"
                },
            )
            .must();
        file = file
            .set(
                "/S/A5/run[2]",
                props! {
                    Key::wire("strike") => true,
                    Key::wire("underline") => "double"
                },
            )
            .must();
        let dir = tempfile::tempdir().unwrap();
        let input = dir.path().join(format!("sample.{ext}"));
        fs::write(&input, file.to_bytes().must()).unwrap();
        let out = Command::new("timeout")
            .args(["-k", "10", "120", "soffice", "--headless"])
            .arg(format!(
                "-env:UserInstallation=file://{}/profile",
                dir.path().display()
            ))
            .args(["--convert-to", "xlsx", "--outdir"])
            .arg(dir.path())
            .arg(&input)
            .output()
            .unwrap();
        assert!(out.status.success(), "Calc failed: {out:?}");
        let exported =
            open_bytes(fs::read(input.with_extension("xlsx")).expect("Calc export")).must();
        for row in 1..=3 {
            let f = &json(&exported, &format!("/S/A{row}/run[2]"))["format"];
            assert_eq!(f["color"], "#00AA11", "{ext} {row} {f}");
            assert_eq!(f["bold"], true);
            assert_eq!(f["italic"], true);
            assert_eq!(f["size"], "20pt");
            assert_eq!(f["font"], "DejaVu Sans");
            assert!(f["strike"].is_null() && f["underline"].is_null(), "{f}");
        }
        let cleared = &json(&exported, "/S/A4/run[2]")["format"];
        assert!(cleared["strike"].is_null() && cleared["underline"].is_null());
        let added = &json(&exported, "/S/A5/run[2]")["format"];
        assert_eq!(added["strike"], true);
        assert_eq!(added["underline"], "double");
    }
}

#[test]
fn child_face_wins_and_parents_can_follow_children() {
    let styles = r#"<style:style style:name="T" style:family="text" style:parent-style-name="Child"><style:text-properties style:font-name="Serif"/></style:style>"#;
    let common = r#"<office:styles><style:style style:name="Child" style:family="text" style:parent-style-name="Base"><style:text-properties fo:font-style="italic"/></style:style><style:style style:name="Base" style:family="text"><style:text-properties fo:font-family="Arial" fo:font-weight="bold"/></style:style></office:styles>"#;
    let [_, flat] = styled_inputs(
        styles,
        r#"<table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>q<text:span text:style-name="T">word</text:span></text:p></table:table-cell></table:table-row>"#,
    );
    let xml = String::from_utf8(flat).unwrap().replace(
        "<office:automatic-styles>",
        &format!("{common}<office:automatic-styles>"),
    );
    let file = open_bytes(xml.into_bytes()).must();
    let f = &json(&file, PATH)["format"];
    assert_eq!(f["font"], "Serif");
    assert_eq!(f["bold"], true);
    assert_eq!(f["italic"], true);
}

#[test]
fn removing_a_rich_cell_keeps_the_other_cells_and_undo_restores_the_source() {
    let rows = r#"<table:table-column table:number-columns-repeated="3"/><table:table-row table:number-rows-repeated="3"><table:table-cell office:value-type="string" table:number-columns-repeated="3"><text:p>q<text:span>old</text:span></text:p></table:table-cell></table:table-row>"#;
    for bytes in styled_inputs("", rows) {
        let added = open_bytes(bytes)
            .must()
            .add(
                "/S/B2",
                NewNode::wire("run")
                    .prop(Key::wire("text"), "new")
                    .prop(Key::wire("italic"), true),
            )
            .must()
            .file;
        let bytes = added.to_bytes().must();
        let commit = added.edit(|tx| tx.remove("/S/B2")).must();
        let after = commit.file();
        assert_eq!(json(after, "/S/B2")["format"]["empty"], true);
        assert!(after.get("/S/B2/run[1]").is_err());
        for at in ["A2", "C2", "B1", "B3"] {
            assert_eq!(text(after, &format!("/S/{at}/run[2]")), "old");
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .must()
                .to_bytes()
                .must(),
            bytes
        );
    }
}

#[test]
fn other_namespace_prefixes_are_not_corruption() {
    let [_, flat] = input(r#"fo:font-weight="bold""#, "plain");
    let source = String::from_utf8(flat).unwrap();
    for from in ["office", "fo", "style", "text"] {
        let mut xml = source.replace(&format!("xmlns:{from}="), "xmlns:other=");
        for prefix in ["<", "</", " "] {
            xml = xml.replace(&format!("{prefix}{from}:"), &format!("{prefix}other:"));
        }
        let file = open_bytes(xml.as_bytes().to_vec()).must();
        assert_eq!(
            file.set(PATH, props! {Key::wire("bold")=>false})
                .unwrap_err()
                .code(),
            Code::UnsupportedProperty,
            "{from}",
        );
        let add = file.add(
            "/S/A1",
            NewNode::wire("run").prop(Key::wire("text"), "extra"),
        );
        assert_eq!(
            add.err().unwrap().code(),
            Code::UnsupportedProperty,
            "{from}"
        );
        assert_eq!(file.to_bytes().must(), xml.as_bytes());
    }
}

#[test]
fn equal_edits_repair_only_incomplete_script_formatting() {
    let western = r#"fo:font-weight="bold" fo:font-style="italic" fo:font-size="20pt" fo:font-family="DejaVu Sans""#;
    for word in ["Latin", "iPhone手机سلام", "手机سلامLatin"] {
        for bytes in input(western, word) {
            let file = open_bytes(bytes.clone()).must();
            // Exception to byte equality: a family without a face, or a
            // matching first script with missing or different later scripts,
            // does not yet give Calc the requested formatting.
            for props in [
                props! {Key::wire("font")=>"DejaVu Sans",Key::wire("bold")=>true,Key::wire("size")=>"20pt",Key::wire("italic")=>true},
                props! {Key::wire("italic")=>true,Key::wire("size")=>"20pt",Key::wire("bold")=>true,Key::wire("font")=>"DejaVu Sans"},
            ] {
                let edited = file.set(PATH, props.clone()).must();
                let xml = content_xml(&edited);
                assert!(xml.contains(r#"style:font-name="DejaVu Sans""#));
                if word != "Latin" {
                    for suffix in ["asian", "complex"] {
                        for (name, value) in [
                            ("name", "DejaVu Sans"),
                            ("weight", "bold"),
                            ("style", "italic"),
                            ("size", "20pt"),
                        ] {
                            assert!(
                                xml.contains(&format!(r#"style:font-{name}-{suffix}="{value}""#))
                            );
                        }
                    }
                }
                assert_eq!(
                    edited.set(PATH, props).must().to_bytes().must(),
                    edited.to_bytes().must()
                );
            }
        }
    }
    let calc = r#"style:font-name="DejaVu Sans" style:font-name-asian="DejaVu Sans" fo:font-weight="bold" style:font-weight-asian="700" fo:font-style="italic" style:font-style-asian="italic" fo:font-size="20pt" style:font-size-asian="20.0pt""#;
    for bytes in input(calc, "iPhone手机") {
        let file = open_bytes(bytes.clone()).must();
        let same = file.set(PATH, props! {Key::wire("bold")=>true,Key::wire("italic")=>true,Key::wire("size")=>"20pt",Key::wire("font")=>"DejaVu Sans"}).must();
        assert_eq!(same.to_bytes().must(), bytes);
    }
    for bytes in input(
        r#"fo:font-weight="normal" style:font-weight-asian="bold""#,
        "iPhone手机",
    ) {
        let file = open_bytes(bytes).must();
        let edited = file.set(PATH, props! {Key::wire("bold")=>false}).must();
        assert!(content_xml(&edited).contains(r#"style:font-weight-asian="normal""#));
    }
}

#[test]
fn converted_string_cell_keeps_its_short_value_type_prefix() {
    let [_, flat] = input(r#"fo:font-family="Sans""#, "Latin");
    let xml = String::from_utf8(flat).unwrap().replace(
        "office:value-type=",
        r#"xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:value-type="#,
    );
    let file = open_bytes(xml.into_bytes()).must();
    let edited = file.set(PATH, props! {Key::wire("font")=>"Sans"}).must();
    let result = content_xml(&edited);
    assert!(result.contains(r#"o:value-type="string""#));
    assert_eq!(result.matches(":value-type=").count(), 1);
    assert!(result.contains(r#"style:font-name="Sans""#));
}
