//! The CLI and a JSON null share the same reset and warning paths.
use super::{arg, expect, fixture, text_of};
use serde_json::json;

#[test]
fn clear_keeps_strings_literal_and_does_not_write_an_absent_override() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("words.docx");
    let f = arg(&file);
    let path = "/body/p[1]/r[1]";
    expect(0, ["create", f]);
    expect(
        0,
        [
            "add",
            f,
            "/body",
            "--type",
            "p",
            "--prop",
            "text=before",
            "--prop",
            "bold=true",
        ],
    );
    for literal in ["none", "null"] {
        expect(
            0,
            [
                "set",
                f,
                path,
                "--clear",
                "bold",
                "--prop",
                &format!("text={literal}"),
            ],
        );
        assert_eq!(text_of(&file, path), json!(literal));
        let bytes = std::fs::read(&file).unwrap();
        let result = expect(
            0,
            [
                "set", f, path, "--clear", "bold", "--clear", "italic", "--json",
            ],
        );
        assert_eq!(result.json()["results"][0]["changed"], false);
        for args in [
            ["--prop", "bold=true", "--clear", "Bold"],
            ["--clear", "Bold", "--prop", "bold=true"],
            ["--clear", "Bold", "--clear", "bold"],
        ] {
            expect(4, ["set", f, path].into_iter().chain(args));
        }
        assert_eq!(std::fs::read(&file).unwrap(), bytes);
    }
}

#[test]
fn unremovable_table_flag_is_named_and_invalid_values_still_fail() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("layout.docx");
    let f = arg(&file);
    let path = "/body/tbl[1]";
    for mode in ["set", "--atomic", "--best-effort"] {
        std::fs::copy(
            fixture("microsoft-office/word/word-tables-layout.docx"),
            &file,
        )
        .unwrap();
        for invalid in [false, true] {
            let before = std::fs::read(&file).unwrap();
            let (name, value) = if invalid {
                ("rowBandSize", "-1")
            } else {
                ("caption", "none")
            };
            let batch =
                json!([{"command":"set","path":path,"props":{"FIRSTcolumn":null,(name):value}}])
                    .to_string();
            let prop = format!("{name}={value}");
            let args = if mode == "set" {
                vec!["set", f, path, "--clear", "FIRSTcolumn", "--prop", &prop]
            } else {
                vec!["batch", f, mode, "--commands", &batch]
            };
            let status = if invalid && mode != "--best-effort" {
                4
            } else {
                9
            };
            let result = expect(
                status,
                args.into_iter().chain(["--unsupported", "warn", "--json"]),
            );
            if invalid {
                assert!(format!("{}{}", result.stderr, result.stdout).contains("invalid_value"));
                assert_eq!(std::fs::read(&file).unwrap(), before);
            } else {
                let report = result.json();
                let warning = &report["results"][0]["warnings"][0];
                assert_eq!(warning["code"], "unsupported_property");
                assert_eq!(warning["property"], "FIRSTcolumn");
                let node = expect(0, ["get", f, path, "--json"]).json();
                assert_eq!(node["format"]["caption"], "none");
            }
        }
    }
}

fn ordered_pair(path: &str, reset: &str, key: &str, value: &str, status: i32) {
    let dir = tempfile::tempdir().unwrap();
    let source = if path.starts_with("/slide") {
        fixture("ooxml/pptx/shapes.pptx")
    } else {
        fixture("microsoft-office/word/word-tables-layout.docx")
    };
    let file = dir.path().join(source.file_name().unwrap());
    let f = arg(&file);
    let set = format!("--prop={key}={value}");
    let clear = format!("--clear={reset}");
    let assignment = format!(r#""{key}":"{value}""#);
    let removal = format!(r#""{reset}":null"#);
    for (first, last, a, b) in [
        (&clear, &set, &removal, &assignment),
        (&set, &clear, &assignment, &removal),
    ] {
        std::fs::copy(&source, &file).unwrap();
        let flags = ["--json", "--unsupported", "warn"];
        let single = expect(
            status,
            ["set", f, path, first, last].into_iter().chain(flags),
        );
        let expected = std::fs::read(&file).unwrap();
        // Preserve the wire order even in builds where serde_json sorts map keys.
        let batch = format!(r#"[{{"command":"set","path":"{path}","props":{{{a},{b}}}}}]"#);
        for mode in ["--atomic", "--best-effort"] {
            std::fs::copy(&source, &file).unwrap();
            let result = expect(
                status,
                ["batch", f, mode, "--commands", &batch]
                    .into_iter()
                    .chain(flags),
            );
            assert_eq!(
                single.json()["results"][0]["warnings"],
                result.json()["results"][0]["warnings"]
            );
            assert!(
                std::fs::read(&file).unwrap() == expected,
                "{path} {first} {last} {mode}"
            );
        }
    }
}

#[test]
fn clear_and_prop_follow_the_same_order_as_json() {
    for path in ["/body/tbl[1]", "/body/tbl[1]/tr[1]/tc[1]"] {
        ordered_pair(path, "border.all", "border.top", "single;8;0000FF", 0);
        ordered_pair(path, "border.top", "border.all", "single;8;0000FF", 0);
    }
    ordered_pair("/body/p[1]/r[1]", "font.latin", "font.ascii", "Aptos", 0);
    ordered_pair(
        "/body/p[1]/r[1]",
        "underline",
        "underline.color",
        "0000FF",
        0,
    );
    ordered_pair(
        "/",
        "docDefaults.font",
        "docDefaults.font.hAnsi",
        "Aptos",
        0,
    );
    for part in ["textOutline.color", "textOutline.width"] {
        ordered_pair("/slide[1]/shape[1]", part, "textOutline", "1pt:00FF00", 9);
    }
}

#[test]
fn interleaved_clears_preserve_their_positions_with_option_values() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("microsoft-office/word/word-tables-layout.docx");
    let file = dir.path().join("mixed.docx");
    let f = arg(&file);
    let path = "/body/tbl[1]";
    let props = r#"{"border.all":null,"border.top":"single;8;0000FF","caption":"none","direction":null,"border.left":"double;8;FF0000"}"#;
    let json = format!(r#"[{{"command":"set","path":"{path}","props":{props}}}]"#);
    std::fs::copy(&source, &file).unwrap();
    expect(0, ["batch", f, "--commands", &json]);
    let expected = std::fs::read(&file).unwrap();
    for verb in ["set", "replace"] {
        std::fs::copy(&source, &file).unwrap();
        expect(
            0,
            [
                verb,
                f,
                path,
                "--clear",
                "border.all",
                "--prop",
                "border.top=single;8;0000FF",
                "--json",
                "--prop=caption=none",
                "--clear=direction",
                "--prop",
                "border.left=double;8;FF0000",
            ],
        );
        assert!(std::fs::read(&file).unwrap() == expected);
    }
}

#[test]
fn row_height_rule_changes_follow_assignment_order() {
    for clear in ["height.exact", "height.atLeast", "height"] {
        for set in ["height.exact", "height.atLeast", "height"] {
            if clear != set {
                ordered_pair("/body/tbl[1]/tr[1]", clear, set, "40pt", 0);
            }
        }
    }
}

#[test]
fn required_word_keys_are_named_on_reset() {
    let dir = tempfile::tempdir().unwrap();
    let source = fixture("microsoft-office/word/word-math-navigation.docx");
    let file = dir.path().join("required.docx");
    let f = arg(&file);
    for (path, name) in [
        ("/styles/Normal", "NaMe"),
        ("/numbering/num[1]", "ABSTRACTnumId"),
    ] {
        for mode in ["set", "--atomic", "--best-effort"] {
            std::fs::copy(&source, &file).unwrap();
            let batch =
                format!(r#"[{{"command":"set","path":"{path}","props":{{"{name}":null}}}}]"#);
            let args = if mode == "set" {
                vec!["set", f, path, "--clear", name]
            } else {
                vec!["batch", f, mode, "--commands", &batch]
            };
            let warning = expect(
                9,
                args.into_iter().chain(["--unsupported", "warn", "--json"]),
            )
            .json();
            assert_eq!(warning["results"][0]["warnings"][0]["property"], name);
            assert!(std::fs::read(&file).unwrap() == std::fs::read(&source).unwrap());
        }
    }
    // On add, a null reference can still accompany a new definition.
    expect(
        0,
        [
            "batch",
            f,
            "--commands",
            r#"[{"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":null,"level0.format":"decimal","level0.text":"%1."}}]"#,
        ],
    );
}

#[test]
fn unsupported_odt_reset_keeps_other_formatting_in_warning_mode() {
    let dir = tempfile::tempdir().unwrap();
    let file = dir.path().join("format.odt");
    let f = arg(&file);
    let path = "/body/p[1]/r[1]";
    let batch =
        r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"BoLd":null,"italic":true}}]"#;
    for mode in ["set", "--atomic", "--best-effort"] {
        std::fs::copy(fixture("odf/corpus/writer-paragraph-styles.odt"), &file).unwrap();
        let args = if mode == "set" {
            vec!["set", f, path, "--clear", "BoLd", "--prop", "italic=true"]
        } else {
            vec!["batch", f, mode, "--commands", batch]
        };
        let report = expect(
            9,
            args.into_iter().chain(["--unsupported", "warn", "--json"]),
        )
        .json();
        let warning = &report["results"][0]["warnings"][0];
        assert_eq!(warning["property"], "BoLd");
        assert_eq!(warning["code"], "unsupported_property");
        assert_eq!(
            expect(0, ["get", f, path, "--json"]).json()["format"]["italic"],
            true
        );
    }
}
