#![cfg(feature = "rtf")]
//! Replaying edits to retained RTF controls through the unified surface.

use litchi_ops::{BatchItem, BatchMode, File, Key, Props, open_bytes};

const SECTION: &str = "/section[1]";
const ROW: &str = "/body/tbl[1]/tr[1]";
const CELL: &str = "/body/tbl[1]/tr[1]/tc[2]";
const PICTURE: &str = "/body/p[1]/picture[1]";
const FIELD: &str = "/field[1]";
const LINK: &str = "/body/p[1]/hyperlink[1]";

const EDITS: &[(&str, &str, &str)] = &[
    (SECTION, "pageNumFmt", "lowerRoman"),
    (SECTION, "pageStart", "7"),
    (SECTION, "columns.separator", "true"),
    (SECTION, "direction", "rtl"),
    (ROW, "header", "true"),
    (ROW, "cantSplit", "true"),
    (ROW, "height", "24pt"),
    (CELL, "valign", "bottom"),
    (PICTURE, "width", "5.08cm"),
    (PICTURE, "height", "2.54cm"),
    (FIELD, "fldLock", "true"),
    (LINK, "url", "https://example.org"),
    (LINK, "anchor", "Start"),
    (LINK, "tooltip", "New tip"),
    (LINK, "tgtFrame", "_blank"),
];

fn source(codepage: u16, extra: &str) -> String {
    format!(
        r#"{{\rtf1\ansi\ansicpg{codepage}\sectd\cols2\pard Start{extra}{{\field{{\*\fldinst HYPERLINK "old"}}{{\fldrslt{{\b label}}}}}}{{\pict\pngblip\picw20\pich10\picwgoal1440\pichgoal720 89504e470d0a1a0a0000000d49484452}}end\par
\trowd\cellx1440\clvertalt\cellx2880\pard\intbl One\cell Two\cell\row
\pard Tail\par}}"#
    )
}

fn check(file: &File, path: &str, key: &str, expected: &str) {
    let property = file
        .get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string());
    assert_eq!(property.as_deref(), Some(expected), "{path} {key}");
}

#[test]
fn retained_controls_survive_opaque_and_multibyte_neighbors() {
    for page in [1250, 1251, 1252, 1253] {
        for extra in [
            r"{\*\future\trkeep\picwgoal9 hidden}",
            r"{\*\vendor\bin5 {}\\x}",
            r"{\b outer{\i inner}}",
            r"{\uc2\u945??}",
            r"{\uc0\u12354}",
            r"\'e9\future42 ",
        ] {
            let before = source(page, extra);
            let original = open_bytes(before.as_bytes().to_vec()).unwrap();
            for &(path, key, value) in EDITS {
                let after = original
                    .set(path, Props::new().with(Key::wire(key), value))
                    .unwrap_or_else(|err| panic!("{page} {extra} {path} {key}: {err}"));
                let bytes = after.to_bytes().unwrap();
                assert!(
                    String::from_utf8_lossy(&bytes).contains(extra),
                    "{key}: {extra}"
                );
                let reopened = open_bytes(bytes).unwrap();
                check(&reopened, path, key, value);
                assert_eq!(reopened.text().unwrap(), original.text().unwrap());
            }
            assert_eq!(original.to_bytes().unwrap(), before.as_bytes());
        }
    }
}

#[test]
fn serialized_sets_replay_atomically_and_reverse() {
    let before = source(1252, r"{\*\vendor keep}");
    let file = open_bytes(before.as_bytes().to_vec()).unwrap();
    let items: Vec<_> = EDITS
        .iter()
        .map(|&(path, key, value)| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::new().with(Key::wire(key), value));
            item
        })
        .collect();
    let wire = serde_json::to_string(&items).unwrap();
    let commands: Vec<BatchItem<'_>> = serde_json::from_str(&wire).unwrap();
    let commit = file.batch(commands, BatchMode::Atomic).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let after = open_bytes(bytes.clone()).unwrap();
    for &(path, key, value) in EDITS {
        check(&after, path, key, value);
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before.as_bytes()
    );
    assert_eq!(
        commit.patch().apply(&file).unwrap().to_bytes().unwrap(),
        bytes
    );
}

#[test]
fn blank_document_dump_reports_retained_groups_and_only_emits_replayable_commands() {
    let file = open_bytes(source(1252, "").into_bytes()).unwrap();
    let mut changed = file;
    for &(path, key, value) in EDITS {
        changed = changed
            .set(path, Props::new().with(Key::wire(key), value))
            .unwrap();
    }
    let dump = changed.dump().unwrap();
    for path in [SECTION, FIELD, LINK, PICTURE, "/body/tbl[1]"] {
        assert!(
            dump.warnings()
                .iter()
                .any(|warning| warning.message().contains(path)),
            "{path}: {:?}",
            dump.warnings()
        );
    }
    let blank = litchi_ops::create(litchi_core::FileFormat::Rtf).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(replay.file().dump().unwrap().items(), dump.items());
}

#[test]
fn decoys_do_not_shift_fields_and_ambiguous_layouts_are_refused() {
    let before = source(
        1252,
        r"{\*\future{\field{\*\fldinst PAGE}}{\pict\pngblip 00}{\trowd\cellx900}}",
    )
    .replace(r"\sectd", r"\sectd\sectd");
    let file = open_bytes(before.as_bytes().to_vec()).unwrap();
    for &(path, key, value) in EDITS {
        if matches!(path, FIELD | LINK) {
            let after = file
                .set(path, Props::new().with(Key::wire(key), value))
                .unwrap();
            let bytes = after.to_bytes().unwrap();
            assert!(
                String::from_utf8_lossy(&bytes).contains(r"{\*\future{\field{\*\fldinst PAGE}}")
            );
            check(&open_bytes(bytes).unwrap(), path, key, value);
            continue;
        }
        let error = file
            .set(path, Props::new().with(Key::wire(key), value))
            .unwrap_err();
        assert_eq!(
            error.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{key}: {error}"
        );
    }
    assert_eq!(file.to_bytes().unwrap(), before.as_bytes());
}

#[test]
fn a_late_refusal_discards_earlier_edits() {
    let before = source(1252, "").replace(
        r#"HYPERLINK "old""#,
        r#"HYPERLINK "old"{\*\extra\bin3 {}x}"#,
    );
    let file = open_bytes(before.as_bytes().to_vec()).unwrap();
    let error = file
        .edit(|edit| {
            edit.set(ROW, Props::new().with(Key::wire("header"), true))?;
            edit.set(LINK, Props::new().with(Key::wire("url"), "new"))
        })
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), before.as_bytes());
}

#[test]
fn producer_wrappers_and_document_defaults_stay_outside_the_splices() {
    let before = source(1252, "")
        .replace(r"\sectd", r"\ltrsect\pgndec\sectd\ltrsect\pgndec")
        .replace(r"{\field", r"{{\field")
        .replace(r"{\pict", r"}{\pict")
        .replace(r"\row", r"{\fs20 \row }");
    let file = open_bytes(before.as_bytes().to_vec()).unwrap();
    for &(path, key, value) in EDITS {
        let edited = file
            .set(path, Props::new().with(Key::wire(key), value))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert!(bytes.starts_with(br"{\rtf1\ansi\ansicpg1252\ltrsect\pgndec\sectd"));
        assert!(String::from_utf8_lossy(&bytes).contains(r"{\fs20 \row }"));
        check(&open_bytes(bytes).unwrap(), path, key, value);
    }
}

#[test]
fn grouped_overrides_cannot_masquerade_as_section_noops() {
    for (controls, key, value) in [
        (r"{\linebetcol}", "columns.separator", "false"),
        (r"{\b\linebetcol}", "columns.separator", "false"),
        (r"\ltrsect{\rtlsect}", "direction", "ltr"),
        (r"\pgndec{\pgnucrm}", "pageNumFmt", "decimal"),
        (r"\pgnrestart\pgnstarts7{\pgnstarts10}", "pageStart", "7"),
        (r"\linebetcol{\sectd}", "columns.separator", "true"),
    ] {
        let input = format!(r"{{\rtf1\ansi\sectd\cols2{controls}\pard X\par}}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let err = file
            .set(SECTION, Props::new().with(Key::wire(key), value))
            .unwrap_err();
        assert_eq!(
            err.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{controls}"
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn row_controls_must_belong_to_one_flat_prefix() {
    for (prefix, tail, key, value) in [
        ("", r"\trhdr", "header", "false"),
        ("", r"\trkeep", "cantSplit", "false"),
        (r"\trrh500", r"\trrh400", "height", "25pt"),
        (r"\trhdr", r"{\trhdr}", "header", "true"),
        (r"\trkeep{\trkeep0}", "", "cantSplit", "false"),
        (r"\trrh500{\trrh400}", "", "height", "25pt"),
        (r"{\trhdr}", "", "header", "true"),
        ("", r"\trhdr", "header", "true"),
    ] {
        let input =
            format!(r"{{\rtf1\ansi\trowd{prefix}\cellx1500{tail}\pard\intbl Row\cell\row}}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let err = file
            .set(ROW, Props::new().with(Key::wire(key), value))
            .unwrap_err();
        assert_eq!(
            err.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{prefix} {tail}"
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn following_physical_section_must_not_inherit_edited_values() {
    for following in [
        r"\pard B",
        r"\cols3\pard B",
        r"\pard B\sect\sectd\pard C",
        r"{\*\vendor\sectd}\pard B",
        r"\uc1\u945\sectd\pard B",
    ] {
        let input = format!(r"{{\rtf1\ansi\sectd\cols2\pard A\sect{following}\pard X\par}}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for &(path, key, value) in EDITS.iter().filter(|(path, _, _)| *path == SECTION) {
            let err = file
                .set(path, Props::new().with(Key::wire(key), value))
                .unwrap_err();
            assert_eq!(
                err.code(),
                litchi_ops::Code::UnsupportedCapability,
                "{following} {key}"
            );
        }
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
    let input = "{\\rtf1\\ansi\\sectd\\cols2\\pard A\\sect\r\n\\sectd\\cols2\\pard B\\par}";
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    let after = file
        .set(
            SECTION,
            Props::new().with(Key::wire("columns.separator"), true),
        )
        .unwrap();
    let reopened = open_bytes(after.to_bytes().unwrap()).unwrap();
    check(&reopened, SECTION, "columns.separator", "true");
    check(&reopened, "/section[2]", "columns.separator", "false");
}

#[test]
fn hyperlink_switch_order_cannot_redirect_an_unrelated_edit() {
    for instruction in [
        r#"HYPERLINK \\m "1,2" "https://example.net/test""#,
        r#"HYPERLINK "https://example.net/test" \\m "1,2""#,
        r#"HYPERLINK \\t "_blank" "https://example.net/test""#,
        r#"HYPERLINK \\n "https://example.net/test""#,
    ] {
        let input = source(1252, "").replace(r#"HYPERLINK "old""#, instruction);
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for &(path, key, value) in EDITS.iter().filter(|(path, _, _)| *path == LINK) {
            let err = file
                .set(path, Props::new().with(Key::wire(key), value))
                .unwrap_err();
            assert_eq!(
                err.code(),
                litchi_ops::Code::UnsupportedCapability,
                "{instruction} {key}"
            );
        }
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn editing_one_hyperlink_operand_leaves_empty_operands_and_spelling_intact() {
    let instruction = r#"{ HYPERLINK   "old" \\t ""  \\n   \\l "Here" \\o "" }"#;
    let input = source(1252, "").replace(r#"HYPERLINK "old""#, instruction);
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    for (key, value, from, to) in [
        ("url", "new", r#""old""#, r#""new""#),
        ("anchor", "There", r#""Here""#, r#""There""#),
        ("tgtFrame", "", r#"\\t """#, ""),
        ("tooltip", "", r#"\\o """#, ""),
        ("tooltip", "Tip", r#"\\o "" "#, r#" \\o "Tip""#),
    ] {
        let edited = file
            .set(LINK, Props::new().with(Key::wire(key), value))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(bytes, input.replacen(from, to, 1).into_bytes(), "{key}");
        let reopened = open_bytes(bytes).unwrap();
        for other in ["tgtFrame", "tooltip"] {
            if other != key {
                check(&reopened, LINK, other, "");
            }
        }
        if value.is_empty() {
            assert!(
                !reopened
                    .get(LINK)
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|prop| prop.key() == key)
            );
        } else {
            check(&reopened, LINK, key, value);
        }
    }
}

#[test]
fn editing_a_link_preserves_unicode_fallbacks_in_untouched_operands() {
    let input = source(1252, "")
        .replace(r"\ansi", r"\ansi\uc2")
        .replace(r#"HYPERLINK "old""#, r#"HYPERLINK "old" \\l "A\u945??""#);
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    let edited = file
        .set(LINK, Props::new().with(Key::wire("tooltip"), "café"))
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    assert_eq!(
        bytes,
        input
            .replace(r#"A\u945??""#, r#"A\u945??" \\o "caf\u233??""#)
            .as_bytes()
    );
    let reopened = open_bytes(bytes).unwrap();
    check(&reopened, LINK, "anchor", "Aα");
    check(&reopened, LINK, "tooltip", "café");
}

#[test]
fn uppercase_switches_are_ambiguous_for_every_operand_edit() {
    for switch in ["O", "T", "L", "N"] {
        let operand = if switch == "N" {
            ""
        } else {
            r#" "https://old.example/test""#
        };
        let instruction = format!(r#"HYPERLINK "https://old.example/test" \\{switch}{operand}"#);
        let input = source(1252, "").replace(r#"HYPERLINK "old""#, &instruction);
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for &(path, key, value) in EDITS.iter().filter(|(path, _, _)| *path == LINK) {
            let error = file
                .set(path, Props::new().with(Key::wire(key), value))
                .unwrap_err();
            assert_eq!(
                error.code(),
                litchi_ops::Code::UnsupportedCapability,
                "{switch} {key}"
            );
        }
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn screen_tips_must_be_last_in_quoted_and_unquoted_switch_orders() {
    for quote in ["", "\""] {
        let switches = [
            format!(r"\\l {quote}Mark{quote}"),
            format!(r"\\o {quote}Keep{quote}"),
            format!(r"\\t {quote}Frame{quote}"),
            r"\\n".to_owned(),
        ];
        let mut tried = 0;
        for a in &switches {
            for b in switches.iter().filter(|b| *b != a) {
                for c in switches.iter().filter(|c| *c != a && *c != b) {
                    let d = switches
                        .iter()
                        .find(|d| *d != a && *d != b && *d != c)
                        .unwrap();
                    let instruction =
                        format!("HYPERLINK {quote}https://old.example/test{quote} {a} {b} {c} {d}");
                    let input = source(1252, "").replace(r#"HYPERLINK "old""#, &instruction);
                    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
                    let result = file.set(LINK, Props::new().with(Key::wire("anchor"), "New"));
                    if d.starts_with(r"\\o") {
                        let after = open_bytes(result.unwrap().to_bytes().unwrap()).unwrap();
                        for (key, value) in [
                            ("anchor", "New"),
                            ("url", "https://old.example/test"),
                            ("tooltip", "Keep"),
                            ("tgtFrame", "Frame"),
                        ] {
                            check(&after, LINK, key, value);
                        }
                    } else {
                        assert_eq!(
                            result.unwrap_err().code(),
                            litchi_ops::Code::UnsupportedCapability,
                            "{instruction}"
                        );
                    }
                    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
                    tried += 1;
                }
            }
        }
        assert_eq!(tried, 24);
    }
}

#[test]
fn a_root_reset_after_grouped_breaks_or_an_independent_override_isolates_columns() {
    for (boundary, columns) in [
        (r"{\sect}\sectd", "1"),
        (r"{\i{\b\sect }}\sectd", "1"),
        (r"\sect{\*\vendor keep}\plain\sectd", "1"),
        (r"\sect\cols4", "4"),
        (r"\sect\pgwsxn12960\cols4", "4"),
    ] {
        let input = format!(r"{{\rtf1\ansi\sectd\cols2\pard A{boundary}\pard B\par}}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let edited = file
            .set(SECTION, Props::new().with(Key::wire("columns"), 3))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(
            bytes,
            input.replacen(r"\cols2", r"\cols3", 1).as_bytes(),
            "{boundary}"
        );
        let reopened = open_bytes(bytes).unwrap();
        check(&reopened, SECTION, "columns", "3");
        check(&reopened, "/section[2]", "columns", columns);
    }
}

#[test]
fn each_requested_section_property_needs_independent_following_controls() {
    let props = || {
        Props::new()
            .with(Key::wire("columns"), 3)
            .with(Key::wire("pageWidth"), "20.32cm")
    };
    for following in [
        r"\cols4",
        r"\pgwsxn12000",
        r"{\cols4}\pgwsxn12000",
        r"\cols4{\*\opaque\pgwsxn12000}",
        r"\pard B\sect\sectd",
    ] {
        let input = format!(r"{{\rtf1\ansi\sectd\cols2\pard A\sect{following}\pard B\par}}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let err = file.set(SECTION, props()).unwrap_err();
        assert_eq!(
            err.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{following}"
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
    let file =
        open_bytes(br"{\rtf1\ansi\sectd\cols2\pard A\sect\pgwsxn12240\cols4\pard B\par}".to_vec())
            .unwrap();
    let edited = file.set(SECTION, props()).unwrap();
    let reopened = open_bytes(edited.to_bytes().unwrap()).unwrap();
    check(&reopened, SECTION, "pageWidth", "20.32cm");
    check(&reopened, "/section[2]", "pageWidth", "21.59cm");
    check(&reopened, "/section[2]", "columns", "4");
}

#[test]
fn producer_section_edits_leave_the_following_layout_unchanged() {
    for (relative, expected) in [
        (
            "libreoffice-core/sw/qa/extras/ooxmlexport/data/tdf141173_missingFrames.rtf",
            "1",
        ),
        (
            "libreoffice-core/sw/qa/extras/rtfexport/data/fdo55504-1-min.rtf",
            "1",
        ),
        ("microsoft-office/word/word-tables-layout.rtf", "2"),
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(relative);
        let source = std::fs::read(path).unwrap();
        let file = open_bytes(source.clone()).unwrap();
        let edited = file
            .set(SECTION, Props::new().with(Key::wire("columns"), 3))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        let boundary = source.windows(6).position(|s| s == br"\sect ").unwrap();
        assert!(bytes.ends_with(&source[boundary..]), "{relative}");
        let reopened = open_bytes(bytes).unwrap();
        check(&reopened, SECTION, "columns", "3");
        check(&reopened, "/section[2]", "columns", expected);
        assert_eq!(file.text().unwrap(), reopened.text().unwrap());
    }
}

#[test]
fn a_unicode_tip_can_be_edited_again_and_cleared() {
    for skip in [0, 1, 2, 3] {
        let input = source(1252, "").replace(r"\ansi", &format!(r"\ansi\uc{skip}"));
        let mut file = open_bytes(input.into_bytes()).unwrap();
        for value in ["café", "🦊 à 東京", "new", "é", ""] {
            let edited = file
                .set(LINK, Props::new().with(Key::wire("tooltip"), value))
                .unwrap();
            file = open_bytes(edited.to_bytes().unwrap()).unwrap();
            check(&file, LINK, "url", "old");
            if value.is_empty() {
                assert!(
                    !file
                        .get(LINK)
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == "tooltip")
                );
            } else {
                check(&file, LINK, "tooltip", value);
            }
        }
    }
}

#[test]
fn target_changes_cannot_hide_a_retained_screen_tip() {
    let input = source(1252, "").replace(
        r#"HYPERLINK "old""#,
        r#"HYPERLINK "https://old.example/test" \\o "Keep""#,
    );
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    for key in ["anchor", "tgtFrame"] {
        let error = file
            .set(LINK, Props::new().with(Key::wire(key), "New"))
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    }
    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn field_result_breaks_block_only_the_affected_section() {
    for code in ["PAGE", "DATE", r#"HYPERLINK "https://example.org/""#] {
        for result in [
            r"Before\sect After",
            r"Before{\b\sect} After",
            r"{\field{\*\fldinst PAGE}{\fldrslt A\sect B}}",
        ] {
            for tail in [r"\pard Last\par", r"\sect\sectd\cols4\pard Last\par"] {
                let input = format!(
                    r"{{\rtf1\ansi\sectd\cols2\pard A{{\field{{\*\fldinst {code}}}{{\fldrslt {result}}}}}{tail}}}"
                );
                let file = open_bytes(input.as_bytes().to_vec()).unwrap();
                for (key, value) in [("columns.separator", "true"), ("columns", "3")] {
                    let err = file
                        .set(SECTION, Props::new().with(Key::wire(key), value))
                        .unwrap_err();
                    assert_eq!(err.code(), litchi_ops::Code::UnsupportedCapability);
                }
                if tail.starts_with(r"\sect") {
                    let edited = file
                        .set("/section[2]", Props::new().with(Key::wire("columns"), 5))
                        .unwrap();
                    assert_eq!(
                        edited.to_bytes().unwrap(),
                        input.replace(r"\cols4", r"\cols5").as_bytes()
                    );
                }
                assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
            }
        }
    }
}

#[test]
fn opaque_and_shape_story_breaks_do_not_split_the_body() {
    for story in [
        r"{\*\vendor{\field{\*\fldinst PAGE}{\fldrslt 2\sect 3}}}",
        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt X\sect Y}}}",
        r"{\field{\*\fldinst PAGE}{\fldrslt Label{\*\vendor\sect}}}",
    ] {
        let input = format!(r"{{\rtf1\ansi\sectd\cols2\pard A{story}Z\par}}");
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let after = file
            .set(SECTION, Props::new().with(Key::wire("columns"), 3))
            .unwrap();
        assert_eq!(
            after.to_bytes().unwrap(),
            input.replace(r"\cols2", r"\cols3").as_bytes()
        );
    }
}

#[test]
fn section_edits_preserve_defaults_before_the_effective_reset() {
    for prefix in ["", r"\sectd\cols4\pard A\sect"] {
        let path = if prefix.is_empty() {
            SECTION
        } else {
            "/section[2]"
        };
        for (before, after) in [
            (r"{\cols6}\sectd", r"{\cols6}\sectd\cols3"),
            (r"{\b\cols6}\sectd\cols2", r"{\b\cols6}\sectd\cols3"),
            (r"\cols6\sectd\cols2", r"\cols6\sectd\cols3"),
            (r"{\sectd}\sectd\cols2", r"{\sectd}\sectd\cols3"),
            (r"\sectd{\cols5}\cols2", r"\sectd{\cols5}\cols3"),
            (r"{\sectd\cols6}\cols4", r"{\sectd\cols6}\cols3"),
        ] {
            let rtf = |controls: &str| format!(r"{{\rtf1\ansi{prefix}{controls}\pard X\par}}");
            let file = open_bytes(rtf(before).into_bytes()).unwrap();
            let edited = file
                .set(path, Props::new().with(Key::wire("columns"), 3))
                .unwrap();
            let bytes = edited.to_bytes().unwrap();
            assert_eq!(bytes, rtf(after).as_bytes(), "{before}");
            check(&open_bytes(bytes).unwrap(), path, "columns", "3");
        }
    }
}

#[test]
fn unrelated_unicode_skip_counts_preserve_the_hyperlink_address() {
    for (spelling, decoded) in [
        (r"\uc0\u233 ", "é"),
        (r"\uc1\u233?", "é"),
        (r"\uc2\u233??", "é"),
        (r"\uc3\u233???", "é"),
        (r"\uc0\u233 \uc2\u945??", "éα"),
        (r"\uc2\u233??\uc0\u945 ", "éα"),
    ] {
        let link = format!(r#"HYPERLINK "https://old.example/path{spelling}" \\o "Old""#);
        let input = source(1252, "").replace(r#"HYPERLINK "old""#, &link);
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for value in ["New tip", "Café 🦊"] {
            let edited = file
                .set(LINK, Props::new().with(Key::wire("tooltip"), value))
                .unwrap();
            let bytes = edited.to_bytes().unwrap();
            if value.is_ascii() {
                assert_eq!(bytes, input.replace("\"Old\"", "\"New tip\"").as_bytes());
            }
            let reopened = open_bytes(bytes).unwrap();
            check(&reopened, LINK, "tooltip", value);
            check(
                &reopened,
                LINK,
                "url",
                &format!("https://old.example/path{decoded}"),
            );
        }
    }
}

#[test]
fn authored_tips_terminate_the_instruction_even_with_producer_padding() {
    for padding in [" ", "  ", "\r\n", "\t", " \r\n "] {
        for wrapped in [true, false] {
            for tip in ["", r#" \\o "Keep""#, r" \\o Keep"] {
                let contents = format!(r#"HYPERLINK   "https://old.example/path"{tip}{padding}"#);
                let link = if wrapped {
                    format!("{{{contents}}}")
                } else {
                    contents
                };
                let input = source(1252, "").replace(r#"HYPERLINK "old""#, &link);
                let file = open_bytes(input.as_bytes().to_vec()).unwrap();
                let result = file.set(LINK, Props::new().with(Key::wire("tooltip"), "New tip"));
                if tip.is_empty() && padding == "\t" {
                    assert_eq!(
                        result.unwrap_err().code(),
                        litchi_ops::Code::UnsupportedCapability
                    );
                    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
                    continue;
                }
                let bytes = result.unwrap().to_bytes().unwrap();
                let text = std::str::from_utf8(&bytes).unwrap();
                assert!(text.contains(r#"HYPERLINK   "https://old.example/path""#));
                assert!(text.contains(r#"\\o "New tip"}"#), "{link}");
                let reopened = open_bytes(bytes).unwrap();
                check(&reopened, LINK, "tooltip", "New tip");
                check(&reopened, LINK, "url", "https://old.example/path");
            }
        }
    }
}

#[test]
fn unicode_alternates_preserve_section_scope_and_guard_reader_specific_breaks() {
    for (alternate, blocked) in [
        (r"{\upr{A}{\*\ud B\sect C}}", true),
        (r"{\*\ud B\sect C}", true),
        (r"{\upr{A}{\*\ud B{\b\sect }C}}", true),
        (r"{\upr{A}{\*\ud {\upr{B}{\*\ud C\sect D}}}}", true),
        (r"{\upr{A\sect C}{\*\ud B}}", true),
        (r"{\upr{{\b X\sect Y}}{\*\ud B}}", true),
        (r"{\upr{A\sectd\cols4}{\*\ud B}}", false),
        (r"{\upr{A{\*\vendor\sect}}{\*\ud B}}", false),
        (r"{\*\vendor{\upr{A}{\*\ud B\sect C}}}", false),
    ] {
        for nested in [false, true] {
            let content = if nested {
                format!(r"{{\field{{\*\fldinst DATE}}{{\fldrslt {alternate}}}}}")
            } else {
                alternate.to_owned()
            };
            let input = format!(
                r"{{\rtf1\ansi\sectd\cols2\pard A{{\field{{\*\fldinst PAGE}}{{\fldrslt X{content}Y}}}}B\par}}"
            );
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            let change = file.set(
                SECTION,
                Props::new().with(Key::wire("columns.separator"), true),
            );
            if blocked {
                assert_eq!(
                    change.unwrap_err().code(),
                    litchi_ops::Code::UnsupportedCapability
                );
                assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
            } else {
                let bytes = change.unwrap().to_bytes().unwrap();
                assert!(std::str::from_utf8(&bytes).unwrap().contains(alternate));
                check(
                    &open_bytes(bytes).unwrap(),
                    SECTION,
                    "columns.separator",
                    "true",
                );
            }
        }
    }
}

#[test]
fn literal_tabs_between_link_operands_are_ambiguous_for_every_edit() {
    for parts in [
        ("HYPERLINK", r#""https://old.example/path" \\o "Old""#),
        (r#"HYPERLINK "https://old.example/path""#, r#"\\o "Old""#),
        (r#"HYPERLINK "https://old.example/path" \\o"#, r#""Old""#),
        (
            r#"HYPERLINK "https://old.example/path" \\n"#,
            r#"\\t "_blank""#,
        ),
    ] {
        for sep in ["\t", " \t", "\t ", " \t "] {
            let code = format!("{}{sep}{}", parts.0, parts.1);
            let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            for (key, value) in [
                ("url", "https://new.example"),
                ("tooltip", "New tip"),
                ("tooltip", ""),
                ("anchor", "X"),
                ("tgtFrame", "_self"),
            ] {
                let err = file
                    .set(LINK, Props::new().with(Key::wire(key), value))
                    .unwrap_err();
                assert_eq!(
                    err.code(),
                    litchi_ops::Code::UnsupportedCapability,
                    "{code}"
                );
            }
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        }
    }
}

#[test]
fn leading_unicode_skip_controls_do_not_need_separator_spaces() {
    for prefix in [r"\uc0\uc2 ", r"\uc2\uc1 ", r"\uc1 \uc2\uc3 ", r"\uc1\uc0 "] {
        for wrapped in [false, true] {
            let code = format!(r#"{prefix}HYPERLINK "https://old.example/path" \\o "Old""#);
            let code = if wrapped { format!("{{{code}}}") } else { code };
            let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            for tip in ["New tip", "Café"] {
                let edited = file
                    .set(LINK, Props::new().with(Key::wire("tooltip"), tip))
                    .unwrap();
                let bytes = edited.to_bytes().unwrap();
                if tip.is_ascii() {
                    assert_eq!(bytes, input.replace("\"Old\"", "\"New tip\"").as_bytes());
                }
                let reopened = open_bytes(bytes).unwrap();
                check(&reopened, LINK, "tooltip", tip);
                check(&reopened, LINK, "url", "https://old.example/path");
            }
        }
    }
}

#[test]
fn clearing_padded_screen_tips_does_not_move_a_tab_next_to_the_address() {
    for padding in ["\t", "\t ", " \t \r\n "] {
        let input = source(1252, "").replace(
            r#"HYPERLINK "old""#,
            &format!(r#"HYPERLINK "old" \\o "Old"{padding}"#),
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let edited = file
            .set(LINK, Props::new().with(Key::wire("tooltip"), ""))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(
            bytes,
            input
                .replace(&format!(r#"\\o "Old"{padding}"#), "")
                .as_bytes()
        );
        check(&open_bytes(bytes).unwrap(), LINK, "url", "old");
    }
}

#[test]
fn nested_unicode_breaks_in_fallbacks_cannot_leak_to_another_section() {
    for (fallback, blocked) in [
        (r"{\*\ud X\sect Y}", true),
        (r"X{\b{\*\ud Z{\i \sect }W}}Y", true),
        (r"{\*\ud X{\*\ud A\sect B}Y}", true),
        (r"{\*\vendor{\*\ud X\sect Y}}", false),
        (r"{\*\ud X{\*\vendor\sect}Y}", false),
        (r"{\*\ud X\cols8 Y}", false),
    ] {
        for field in [false, true] {
            let alternate = format!(r"{{\upr{{{fallback}}}{{\*\ud safe}}}}");
            let content = if field {
                format!(r"{{\field{{\*\fldinst PAGE}}{{\fldrslt {alternate}}}}}")
            } else {
                alternate
            };
            let input = format!(
                r"{{\rtf1\ansi\sectd\cols2\pard A{content}B\par\sect\sectd\cols4\pard C\par}}"
            );
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            let result = file.set(
                SECTION,
                Props::new().with(Key::wire("columns.separator"), true),
            );
            if blocked {
                assert_eq!(
                    result.unwrap_err().code(),
                    litchi_ops::Code::UnsupportedCapability
                );
                assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
            } else {
                let bytes = result.unwrap().to_bytes().unwrap();
                assert!(std::str::from_utf8(&bytes).unwrap().contains(fallback));
            }
            let independent = file
                .set("/section[2]", Props::new().with(Key::wire("columns"), 3))
                .unwrap();
            assert_eq!(
                independent.to_bytes().unwrap(),
                input.replace(r"\cols4", r"\cols3").as_bytes()
            );
        }
    }
}

#[test]
fn operand_boundary_skip_controls_survive_link_edits() {
    for prefix in [r"\uc2 ", r"\uc0 ", r"\uc1\uc2 ", r"\uc3\uc2 ", r"\uc0\uc1 "] {
        for pos in 0..3 {
            let mut parts = [
                r#""old""#.to_owned(),
                r"\\o".to_owned(),
                r#""Old""#.to_owned(),
            ];
            parts[pos].insert_str(0, prefix);
            let code = format!("HYPERLINK {}", parts.join(" "));
            let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            for (key, value) in [
                ("tooltip", "New tip"),
                ("tooltip", "Étoile"),
                ("url", "new"),
            ] {
                let edited = file
                    .set(LINK, Props::new().with(Key::wire(key), value))
                    .unwrap();
                let bytes = edited.to_bytes().unwrap();
                let output = std::str::from_utf8(&bytes).unwrap();
                assert!(output.contains(prefix));
                if value.is_ascii() {
                    let old_value = if key == "url" { "old" } else { "Old" };
                    assert_eq!(output, input.replace(old_value, value));
                }
                let reopened = open_bytes(bytes).unwrap();
                check(&reopened, LINK, key, value);
                if key == "url" {
                    check(&reopened, LINK, "tooltip", "Old");
                } else {
                    check(&reopened, LINK, "url", "old");
                }
            }
        }
    }
}

#[test]
fn removing_a_switch_keeps_the_next_operands_encoding() {
    let input = source(1252, "").replace(
        r#"HYPERLINK "old""#,
        r#"HYPERLINK "old" \\t \uc2 "_self" \\o "\u233??""#,
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    let edited = file.set(LINK, Props::new().with(Key::wire("tgtFrame"), ""));
    // Removing the frame can expose a tip that was previously hidden.
    assert_eq!(
        edited.unwrap_err().code(),
        litchi_ops::Code::UnsupportedCapability
    );
    let input = source(1252, "").replace(
        r#"HYPERLINK "old""#,
        r#"HYPERLINK "old" \\l \uc2 "Here" \\t "\u233??""#,
    );
    let edited = open_bytes(input.into_bytes())
        .unwrap()
        .set(LINK, Props::new().with(Key::wire("anchor"), ""))
        .unwrap();
    let bytes = edited.to_bytes().unwrap();
    assert!(std::str::from_utf8(&bytes).unwrap().contains(r"\uc2 "));
    check(&open_bytes(bytes).unwrap(), LINK, "tgtFrame", "é");
}

#[test]
fn controls_can_touch_the_word_before_an_operand_separator() {
    for code in [
        r#"HYPERLINK\uc2  "old" \\o "Old""#,
        r#"HYPERLINK "old"\uc2  \\o "Old""#,
        r#"HYPERLINK "old" \\o\uc1\uc2  "Old""#,
        r#"HYPERLINK old\uc0\uc2  \\o "Old""#,
    ] {
        let input = source(1252, "").replace(r#"HYPERLINK "old""#, code);
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let edited = file
            .set(LINK, Props::new().with(Key::wire("tooltip"), "Café"))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(bytes, input.replace("Old", r"Caf\u233??").as_bytes());
        let reopened = open_bytes(bytes).unwrap();
        check(&reopened, LINK, "url", "old");
        check(&reopened, LINK, "tooltip", "Café");
    }
}

#[test]
fn a_cleared_tip_can_be_set_again_after_retained_skip_controls() {
    for code in [
        r#"HYPERLINK "old" \\o \uc2 "Old""#,
        r#"HYPERLINK "old" \uc0\uc2 \\o "Old""#,
    ] {
        let input = source(1252, "").replace(r#"HYPERLINK "old""#, code);
        let file = open_bytes(input.into_bytes()).unwrap();
        let cleared = file
            .set(LINK, Props::new().with(Key::wire("tooltip"), ""))
            .unwrap();
        let reopened = open_bytes(cleared.to_bytes().unwrap()).unwrap();
        let updated = reopened
            .set(LINK, Props::new().with(Key::wire("tooltip"), "Été"))
            .unwrap();
        let bytes = updated.to_bytes().unwrap();
        let output = std::str::from_utf8(&bytes).unwrap();
        assert!(output.contains(r"\uc2 "));
        assert!(output.contains(r"\u201??t\u233??"));
        check(&open_bytes(bytes).unwrap(), LINK, "tooltip", "Été");
    }
}

#[test]
fn visible_unicode_in_a_fallback_propagates_through_fields_and_alternates() {
    for (inside, blocked) in [
        (r"{\field{\*\fldinst PAGE}{\fldrslt A\sect B}}", true),
        (r"{\upr{X}{\*\ud Y\sect Z}}", true),
        (
            r"{\*\ud A{\field{\*\fldinst DATE}{\fldrslt B{\b\sect }C}}}",
            true,
        ),
        (
            r"{\field{\*\fldinst PAGE}{\fldrslt {\upr{X}{\*\ud Y\sect Z}}}}",
            true,
        ),
        (
            r"{\*\vendor{\field{\*\fldinst PAGE}{\fldrslt A\sect B}}}",
            false,
        ),
        (
            r"{\field{\*\fldinst PAGE}{\fldrslt {\*\vendor{\*\ud A\sect B}}}}",
            false,
        ),
        (
            r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt A\sect B}}}",
            false,
        ),
    ] {
        for outer in [false, true] {
            let inner = format!(r"{{\upr{{{{\*\ud {{\i {inside}}}}}}}{{\*\ud Safe}}}}");
            let story = if outer {
                format!(r"{{\field{{\*\fldinst PAGE}}{{\fldrslt {inner}}}}}")
            } else {
                inner
            };
            let input = format!(
                r"{{\rtf1\ansi\sectd\cols2\pard A{story}B\par\sect\sectd\cols4\pard Tail\par}}"
            );
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            let result = file.set(
                SECTION,
                Props::new().with(Key::wire("columns.separator"), true),
            );
            if blocked {
                assert_eq!(
                    result.unwrap_err().code(),
                    litchi_ops::Code::UnsupportedCapability
                );
                assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
            } else {
                let bytes = result.unwrap().to_bytes().unwrap();
                assert!(std::str::from_utf8(&bytes).unwrap().contains(&story));
            }
            let independent = file
                .set("/section[2]", Props::new().with(Key::wire("columns"), 5))
                .unwrap();
            assert_eq!(
                independent.to_bytes().unwrap(),
                input.replace(r"\cols4", r"\cols5").as_bytes()
            );
        }
    }
}

#[test]
fn terminal_skip_controls_are_outside_quoted_and_unquoted_tips() {
    for tip in [r#""Old""#, "Old"] {
        for tail in [r"\uc2", r"\uc2 ", r"\uc0", r"\uc0\uc3", r"\uc2 \uc1"] {
            let code = format!(r#"HYPERLINK "old" \\o {tip}{tail}"#);
            let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            for (value, expected) in [("New tip", r#""New tip""#), ("Café", r#""Caf\u233?""#)] {
                let updated = file
                    .set(LINK, Props::new().with(Key::wire("tooltip"), value))
                    .unwrap();
                let bytes = updated.to_bytes().unwrap();
                assert_eq!(bytes, input.replace(tip, expected).as_bytes(), "{code}");
                let reopened = open_bytes(bytes).unwrap();
                check(&reopened, LINK, "tooltip", value);
                check(&reopened, LINK, "url", "old");
            }
            let cleared = file
                .set(LINK, Props::new().with(Key::wire("tooltip"), ""))
                .unwrap();
            assert_eq!(
                cleared.to_bytes().unwrap(),
                input.replace(&format!(r"\\o {tip}"), "").as_bytes()
            );
        }
    }
}

#[test]
fn tip_padding_moves_without_changing_the_effective_skip_count() {
    for padding in [" ", "   ", "\r\n ", " \t"] {
        let code = format!(r#"HYPERLINK "old" \\o \uc2 "Old" \uc3\uc0 {padding}"#);
        let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
        let file = open_bytes(input.into_bytes()).unwrap();
        let updated = file
            .set(LINK, Props::new().with(Key::wire("tooltip"), "Été"))
            .unwrap();
        let bytes = updated.to_bytes().unwrap();
        assert!(
            std::str::from_utf8(&bytes)
                .unwrap()
                .contains(r#"\\o \uc2 "\u201??t\u233??"\uc3\uc0 "#)
        );
        check(&open_bytes(bytes).unwrap(), LINK, "tooltip", "Été");
        let cleared = file
            .set(LINK, Props::new().with(Key::wire("tooltip"), ""))
            .unwrap();
        assert!(
            std::str::from_utf8(&cleared.to_bytes().unwrap())
                .unwrap()
                .contains(r"\uc3\uc0 ")
        );
    }
}

#[test]
fn appended_tip_has_a_visible_separator_after_a_terminal_skip_control() {
    for address in [r#""old""#, "old"] {
        for suffix in [r"\uc2", r"\uc0\uc2", r"\uc3 \uc2"] {
            let code = format!("HYPERLINK {address}{suffix}");
            let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            let updated = file
                .set(LINK, Props::new().with(Key::wire("tooltip"), "Café"))
                .unwrap();
            let bytes = updated.to_bytes().unwrap();
            assert_eq!(
                bytes,
                input
                    .replace(&code, &format!(r#"{code}  \\o "Caf\u233??""#))
                    .as_bytes()
            );
            let opened = open_bytes(bytes).unwrap();
            check(&opened, LINK, "url", "old");
            check(&opened, LINK, "tooltip", "Café");
        }
    }
}

#[test]
fn physical_line_breaks_do_not_separate_an_appended_tip_from_its_address() {
    for address in [r#""https://safe.example/x""#, "https://safe.example/x"] {
        for line in ["\r", "\n", "\r\n", "\r\n\r\n"] {
            for prefix in ["", "\\uc1\n"] {
                let code = format!("HYPERLINK {address}{line}{prefix}\\uc2");
                let input = source(1252, "").replace(r#"HYPERLINK "old""#, &code);
                let file = open_bytes(input.as_bytes().to_vec()).unwrap();
                let edited = file
                    .set(LINK, Props::new().with(Key::wire("tooltip"), "New"))
                    .unwrap();
                let bytes = edited.to_bytes().unwrap();
                assert_eq!(
                    bytes,
                    input
                        .replace(&code, &format!(r#"{code}  \\o "New""#))
                        .as_bytes()
                );
                let reopened = open_bytes(bytes).unwrap();
                check(&reopened, LINK, "url", "https://safe.example/x");
                check(&reopened, LINK, "tooltip", "New");
            }
        }
    }
}

#[test]
fn displayed_object_and_metadata_breaks_require_isolation() {
    let object = r"{\object\objemb{\*\objdata 00}{\result A\sect B}}";
    for (wrapper, blocked) in [
        ("@", true),
        (r"{\field{\*\fldinst DATE}{\fldrslt @}}", true),
        (r"{\upr{ANSI}{\*\ud @}}", true),
        (r"{\upr{A{\*\ud @}}{\*\ud B}}", true),
        (r"{\info{\*\company A\sect B}}", true),
        (r"{\info{\*\title A\sect B}}", true),
        (r"{\upr{@}{\*\ud safe}}", false),
        (r"{\*\vendor @}", false),
        (
            r"{\object\objemb{\*\objdata 00{\sect}}{\result Text}}",
            false,
        ),
        (
            r"{\object\objemb{\*\objdata \bin5 \sect}{\result Text}}",
            false,
        ),
        (
            r"{\object\objemb{\*\objdata 00}{\result A{\*\vendor\sect}B}}",
            false,
        ),
    ] {
        let story = wrapper.replace('@', object);
        let input = format!(
            r"{{\rtf1\ansi\sectd\cols2\pard A{story} Last\par\sect\sectd\cols4\pard Control\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let result = file.set(
            SECTION,
            Props::new().with(Key::wire("columns.separator"), true),
        );
        if blocked {
            assert_eq!(
                result.unwrap_err().code(),
                litchi_ops::Code::UnsupportedCapability,
                "{story}"
            );
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        } else {
            let after = result.unwrap();
            check(&after, SECTION, "columns.separator", "true");
            assert!(
                std::str::from_utf8(&after.to_bytes().unwrap())
                    .unwrap()
                    .contains(&story)
            );
        }
        let next = file
            .set("/section[2]", Props::new().with(Key::wire("columns"), 5))
            .unwrap();
        assert_eq!(
            next.to_bytes().unwrap(),
            input.replace(r"\cols4", r"\cols5").as_bytes()
        );
    }
}

#[test]
fn ambiguous_story_ownership_prevents_targeting_later_body_content() {
    for nested in [
        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt {\footnote A{\i\sect }B}}}}",
        r"{\*\objdata X\sect Y}",
        r"{\field{\*\fldinst DATE}{\fldrslt {\objdata X\sect Y}}}",
    ] {
        let input = format!(
            r"{{\rtf1\ansi\sectd\cols2\pard X{nested}Y\par\sect\sectd\cols4\pard Tail{{\*\bkmkstart One}}Text{{\*\bkmkend One}}\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for (path, key, value) in [
            ("/section[2]", "columns", "3"),
            ("/bookmark[1]", "name", "Next"),
        ] {
            assert_eq!(
                file.set(path, Props::new().with(Key::wire(key), value))
                    .unwrap_err()
                    .code(),
                litchi_ops::Code::UnsupportedCapability,
                "{path} {nested}"
            );
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        }
    }
}

#[test]
fn resource_and_property_groups_do_not_claim_body_names_or_breaks() {
    for word in [
        "manager",
        "category",
        "hlinkbase",
        "template",
        "themedata",
        "listtext",
        "hlfr",
        "buptim",
        "linkval",
        "filetbl",
        "objname",
        "objalias",
        "objtime",
        "xmlclose",
        "fldtype",
        "id",
    ] {
        for (path, key, value, nested) in [
            (
                "/bookmark[1]",
                "name",
                "Other",
                r"{\*\bkmkstart Other}Text{\*\bkmkend Other}",
            ),
            (SECTION, "columns", "3", r"A\sect B"),
        ] {
            let property = format!(r"{{\info{{\*\{word} {nested}}}}}");
            let input = format!(
                r"{{\rtf1\ansi\sectd\cols2 {property}\pard A{{\*\bkmkstart One}}Text{{\*\bkmkend One}}X\par\sect\sectd\cols4\pard Tail\par}}"
            );
            let file = open_bytes(input.as_bytes().to_vec()).unwrap();
            let after = file
                .set(path, Props::new().with(Key::wire(key), value))
                .unwrap_or_else(|e| panic!("{path} {word}: {e}"));
            let bytes = after.to_bytes().unwrap();
            let expected = if key == "name" {
                input.replace("One", value)
            } else {
                input.replace(r"\cols2", r"\cols3")
            };
            assert_eq!(bytes, expected.as_bytes(), "{path} {word}");
            check(&open_bytes(bytes).unwrap(), path, key, value);
        }
    }
}
