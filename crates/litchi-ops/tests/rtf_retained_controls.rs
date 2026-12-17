#![cfg(feature = "rtf")]
//! Replaying edits to retained RTF controls through the unified surface.

use litchi_ops::{BatchItem, BatchMode, File, Key, Props, open_bytes};

const ROW: &str = "/body/tbl[1]/tr[1]";
const CELL: &str = "/body/tbl[1]/tr[1]/tc[2]";
const PICTURE: &str = "/body/p[1]/picture[1]";
const FIELD: &str = "/field[2]";
const LINK: &str = "/body/p[1]/hyperlink[1]";

const EDITS: &[(&str, &str, &str)] = &[
    (ROW, "cantSplit", "true"),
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
        r#"{{\rtf1\ansi\ansicpg{codepage}\sectd\cols2\pard Start{extra}{{\field{{\*\fldinst HYPERLINK "https://old.example/x"}}{{\fldrslt{{\b label}}}}}}{{\field{{\*\fldinst DATE}}{{\fldrslt 7/7/07}}}}{{\pict\pngblip\picw20\pich10\picwgoal1440\pichgoal720 89504e470d0a1a0a0000000d49484452}}end\par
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
        .filter(|(_, key, _)| *key != "tooltip")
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
    for &(path, key, value) in EDITS.iter().filter(|(_, key, _)| *key != "tooltip") {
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
    for &(path, key, value) in EDITS.iter().filter(|(_, key, _)| *key != "tooltip") {
        changed = changed
            .set(path, Props::new().with(Key::wire(key), value))
            .unwrap();
    }
    let dump = changed.dump().unwrap();
    for path in [FIELD, LINK, PICTURE, "/body/tbl[1]"] {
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
fn ambiguous_fields_and_layouts_are_refused() {
    let before = source(
        1252,
        r"{\*\future{\field{\*\fldinst PAGE}}{\pict\pngblip 00}{\trowd\cellx900}}",
    )
    .replace(r"\sectd", r"\sectd\sectd");
    let file = open_bytes(before.as_bytes().to_vec()).unwrap();
    for &(path, key, value) in EDITS {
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
        r#"HYPERLINK "https://old.example/x""#,
        r#"HYPERLINK "https://old.example/x"{\*\extra\bin3 {}x}"#,
    );
    let file = open_bytes(before.as_bytes().to_vec()).unwrap();
    let error = file
        .edit(|edit| {
            edit.set(ROW, Props::new().with(Key::wire("cantSplit"), true))?;
            edit.set(
                LINK,
                Props::new().with(Key::wire("url"), "https://new.example/x"),
            )
        })
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), before.as_bytes());
}

#[test]
fn producer_wrappers_and_document_defaults_stay_outside_the_splices() {
    let before = source(1252, "")
        .replace(r"\sectd", r"\ltrsect\pgndec\sectd\ltrsect\pgndec")
        .replacen(r"{\field", r"{{\field", 1)
        .replace(r"{\field{\*\fldinst DATE", r"}{\field{\*\fldinst DATE")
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
fn hyperlink_switch_order_cannot_redirect_an_unrelated_edit() {
    for instruction in [
        r#"HYPERLINK \\m "1,2" "https://example.net/test""#,
        r#"HYPERLINK "https://example.net/test" \\m "1,2""#,
        r#"HYPERLINK \\t "_blank" "https://example.net/test""#,
        r#"HYPERLINK \\n "https://example.net/test""#,
    ] {
        let input = source(1252, "").replace(r#"HYPERLINK "https://old.example/x""#, instruction);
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
fn row_header_and_height_are_read_only_across_layout_boundaries() {
    for input in [
        r"{\rtf1\ansi\trowd\trhdr\cellx2400\pard\intbl A\cell\row \pard\line \trowd\trhdr\cellx2400\pard\intbl B\cell\row \pard End\par}",
        r"{\rtf1\ansi\trowd\trhdr\trrh-400\cellx2400\pard\intbl A\cell\row \trowd\cellx2400\pard\intbl B\cell\row \pard End\par}",
    ] {
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for (key, value) in [("header", "false"), ("height", "650pt")] {
            let error = file
                .set(ROW, Props::new().with(Key::wire(key), value))
                .unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        }
        let changed = file
            .set(ROW, Props::new().with(Key::wire("cantSplit"), true))
            .unwrap();
        assert_eq!(
            changed.to_bytes().unwrap(),
            input.replacen(r"\trowd", r"\trowd\trkeep", 1).as_bytes()
        );
        let restored = changed
            .set(ROW, Props::new().with(Key::wire("cantSplit"), false))
            .unwrap();
        assert_eq!(restored.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn both_axes_refuse_competing_picture_geometry() {
    for extra in [
        r"{\picwgoal1300}",
        r"{\pichgoal500}",
        r"{\b{\picscalex50}}",
        r"{\picscaley50}",
        r"{\piccropt0}",
        r"{\*\vendor\picwgoal1440}",
        r"{\picw21}",
        r"{\pich19}",
        r"\picwgoal1440",
        r"\pichgoal720",
        r"\picscalex80",
        r"\picscaley200",
        r"\picscalex80\piccropl120",
        r"\piccropr120",
        r"\piccropb120",
        r"\piccropt-120",
        r"\piccropl-120",
    ] {
        let input = source(1252, "").replace(r"\pichgoal720 ", &format!(r"\pichgoal720{extra} "));
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for key in ["width", "height"] {
            let result = file.set(PICTURE, Props::new().with(Key::wire(key), "2in"));
            assert_eq!(
                result.unwrap_err().code(),
                litchi_ops::Code::UnsupportedCapability,
                "{key} {extra}"
            );
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        }
    }
}

fn assert_link_refused(instruction: &str, key: &'static str, value: &str) {
    let input = source(1252, "").replace(r#"HYPERLINK "https://old.example/x""#, instruction);
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    let error = file
        .set(LINK, Props::new().with(Key::wire(key), value))
        .unwrap_err();
    assert_eq!(
        error.code(),
        litchi_ops::Code::UnsupportedCapability,
        "{instruction:?} {key} {value:?}"
    );
    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn hyperlink_delimiters_must_be_literal_single_spaces() {
    for gap in [
        r"\uc2 ",
        r" \uc1 ",
        r"\uc0\uc2  ",
        "\r\n",
        " \n ",
        "\t",
        "  ",
    ] {
        let code = format!(r#"HYPERLINK "https://safe.example/x"{gap}\\o "Old""#);
        assert_link_refused(&code, "tooltip", "New");
    }
    for code in [
        r#"\uc1 HYPERLINK "https://old.example/x""#,
        r#"HYPERLINK "https://old.example/x" \\o "Old"\uc2"#,
        r#"HYPERLINK "https://old.example/x" \\o \uc0 "Old""#,
        r#"HYPERLINK "https://old.example/x" \\O "Old""#,
        r#"HYPERLINK "https://old.example/x" \\o "Old" \\l "Here""#,
        r#"HYPERLINK "https://old.example/x" \\l "A\u945?""#,
        r#"HYPERLINK old"#,
        "HYPERLINK \"old\"\r\n",
    ] {
        assert_link_refused(code, "url", "https://new.example/x");
    }
}

#[test]
fn unsafe_operand_values_and_embedded_fragments_are_refused() {
    for key in ["url", "anchor", "tooltip", "tgtFrame"] {
        for value in [
            " one",
            "one ",
            "one  two",
            "one\ttwo",
            "one\ntwo",
            "one\u{a0}two",
            r#"one"two"#,
            r"one\two",
        ] {
            assert_link_refused(r#"HYPERLINK "https://old.example/x""#, key, value);
        }
    }
    for suffix in ["", r#" \\l "Mark""#, r#" \\o "Keep""#] {
        let code = format!(r#"HYPERLINK "https://safe.example/x"{suffix}"#);
        assert_link_refused(&code, "url", "https://new.example/y#Part");
        assert_link_refused(&code, "url", "https://new.example/a ");
    }
    assert_link_refused(r#"HYPERLINK "https://old.example/#Part""#, "tooltip", "New");
    for (key, value) in [("anchor", "mark"), ("tgtFrame", "side")] {
        assert_link_refused(
            r#"HYPERLINK "https://old.example/x" \\o "Keep""#,
            key,
            value,
        );
    }
    for suffix in [r#" \\l "Mark""#, r#" \\t "Side""#] {
        assert_link_refused(
            &format!(r#"HYPERLINK "https://old.example/x"{suffix}"#),
            "tooltip",
            "New",
        );
    }
}

#[test]
fn changing_a_single_operand_preserves_the_other_quoted_operands() {
    for (suffix, key, old, new) in [
        (r#" \\l "Anchor" \\t "Frame""#, "anchor", "Anchor", "Next"),
        (
            r#" \\l "Anchor" \\t "Frame""#,
            "tgtFrame",
            "Frame",
            "_blank",
        ),
        (
            r#" \\o "Keep""#,
            "url",
            "https://old.example/x",
            "https://new.example/x",
        ),
        (r#" \\o "Keep""#, "tooltip", "Keep", "First page"),
    ] {
        let code = format!(r#"HYPERLINK "https://old.example/x"{suffix}"#);
        let input = source(1252, "").replace(r#"HYPERLINK "https://old.example/x""#, &code);
        let edited = open_bytes(input.as_bytes().to_vec())
            .unwrap()
            .set(LINK, Props::new().with(Key::wire(key), new))
            .unwrap();
        let bytes = edited.to_bytes().unwrap();
        assert_eq!(bytes, input.replace(old, new).as_bytes());
        check(&open_bytes(bytes).unwrap(), LINK, key, new);
    }
}

#[test]
fn duplicate_anchor_switches_have_no_projected_hyperlink() {
    let input = source(1252, "").replace(
        r#"HYPERLINK "https://old.example/x""#,
        r#"HYPERLINK "https://old.example/x" \\l "A" \\l "B""#,
    );
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    assert!(file.get(LINK).is_err());
    let error = file
        .set(
            LINK,
            Props::new().with(Key::wire("url"), "https://new.example/x"),
        )
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::PathNotFound);
    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn new_setters_do_not_cross_ambiguous_field_ordinals() {
    let template = r#"{\rtf1\ansi\pard A{\field{\*\fldinst @}{\fldrslt left}}B{\field{\*\fldinst HYPERLINK "right"}{\fldrslt right}}\par}"#;
    for (code, path, key, value) in [
        (
            r#"HYPERLINK "https://old.example/x" \\l "A" \\l "B""#,
            LINK,
            "tooltip",
            "new",
        ),
        (
            r"FORMTEXT {\*\formfield{\fftype0{\*\ffname Other}}}",
            "/field[1]",
            "fldLock",
            "true",
        ),
    ] {
        let input = template.replace('@', code);
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let error = file
            .set(path, Props::new().with(Key::wire(key), value))
            .unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn picture_edits_refuse_clamped_sizes_and_tabs_in_hex_data() {
    let original = source(1252, "");
    for (input, width) in [
        (original.replace("89504e", "89\t504e"), "2in"),
        (original.clone(), "1pt"),
        (original.clone(), "1.1pt"),
    ] {
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let err = file
            .set(PICTURE, Props::new().with(Key::wire("width"), width))
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedCapability);
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
    let file = open_bytes(original.into_bytes()).unwrap();
    let edited = file
        .set(PICTURE, Props::new().with(Key::wire("width"), "1.15pt"))
        .unwrap();
    assert!(String::from_utf8_lossy(&edited.to_bytes().unwrap()).contains(r"\picwgoal23"));
}

#[test]
fn merged_and_nested_table_definitions_cannot_be_edited_as_flat_cells() {
    for controls in [r"\clmgf", r"\clvmgf", r"\itap2"] {
        let input = source(1252, "").replace(r"\trowd", &format!(r"\trowd{controls}"));
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for (path, key, value) in [(ROW, "cantSplit", "true"), (CELL, "valign", "bottom")] {
            let err = file
                .set(path, Props::new().with(Key::wire(key), value))
                .unwrap_err();
            assert_eq!(err.code(), litchi_ops::Code::UnsupportedCapability);
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        }
    }
}

#[test]
fn lock_and_unlock_only_plain_date_and_time_caches() {
    for (code, cache) in [
        ("DATE", "7/7/07"),
        ("DATE", "12/25/15"),
        ("DATE", "2/29/24"),
        ("TIME", "00:00:00"),
        ("TIME", "01:01:01"),
        ("TIME", "23:59:59"),
    ] {
        let input = format!(
            r"{{\rtf1\ansi\pard A{{\field{{\*\fldinst {code}}}{{\fldrslt {cache}}}}}B\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let set = |value| Props::new().with(Key::wire("fldLock"), value);
        let path = "/field[1]";
        let locked = file.set(path, set(true)).unwrap();
        assert_eq!(
            locked.to_bytes().unwrap(),
            input.replace(r"\field", r"\field\fldlock").as_bytes()
        );
        let reopened = open_bytes(locked.to_bytes().unwrap()).unwrap();
        check(&reopened, path, "fldLock", "true");
        assert_eq!(reopened.text().unwrap(), file.text().unwrap());
        assert_eq!(
            reopened.set(path, set(false)).unwrap().to_bytes().unwrap(),
            input.as_bytes()
        );
        let err = file
            .set(path, set(true).with(Key::wire("instruction"), "PAGE"))
            .unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedCapability);
    }
}

#[test]
fn lock_refuses_recalculated_fields_and_ambiguous_caches() {
    for (prefix, code, cache) in [
        ("", "PAGE", "7"),
        ("", "NUMPAGES", "7"),
        ("", "SECTIONPAGES", "7"),
        ("", "UNKNOWN", "7"),
        ("", "CREATEDATE", "7/7/07"),
        ("", "SAVEDATE", "7/7/07"),
        ("", "PRINTDATE", "7/7/07"),
        ("", "DATE", "7"),
        ("", "DATE", "2/29/23"),
        ("", "DATE", "7/7/2007"),
        ("", "DATE", "07/07/07"),
        ("", "DATE", r"{\b 7/7/07}"),
        ("", "TIME", "7:07:07"),
        ("", "TIME", "25:00:00"),
        ("", "TIME", "18:60:00"),
        (r"\lang1031", "DATE", "7/7/07"),
        (r"\deflang2057", "DATE", "1/2/07"),
    ] {
        let input = format!(
            r"{{\rtf1\ansi{prefix}\pard A{{\field{{\*\fldinst {code}}}{{\fldrslt {cache}}}}}B\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        for value in [true, false] {
            let err = file
                .set("/field[1]", Props::new().with(Key::wire("fldLock"), value))
                .unwrap_err();
            assert_eq!(
                err.code(),
                litchi_ops::Code::UnsupportedCapability,
                "{input}"
            );
            assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
        }
    }
}

#[test]
fn hyperlink_urls_are_absolute_web_or_mail_addresses() {
    for target in [
        "file:///docs/page.rtf?download=1",
        "file:///docs/page.rtf%3Fdownload=1",
        "file:///docs/page.rtf",
        "page.rtf?download=1",
        "page.rtf%3Fdownload=1",
        "//host.example/a",
        "../page",
        "ftp://example.org/file",
        "http:relative",
        "https:///no-host",
        "http://:88/x",
        "https://host.example:65536/a",
        "https://example.org/a/../b",
        "https://example.org/%0d",
        "https://example.org/%",
        "mailto:",
        "mailto:invalid",
    ] {
        assert_link_refused(r#"HYPERLINK "https://safe.example/x""#, "url", target);
        assert_link_refused(&format!(r#"HYPERLINK "{target}""#), "tooltip", "New");
    }
    for target in [
        "http://example.org/a",
        "https://safe.example/base/page.rtf?download=1",
        "https://safe.example/base/page.rtf%3Fdownload=1",
        "mailto:fred@example.org?subject=One%20Two",
    ] {
        let file = open_bytes(source(1252, "").into_bytes()).unwrap();
        let changed = file
            .set(LINK, Props::new().with(Key::wire("url"), target))
            .unwrap();
        check(
            &open_bytes(changed.to_bytes().unwrap()).unwrap(),
            LINK,
            "url",
            target,
        );
    }
    for value in ["tip\u{fffe}", "tip\u{ffff}"] {
        assert_link_refused(r#"HYPERLINK "https://safe.example/x""#, "tooltip", value);
    }
    assert_link_refused(
        r#"HYPERLINK "https://safe.example/x""#,
        "anchor",
        &"A".repeat(41),
    );
}
