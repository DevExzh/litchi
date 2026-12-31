//! Edits around fields whose results survive only in the revision history.
use super::{BatchItem, BatchMode, File, Key, item, open_bytes};
use litchi_ops::Props;

const DELETED: &str = r"{\field{\*\fldinst {\deleted PAGE}}{\fldrslt {\deleted 77}}}";
const LIVE: &str = r"{\field{\*\fldinst PAGE}{\fldrslt 8}}";

fn document(story: &str) -> File {
    let input = format!(
        r"{{\rtf1\ansi {story}\pard Aaa {{\b Bbb}} ccc\par\pard Left@Right\par\pard End{LIVE}\par}}",
    );
    let input = if story.is_empty() {
        input.replace('@', DELETED)
    } else {
        input.replace('@', "").replace('~', DELETED)
    };
    open_bytes(input.into_bytes()).unwrap()
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut edit = BatchItem::new("set");
    edit.path = Some(path.into());
    edit.props = Some(Props::new().with(Key::wire(key), value));
    edit
}

fn check(file: &File, edit: BatchItem<'static>, kept: &str) -> File {
    let before = file.to_bytes().unwrap();
    let single = file.apply(&edit).unwrap();
    let bytes = single.file().to_bytes().unwrap();
    assert_ne!(before, bytes);
    assert!(String::from_utf8_lossy(&bytes).contains(kept));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file.batch([edit.clone()], mode).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
        let undo = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), before);
    }
    open_bytes(bytes).unwrap()
}

#[test]
fn deleted_cache_is_outside_the_edited_run_and_paragraph() {
    for story in ["", r"{\footer\pard Left~Right\par}"] {
        let f = document(story);
        for edit in [
            set("/body/p[1]/r[2]", "text", "New"),
            set("/body/p[1]/r[2]", "bold", "false"),
            set("/body/p[2]", "text", "LongerThanLeft"),
            item("footnote", &[("text", "Note")]),
            item("comment", &[("text", "Comment")]),
            item("bookmark", &[("name", "Here")]),
        ] {
            let next = check(&f, edit, DELETED);
            assert!(!next.text().unwrap().contains("77"));
        }
    }
}

#[test]
fn a_genuine_body_change_still_protects_its_runs() {
    let input = format!(r"{{\rtf1\pard A{{\revised New}}{DELETED}B\par}}");
    let f = open_bytes(input.as_bytes()).unwrap();
    assert!(f.apply(set("/body/p[1]/r[1]", "text", "Edit")).is_err());
    assert_eq!(f.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn numbering_uses_live_fields_in_every_story() {
    for story in [
        "",
        r"{\footer\pard Left~Right\par}",
        r"{\header\pard Left~Right\par}",
        r"\pard A{\footnote N~Z}\par",
        r"\trowd\cellx1400\pard\intbl A~B\cell\row",
    ] {
        let file = document(story);
        for edit in [
            item(
                "hyperlink",
                &[("text", "Go"), ("url", "https://example.org/")],
            ),
            item("field", &[("instruction", "DATE")]),
        ] {
            let next = check(&file, edit, DELETED);
            assert_eq!(next.query("field").unwrap().count(), 2, "{story}");
        }
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/field[1]".into());
        let next = check(&file, remove, DELETED);
        assert_eq!(next.query("field").unwrap().count(), 0, "{story}");
        // Both instructions are PAGE. The live field is the only editable one.
        let next = check(&file, set("/field[1]", "instruction", "DATE"), DELETED);
        assert_eq!(super::property(&next, "/field[1]", "instruction"), "DATE");
    }
}

#[test]
fn a_nested_deleted_result_does_not_hide_its_live_neighbours() {
    let target = r"{\field{\*\fldinst DATE}{\fldrslt Today}}";
    let deleted =
        format!(r"{{\field{{\*\fldinst {{\deleted QUOTE text}}}}{{\fldrslt {DELETED}}}}}");
    let input = format!(r"{{\rtf1\pard A{LIVE}{deleted}{target}B\par}}");
    let f = open_bytes(input.as_bytes()).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/field[2]".into());
    let next = check(&f, remove, &deleted);
    assert_eq!(
        next.to_bytes().unwrap(),
        input.replace(target, "").as_bytes()
    );
}

#[test]
fn removing_a_paragraph_preserves_deleted_link_data() {
    let link = r#"{\field{\*\fldinst {\deleted HYPERLINK "http://example.org/old"}{\deleted{\*\datafield }}}{\fldrslt {\deleted Gone}}}"#;
    let input = format!(r"{{\rtf1\ansi\pard A{DELETED}\par B\par C{link}D\par}}");
    let f = open_bytes(input.as_bytes()).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[3]".into());
    let next = check(&f, remove, link);
    assert_eq!(next.query("field").unwrap().count(), 0);
    assert_eq!(next.query("p").unwrap().count(), 2);
    assert_eq!(next.text().unwrap(), "A\nB\n");
    assert!(String::from_utf8_lossy(&next.to_bytes().unwrap()).contains(DELETED));
}

#[test]
fn removing_a_note_parent_takes_only_its_own_field_payload() {
    let inner = r#"{\field{\*\fldinst {\deleted HYPERLINK "http://example.org/old"}{\deleted{\*\datafield }}}{\fldrslt {\deleted Gone}}}"#;
    let input = format!(
        r"{{\rtf1\ansi\pard First{DELETED}\par Second{{\footnote N{inner}Z}}\par Third\par}}"
    );
    let f = open_bytes(input.as_bytes()).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[2]".into());
    let next = check(&f, remove, DELETED);
    assert_eq!(next.query("footnote").unwrap().count(), 0);
    assert_eq!(next.text().unwrap(), "First\nThird\n");
}

#[test]
fn an_operand_of_a_deleted_field_is_not_the_live_instruction() {
    let erased = r"{\field{\*\fldinst {\deleted IF }{\field{\*\fldinst PAGE}{\fldrslt 1}} = 1 yes no}{\fldrslt Hidden}}";
    let input = format!(r"{{\rtf1\ansi\pard A{erased}B{LIVE}\par}}");
    let f = open_bytes(input.as_bytes()).unwrap();
    let next = check(&f, set("/field[1]", "instruction", "DATE"), erased);
    assert_eq!(super::property(&next, "/field[1]", "instruction"), "DATE");
}

#[test]
fn a_removed_paragraph_keeps_both_unknown_groups_and_deleted_fields() {
    let input = format!(r"{{\rtf1\ansi\pard A\par B{{\*\private untouched}}{DELETED}C\par D\par}}");
    let file = open_bytes(input.as_bytes()).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[2]".into());
    let next = check(&file, remove, DELETED);
    assert!(String::from_utf8_lossy(&next.to_bytes().unwrap()).contains(r"{\*\private untouched}"));
    assert_eq!(next.text().unwrap(), "A\nD\n");
}

#[test]
fn a_deleted_field_crosses_a_table_with_tracked_cells() {
    for cell in [
        r"a{\deleted old}b",
        r"a{\deleted\par}\pard\intbl b",
        r"a{\revised new}b",
    ] {
        let table = format!(r"\trowd\cellx3000\pard\intbl {cell}\cell\row");
        let input = format!(
            r"{{\rtf1\ansi\pard First{DELETED}\par{table}\pard Second{{\field{{\*\fldinst {{\deleted DATE}}}}{{\fldrslt {{\deleted 88}}}}}}\par\pard Last\par}}"
        );
        let f = open_bytes(input.into_bytes()).unwrap();
        for (path, before) in [
            ("/body/p[1]", "/body/p[3]"),
            ("/body/tbl[1]", "/body/p[1]"),
            ("/body/p[2]", "/body/p[1]"),
        ] {
            let mut edit = BatchItem::new("move");
            edit.path = Some(path.into());
            edit.before = Some(before.into());
            let next = check(&f, edit, DELETED);
            let bytes = next.to_bytes().unwrap();
            let source = String::from_utf8_lossy(&bytes);
            assert!(source.contains("88") && source.contains(cell), "{path}");
        }
    }
}

#[test]
fn a_deleted_paragraph_mark_leaves_with_its_row_or_table() {
    let row = |a: &str, b: &str| {
        format!(r"\trowd\cellx3000\pard\intbl {a}{{\deleted\par}}\pard\intbl {b}\cell\row")
    };
    let (first, second) = (row("one", "two"), row("three", "four"));
    let input = format!(r"{{\rtf1\ansi\pard First\par{first}{second}\pard Last\par}}");
    let f = open_bytes(input.into_bytes()).unwrap();
    for (path, kept) in [
        ("/body/tbl[1]/tr[1]", second.as_str()),
        ("/body/tbl[1]/tr[2]", first.as_str()),
        ("/body/tbl[1]", ""),
    ] {
        let mut edit = BatchItem::new("remove");
        edit.path = Some(path.into());
        let next = check(&f, edit, "Last");
        assert_eq!(
            String::from_utf8(next.to_bytes().unwrap()).unwrap(),
            format!(r"{{\rtf1\ansi\pard First\par{kept}\pard Last\par}}")
        );
    }
}

#[test]
fn a_deleted_mark_in_a_cell_is_outside_the_body_text() {
    let mark = r"{\deleted\par}";
    let input = format!(
        r"{{\rtf1\ansi\pard Aaa {{\b Bbb}} ccc\par\trowd\cellx3000\pard\intbl one{mark}\pard\intbl two\cell\row\pard Last\par}}"
    );
    let f = open_bytes(input.into_bytes()).unwrap();
    for edit in [
        set("/body/p[1]/r[2]", "text", "New"),
        set("/body/p[1]/r[2]", "bold", "false"),
        set("/body/p[1]", "text", "LongerThanBefore"),
        item("footnote", &[("text", "Note")]),
        item("comment", &[("text", "Comment")]),
        item("bookmark", &[("name", "Here")]),
        item("field", &[("instruction", "PAGE")]),
        item("hyperlink", &[("text", "x"), ("url", "https://e.org/")]),
    ] {
        check(&f, edit, mark);
    }
}

#[test]
fn a_link_with_a_deleted_picture_leaves_with_its_paragraph() {
    let f = open_bytes(
        br#"{\rtf1\ansi\pard First\par\pard {\field{\*\fldinst HYPERLINK "https://e.org/"}{\fldrslt {ab {\deleted {\pict\pngblip 89504e470d0a1a0a}} cd}}}\par\pard Last\par}"#,
    )
    .unwrap();
    let mut edit = BatchItem::new("remove");
    edit.path = Some("/body/p[2]".into());
    let next = check(&f, edit, "Last");
    assert_eq!(next.text().unwrap(), "First\nLast\n");
}

#[test]
fn a_table_after_a_deleted_paragraph_mark_can_be_removed() {
    let table = r"\trowd\cellx3000\pard\intbl cell\cell\row";
    for mark in [
        r"{\deleted\par}",
        r"{\deleted\par \ltrrow}",
        r"{\revised\deleted\par}",
    ] {
        for (tail, joined) in [
            (r"\pard Last\par", "Second Last"),
            (r"\pard{\deleted gone}{\par}", "Second "),
        ] {
            let start = format!(r"{{\rtf1\ansi\pard First\par\pard Second {mark}");
            let f = open_bytes(format!("{start}{table}{tail}}}").into_bytes()).unwrap();
            for path in ["/body/tbl[1]", "/body/tbl[1]/tr[1]"] {
                let mut edit = BatchItem::new("remove");
                edit.path = Some(path.into());
                let next = check(&f, edit, "Second ");
                assert_eq!(
                    String::from_utf8(next.to_bytes().unwrap()).unwrap(),
                    format!("{start}{tail}}}")
                );
                assert_eq!(next.text().unwrap(), format!("First\n{joined}\n"));
            }
        }
    }
}
