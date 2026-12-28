//! RTF explicit breaks and paragraph pagination.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, batch, create, open_bytes};

const PLAIN: &[u8] = br"{\rtf1\ansi\pard One {\b two} three\par\pard Next\par}";

fn assert_breaks(file: &File) {
    for (i, expected) in ["page", "column", "textWrapping"].iter().enumerate() {
        let path = format!("/body/p[1]/break[{}]", i + 1);
        let node = file.get(&path).unwrap_or_else(|e| panic!("{path} {e}"));
        let prop = node
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "breakType")
            .unwrap();
        assert_eq!(
            prop.to_string(),
            *expected,
            "{}",
            String::from_utf8_lossy(&file.to_bytes().unwrap())
        );
    }
}

#[test]
fn page_column_and_line_round_trip() {
    let file = open_bytes(PLAIN.to_vec()).unwrap();
    let items = batch::from_bytes(
        br#"[
        {"command":"add","parent":"/body/p[1]","type":"pagebreak"},
        {"command":"add","parent":"/body/p[1]","type":"pagebreak","props":{"type":"column"}},
        {"command":"add","parent":"/body/p[1]","type":"break","props":{"breakType":"line"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let edited = file.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(edited.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        PLAIN
    );
    let file = open_bytes(edited.file().to_bytes().unwrap()).unwrap();
    assert_breaks(&file);
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_breaks(replay.file());
}

#[test]
fn conflicting_types_and_invalid_values_are_named() {
    let file = open_bytes(PLAIN.to_vec()).unwrap();
    for (props, code) in [
        (
            r#""type":"column","breakType":"line""#,
            Code::UnsupportedProperty,
        ),
        (
            r#""breakType":"page","type":"line""#,
            Code::UnsupportedProperty,
        ),
        (r#""breakType":"bad""#, Code::InvalidValue),
    ] {
        let json = format!(
            r#"[{{"command":"add","parent":"/body/p[1]","type":"pagebreak","props":{{{props}}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        assert_eq!(
            file.batch(&items, BatchMode::Atomic).unwrap_err().code(),
            code
        );
    }
}

#[test]
fn page_before_stays_on_one_paragraph() {
    let file = open_bytes(PLAIN.to_vec()).unwrap();
    let commands = batch::from_bytes(
        br#"[{"command":"set","path":"/body/p[1]","props":{"pageBreakBefore":true}}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    let edited = file.batch(&commands, BatchMode::Atomic).unwrap();
    let written = edited.file().to_bytes().unwrap();
    assert_eq!(
        edited
            .file()
            .batch(&commands, BatchMode::Atomic)
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        written
    );
    for (n, want) in [(1, "true"), (2, "false")] {
        let node = edited.file().get(&format!("/body/p[{n}]")).unwrap();
        assert_eq!(
            node.view()
                .format()
                .unwrap()
                .find(|p| p.key() == "pageBreakBefore")
                .unwrap()
                .to_string(),
            want
        );
    }
}

#[test]
fn earlier_breaks_do_not_change_the_next_paragraph_ordinal() {
    let file = open_bytes(br"{\rtf1\ansi\pard One\page next\par\pard Two\par}".to_vec()).unwrap();
    let items = batch::from_bytes(br#"[{"command":"add","parent":"/body/p[2]","type":"pagebreak","props":{"type":"column"}}]"#, &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    let node = result.file().get("/body/p[2]/break[1]").unwrap();
    assert_eq!(
        node.view().format().unwrap().next().unwrap().to_string(),
        "column"
    );
}

#[test]
fn replay_inserts_all_interior_breaks_in_one_pass() {
    let file =
        open_bytes(br"{\rtf1\ansi\pard One\line here\par\pard Two\line\line there\par}".to_vec())
            .unwrap();
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for path in ["/body/p[1]", "/body/p[2]"] {
        let before = file.get(path).unwrap();
        let after = replay.file().get(path).unwrap();
        assert_eq!(before.view().text().unwrap(), after.view().text().unwrap());
    }
}

#[test]
fn replay_preserves_break_order_at_a_note_and_comment() {
    for word in ["page", "column"] {
        let input = format!(
            r"{{\rtf1\ansi\pard A{{\{word}}}{{\super\chftn{{\footnote\pard\plain{{\super\chftn}}Next}}}}\chatn{{\*\annotation Hi}}\par}}"
        );
        let file = open_bytes(input.into_bytes()).unwrap();
        let dump = file.dump().unwrap();
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let bytes = replay.file().to_bytes().unwrap();
        let s = String::from_utf8_lossy(&bytes);
        assert!(
            s.find(&format!(r"{{\{word}}}")).unwrap() < s.find(r"\chftn").unwrap(),
            "{s}"
        );
    }
}

#[test]
fn replay_does_not_attach_a_cell_comment_to_following_text() {
    let input=br"{\rtf1\ansi\trowd\cellx2000\pard\intbl Cell{\*\atnid AA}{\*\atnauthor Ada}\chatn{\*\annotation Note}\cell\row\pard After\par}";
    let file = open_bytes(input.to_vec()).unwrap();
    let dump = file.dump().unwrap();
    assert!(
        !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("comment"))
    );
    assert!(!dump.warnings().is_empty());
    create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
}

#[test]
fn later_objects_keep_their_order_after_inserted_line_breaks() {
    let file = open_bytes(PLAIN.to_vec()).unwrap();
    for kind in ["footnote", "comment", "pagebreak"] {
        let props = if kind == "pagebreak" {
            r#""type":"page""#
        } else {
            r#""text":"New""#
        };
        let json = format!(
            r#"[
          {{"command":"add","parent":"/body/p[1]/r[1]","type":"linebreak"}},
          {{"command":"add","parent":"/body/p[1]/r[1]","type":"{kind}","props":{{{props}}}}}
        ]"#
        );
        let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let replay = |mode| {
            file.batch(&commands, mode)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap()
        };
        assert_eq!(replay(BatchMode::Atomic), replay(BatchMode::BestEffort));
    }
}
