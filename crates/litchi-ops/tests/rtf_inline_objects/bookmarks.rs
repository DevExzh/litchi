//! Paired RTF bookmark edits and replay.
use super::*;
use litchi_ops::{batch, create};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn paired_markers_follow_the_parser_even_with_nested_duplicate_names() {
    let start = r"{\*\bkmkstart\bkmkpub T\u97?rget}";
    let end = r"{\*\bkmkend Target}";
    let input = format!(r"{{\rtf1\ansi\pard {start}L{start}M{end}R{end}\par}}");
    let file = open_bytes(input.as_bytes().to_vec()).unwrap();
    let path = "/bookmark[1]";
    let same = file.set(path, wire_props! {"name"=>"Target"}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), input.as_bytes());
    let edited = file.set(path, wire_props! {"name"=>"Outer"}).unwrap();
    let expected = format!(
        r"{{\rtf1\ansi\pard {{\*\bkmkstart\bkmkpub Outer}}L{start}M{end}R{{\*\bkmkend Outer}}\par}}"
    );
    assert_eq!(edited.to_bytes().unwrap(), expected.as_bytes());
    assert_eq!(text(&edited, "/bookmark[@name=Outer]"), "LMR");
    assert_eq!(text(&edited, "/bookmark[2]"), "M");
    assert_eq!(text(&file.remove(path).unwrap(), "/bookmark[1]"), "M");
}

#[test]
fn a_duplicate_does_not_restart_the_body_or_inline_batch() {
    let mut commands = vec![r#"{"command":"meta","dumpVersion":2}"#.to_owned()];
    for i in 1..=120 {
        commands.push(
            r#"{"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}}"#
                .to_owned(),
        );
        commands.push(format!(r#"{{"command":"add","parent":"/body/p[{i}]","type":"run","props":{{"text":"P{i}","bold":true}}}}"#));
        if i % 5 == 0 {
            commands.push(r#"{"command":"add","parent":"/body/p[1]","type":"bookmark","props":{"NaMe":"Same"}}"#.to_owned());
        }
    }
    let input = format!("[{}]", commands.join(","));
    let items = batch::from_bytes(input.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(
        result.diagnostics().commits() <= 2,
        "{} commits",
        result.diagnostics().commits()
    );
    assert_eq!(result.file().query("bookmark").unwrap().count(), 1);
    assert_eq!(text(result.file(), "/body/p[120]"), "P120");
    for (i, value) in result.value().iter().enumerate() {
        if i > 11 && i % 11 == 0 {
            let ItemResult::Failed(err) = value else {
                panic!("accepted duplicate at {i}")
            };
            assert_eq!(err.item(), Some(i));
            assert_eq!(err.code(), Code::DuplicateName);
            assert_eq!(err.property_wire(), Some("NaMe"));
        } else {
            assert!(matches!(value, ItemResult::Applied(_)), "{i}");
        }
    }
    assert_eq!(
        blank.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(22)
    );
}
