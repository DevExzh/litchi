#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, create, open_bytes, view::Mode};

fn row(text: &str) -> String {
    format!(r"\trowd\cellx2000\pard\intbl {text}\cell\row")
}

#[test]
fn interleaved_body_keeps_kind_relative_paths() {
    let input = format!(
        r"{{\rtf1\ansi {}\pard caf\'e9\par {}\pard Middle\par {}}}",
        row("First"),
        row("A,B"),
        row("Last")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    let expected = [
        "/body/tbl[1]",
        "/body/p[1]",
        "/body/tbl[2]",
        "/body/p[2]",
        "/body/tbl[3]",
    ];
    assert_eq!(
        file.get("/body")
            .unwrap()
            .children()
            .map(|child| child.unwrap().path().to_string())
            .collect::<Vec<_>>(),
        expected
    );
    assert_eq!(
        file.query("p,tbl")
            .unwrap()
            .map(|child| child.unwrap().path().to_string())
            .collect::<Vec<_>>(),
        expected
    );
    let text = "First\ncafé\nA,B\nMiddle\nLast\n";
    assert_eq!(file.view(Mode::Text).unwrap(), text);
    let json = serde_json::to_value(file.view_json(Mode::Text).unwrap()).unwrap();
    assert_eq!(json["totalElements"], expected.len());
    for (i, path) in expected.into_iter().enumerate() {
        assert_eq!(json["elements"][i]["path"], path);
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Rtf)
            .unwrap()
            .batch(file.dump().unwrap().into_items(), mode)
            .unwrap();
        assert_eq!(copy.file().view(Mode::Text).unwrap(), text);
    }
}

#[test]
fn table_does_not_consume_the_following_empty_paragraph() {
    let input = format!(
        r"{{\rtf1 {}\pard\par {}\pard\par End\par}}",
        row("First"),
        row("Next")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "First\n\nNext\n\nEnd\n");
    assert_eq!(file.query("p").unwrap().count(), 3);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Rtf)
            .unwrap()
            .batch(file.dump().unwrap().into_items(), mode)
            .unwrap();
        assert_eq!(
            copy.file().view(Mode::Text).unwrap(),
            file.view(Mode::Text).unwrap()
        );
    }
}

#[test]
fn line_before_a_row_stays_before_its_text() {
    let input = format!(
        r"{{\rtf1 {}\pard\line{}\pard End\par}}",
        row("First"),
        row("Next")
    );
    let file = open_bytes(input.into_bytes()).unwrap();
    assert_eq!(file.view(Mode::Text).unwrap(), "First\n\nNext\nEnd\n");
}
