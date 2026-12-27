use super::{BatchMode, NS, blank, import, paragraph};
use litchi_ops::{BatchItem, Key, Props};
use serde_json::json;

#[test]
fn staged_content_cannot_be_displaced_by_an_import() {
    let mut header = BatchItem::new("add");
    header.parent = Some("/".into());
    header.kind = Some("header".into());
    header.props = Some(Props::new().with(Key::wire("text"), "Original"));
    let mut a = import(json!({"section":format!("<w:sectPr {NS}/>")}));
    a.insert(1, header);
    let blank = blank();
    let err = blank.batch(&a, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(2));
    let best = blank.batch(&a, BatchMode::BestEffort).unwrap();
    assert!(best.file().get("/header[1]").is_ok());
    assert!(
        String::from_utf8(
            super::parts(best.file(), "word/document.xml")
                .pop()
                .unwrap()
        )
        .unwrap()
        .contains("headerReference")
    );
}

#[test]
fn repeated_story_imports_are_not_a_merge() {
    let mut a = import(json!({"block/1":paragraph("First")}));
    a.push(a[1].clone());
    let error = blank().batch(a, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2));
}
