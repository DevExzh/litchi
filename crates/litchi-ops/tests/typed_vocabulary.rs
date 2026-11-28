//! The typed vocabulary end to end: typed kinds and keys write a document
//! and typed getters read it back.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::vocab::{OrText, tokens::Align};
use litchi_ops::{Code, ElementKind, NewNode, Props, keys, props};

#[test]
fn typed_kinds_and_keys_round_trip_through_a_docx() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    let added = file
        .add(
            "/body",
            NewNode::new(ElementKind::Paragraph)
                .prop(keys::TEXT, "Summary")
                .prop(keys::ALIGN, Align::Center),
        )
        .unwrap();
    let paragraph = added.file.get(&added.path).unwrap();
    assert_eq!(paragraph.kind(), ElementKind::Paragraph);
    assert_eq!(
        paragraph.get(keys::ALIGN).unwrap(),
        Some(OrText::Value(Align::Center))
    );

    let file = added
        .file
        .set(&added.path, Props::new().with(keys::ALIGN, Align::Right))
        .unwrap();
    let paragraph = file.get(&added.path).unwrap();
    assert_eq!(
        paragraph.get(keys::ALIGN).unwrap(),
        Some(OrText::Value(Align::Right))
    );
    let run_path = format!("{}/r[1]", added.path);
    let run = file.get(run_path.as_str()).unwrap();
    assert_eq!(run.kind(), ElementKind::Run);
    let file = file
        .set(run_path.as_str(), props! { keys::BOLD => true })
        .unwrap();
    let run = file.get(run_path.as_str()).unwrap();
    assert_eq!(run.get(keys::BOLD).unwrap(), Some(true));
}

#[test]
fn a_token_a_format_lacks_is_refused_with_invalid_value() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    let added = file
        .add(
            "/body",
            NewNode::new(ElementKind::Paragraph).prop(keys::TEXT, "x"),
        )
        .unwrap();
    // `justLow` is a presentation alignment that WordprocessingML lacks.
    let error = added
        .file
        .set(&added.path, props! { keys::ALIGN => Align::JustLow })
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn a_kind_a_format_lacks_is_refused() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    let error = file
        .add("/body", NewNode::new(ElementKind::Slide))
        .unwrap_err();
    assert_ne!(error.code(), Code::InternalError);
}
