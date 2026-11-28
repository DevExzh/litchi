//! The typed vocabulary end to end: typed kinds and keys write a document
//! and typed getters read it back.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::path::PathBuilder;
use litchi_ops::query::Selector;
use litchi_ops::value::Length;
use litchi_ops::vocab::tokens::{Align, Underline};
use litchi_ops::{Code, ElementKind, NewNode, Props, keys, props};

#[test]
fn typed_kinds_and_keys_round_trip_through_a_docx() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    let added = file
        .add(
            "/body",
            NewNode::new(ElementKind::Paragraph)
                .prop(keys::TEXT, "Summary")
                .prop(keys::paragraph::ALIGN, Align::Center),
        )
        .unwrap();
    let paragraph = added.file.get(&added.path).unwrap();
    assert_eq!(paragraph.kind(), ElementKind::Paragraph);
    assert_eq!(
        paragraph.get(keys::paragraph::ALIGN).unwrap(),
        Some(Align::Center)
    );

    let file = added
        .file
        .set(
            &added.path,
            Props::new().with(keys::paragraph::ALIGN, Align::Right),
        )
        .unwrap();
    let paragraph = file.get(&added.path).unwrap();
    assert_eq!(
        paragraph.get(keys::paragraph::ALIGN).unwrap(),
        Some(Align::Right)
    );
    let run_path = format!("{}/r[1]", added.path);
    let run = file.get(run_path.as_str()).unwrap();
    assert_eq!(run.kind(), ElementKind::Run);
    let file = file
        .set(
            run_path.as_str(),
            props! {
                keys::BOLD => true,
                keys::run::UNDERLINE => Underline::Single,
            },
        )
        .unwrap();
    let run = file.get(run_path.as_str()).unwrap();
    assert_eq!(run.get(keys::BOLD).unwrap(), Some(true));
    assert_eq!(
        run.get(keys::run::UNDERLINE).unwrap(),
        Some(Underline::Single)
    );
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
        .set(
            &added.path,
            props! { keys::paragraph::ALIGN => Align::JustLow },
        )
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

#[test]
fn typed_paths_and_selectors_resolve() {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    let file = file
        .add(
            PathBuilder::root().child(ElementKind::Body),
            NewNode::new(ElementKind::Paragraph).prop(keys::TEXT, "First"),
        )
        .unwrap()
        .into_file();
    let first = PathBuilder::root()
        .child(ElementKind::Body)
        .nth(ElementKind::Paragraph, 1);
    let paragraph = file.get(&first).unwrap();
    assert_eq!(paragraph.kind(), ElementKind::Paragraph);
    let run = file.get(first.clone().nth(ElementKind::Run, 1)).unwrap();
    assert_eq!(run.kind(), ElementKind::Run);
    let file = file
        .set(&first, props! { keys::paragraph::ALIGN => Align::Center })
        .unwrap();

    let matches: Vec<_> = file
        .query(Selector::of(ElementKind::Paragraph).eq(keys::paragraph::ALIGN, Align::Center))
        .unwrap()
        .collect::<litchi_ops::Result<_>>()
        .unwrap();
    assert_eq!(matches.len(), 1);
    assert_eq!(
        PathBuilder::root()
            .child(ElementKind::Body)
            .nth(ElementKind::Paragraph, 0)
            .build()
            .unwrap_err()
            .code(),
        Code::InvalidPath
    );
}

#[test]
fn element_scoped_keys_keep_geometry_and_tokens_typed() {
    let _: litchi_ops::vocab::PropKey<Length> = keys::shape::WIDTH;
    let _: litchi_ops::vocab::PropKey<Underline> = keys::run::UNDERLINE;
    let props = Props::new()
        .with(keys::shape::WIDTH, Length::from_points(12))
        .with(keys::run::UNDERLINE, Underline::Single);
    assert_eq!(
        props.get(keys::shape::WIDTH).map(ToString::to_string),
        Some("12pt".to_owned())
    );
    assert_eq!(
        props.get(keys::run::UNDERLINE).map(ToString::to_string),
        Some("single".to_owned())
    );
}

#[cfg(all(feature = "xlsx", feature = "pptx"))]
#[test]
fn typed_paths_resolve_in_workbooks_and_presentations() {
    use litchi_ops::path::CellRef;

    let book = litchi_ops::create(FileFormat::Xlsx).unwrap();
    let sheet = book.root().unwrap().children().next().unwrap().unwrap();
    assert_eq!(sheet.kind(), ElementKind::Sheet);
    let name = sheet.get(keys::NAME).unwrap().expect("sheet name");
    let b2 = PathBuilder::root()
        .sheet(name)
        .cell(CellRef::parse("B2").unwrap());
    let book = book.set(&b2, props! { keys::cell::VALUE => 42 }).unwrap();
    let cell = book.get(&b2).unwrap();
    assert_eq!(cell.kind(), ElementKind::Cell);

    let deck = litchi_ops::create(FileFormat::Pptx).unwrap();
    let slides = deck
        .query(Selector::of(ElementKind::Slide))
        .unwrap()
        .count();
    if slides > 0 {
        let slide = deck
            .get(PathBuilder::root().nth(ElementKind::Slide, 1))
            .unwrap();
        assert_eq!(slide.kind(), ElementKind::Slide);
    }
}
