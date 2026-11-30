//! Whole-text replacement on the text bodies real presentations carry:
//! several formatting runs, empty bodies, shapes without a `ClientTextbox`
//! and replacements a `TextBytesAtom` cannot hold.

use litchi_ppt::Package;
use litchi_ppt::package::edit::{Error, Position, Target};
use litchi_ppt::slide_order;
use litchi_ppt::text_edit::{Refusal, TextRuns};
use litchi_ppt::writer::{Builder, Paragraph, TextRun};

fn encode(mut writer: Builder) -> Vec<u8> {
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

fn texts(package: &Package) -> Vec<String> {
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    slide
        .shapes()
        .unwrap()
        .iter()
        .map(|shape| shape.text().unwrap())
        .collect()
}

fn runs(package: &Package, shape: usize) -> TextRuns {
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let id = slide.shapes().unwrap()[shape].id();
    slide.shape_text_runs(id).unwrap().expect("text body")
}

fn target(shape: usize) -> Target {
    Target::new(Position::new(0), Position::new(shape))
}

fn refusal(error: &Error) -> Option<&Refusal> {
    let mut source: Option<&(dyn std::error::Error + 'static)> = Some(error);
    while let Some(current) = source {
        if let Some(slide_order::Error::Text(text)) = current.downcast_ref::<slide_order::Error>()
            && let litchi_ppt::text_edit::Error::Refused(refusal) = text.as_ref()
        {
            return Some(refusal);
        }
        source = current.source();
    }
    None
}

/// Replaces shape `shape` of slide 1, then checks the readback, every other
/// shape's text, a fresh reopen and the exact inverse.
fn replace(source_bytes: &[u8], shape: usize, text: &str) -> Package {
    let source = Package::from_bytes(source_bytes).unwrap();
    let mut expected = texts(&source);
    let mut edit = source.edit().unwrap();
    if let Err(error) = edit.set_shape_text(target(shape), text) {
        let mut chain = error.to_string();
        let mut source = std::error::Error::source(&error);
        while let Some(current) = source {
            chain.push_str(" <- ");
            chain.push_str(&current.to_string());
            source = current.source();
        }
        panic!("{chain}");
    }
    let commit = edit.commit().unwrap();
    expected[shape] = text.to_owned();
    let published = Package::from_bytes(&commit.package().to_bytes().unwrap()).unwrap();
    assert_eq!(texts(&published), expected);
    let restored = commit
        .package()
        .apply(&commit.patch().inverse())
        .unwrap()
        .into_package();
    assert_eq!(restored.to_bytes().unwrap(), source_bytes);
    published
}

#[test]
fn several_formatting_runs_collapse_to_the_first_ones() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_rich_textbox(
            slide,
            10,
            10,
            400,
            80,
            vec![
                Paragraph::with_runs(vec![
                    TextRun::new("Bold start").bold(),
                    TextRun::new(" and plain rest"),
                ]),
                Paragraph::new("A second paragraph"),
            ],
        )
        .unwrap();
    let source = encode(writer);
    let before = runs(&Package::from_bytes(&source).unwrap(), 0);
    assert!(before.runs().len() > 1);

    let published = replace(&source, 0, "LitchiMarker");
    let after = runs(&published, 0);
    // One run covers the new text and its paragraph mark, with the first
    // run's formatting.
    assert_eq!(after.runs().len(), 1);
    assert_eq!(after.runs()[0].length, "LitchiMarker".len() + 1);
    assert!(after.runs()[0].format.font_style().unwrap().bold());
}

#[test]
fn a_rectangle_without_a_text_body_gains_a_client_textbox() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_rectangle(slide, 10, 10, 200, 100).unwrap();
    writer
        .add_textbox(slide, 10, 200, 200, 40, "Untouched")
        .unwrap();
    let source = encode(writer);
    assert_eq!(texts(&Package::from_bytes(&source).unwrap())[0], "");

    let published = replace(&source, 0, "LitchiMarker");
    let after = runs(&published, 0);
    assert_eq!(after.text(), "LitchiMarker");
    assert_eq!(after.runs().len(), 1);
    // An empty replacement leaves a shape without text unchanged.
    let package = Package::from_bytes(&source).unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_shape_text(target(0), "").unwrap();
    assert!(!edit.commit().unwrap().diagnostics().changed());
}

#[test]
fn a_line_cannot_hold_text() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_line(slide, 10, 10, 200, 100).unwrap();
    let package = Package::from_bytes(&encode(writer)).unwrap();
    let mut edit = package.edit().unwrap();
    let error = edit.set_shape_text(target(0), "LitchiMarker").unwrap_err();
    assert_eq!(refusal(&error), Some(&Refusal::NoTextbox));
}

#[test]
fn an_empty_text_body_gains_a_text_atom() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 200, 40, "").unwrap();
    let source = encode(writer);
    assert_eq!(texts(&Package::from_bytes(&source).unwrap())[0], "");
    let published = replace(&source, 0, "LitchiMarker");
    assert_eq!(runs(&published, 0).text(), "LitchiMarker");
}

#[test]
fn a_bytes_atom_is_rewritten_as_chars_for_text_it_cannot_hold() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 200, 40, "Plain Latin text")
        .unwrap();
    let source = encode(writer);
    // Both a same-length and a longer replacement above U+00FF.
    replace(&source, 0, "中文");
    replace(&source, 0, "Ünïcode \u{2013} text with a longer length");
}
