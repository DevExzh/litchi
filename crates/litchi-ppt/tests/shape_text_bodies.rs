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

fn two_paragraph_deck() -> Vec<u8> {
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
    encode(writer)
}

/// `(start, length, bold)` of every run.
fn run_layout(body: &TextRuns) -> Vec<(usize, usize, bool)> {
    body.runs()
        .iter()
        .map(|run| {
            (
                run.start,
                run.length,
                run.format.font_style().is_some_and(|style| style.bold()),
            )
        })
        .collect()
}

#[test]
fn a_whole_replacement_takes_the_first_run_formatting() {
    let source = two_paragraph_deck();
    assert!(runs(&Package::from_bytes(&source).unwrap(), 0).runs().len() > 1);
    let published = replace(&source, 0, "LitchiMarker");
    let after = runs(&published, 0);
    // The replacement takes the bold first run; the paragraph mark keeps the
    // last run's formatting.
    let layout = run_layout(&after);
    assert_eq!(layout.first(), Some(&(0, "LitchiMarker".len(), true)));
    assert_eq!(
        layout.iter().map(|(_, length, _)| length).sum::<usize>(),
        "LitchiMarker".len() + 1
    );
}

#[test]
fn a_partial_replacement_keeps_every_run_beside_it() {
    let source = two_paragraph_deck();
    let before = run_layout(&runs(&Package::from_bytes(&source).unwrap(), 0));
    let published = replace(&source, 0, "Bold start and other words\rA second paragraph");
    let after = run_layout(&runs(&published, 0));
    // The bold run is unchanged and every later run moves by the length
    // difference.
    assert_eq!(after.len(), before.len());
    assert_eq!(after[0], before[0]);
    let delta = " and other words".len() - " and plain rest".len();
    for (after, before) in after.iter().zip(&before).skip(1) {
        assert_eq!(after.2, before.2);
    }
    assert_eq!(after[1].1, before[1].1 + delta);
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

fn govdocs_fixture(name: &str) -> Vec<u8> {
    let path = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/ppt")
        .join(name);
    std::fs::read(path).expect("GovDocs1 PPT fixture")
}

#[test]
fn records_after_the_end_document_atom_do_not_block_edits() {
    // The DocumentContainer ends with EndDocumentAtom followed by an
    // undocumented 64-byte record (type 0x041A).
    let source = govdocs_fixture("213579.ppt");
    let trailing = [0x00, 0x00, 0x1A, 0x04, 0x40, 0x00, 0x00, 0x00];
    assert!(source.windows(8).any(|window| window == trailing));
    let published = replace(&source, 0, "LitchiMarker");
    let bytes = published.to_bytes().unwrap();
    assert!(bytes.windows(8).any(|window| window == trailing));
}

#[test]
fn unreadable_reviewer_history_is_a_review_history_refusal() {
    // PowerPoint's Diff10 containers in this deck omit the typed flags that
    // MS-PPT 2.4.20 places after the Diff10Atom.
    let package = Package::from_bytes(&govdocs_fixture("123307.ppt")).unwrap();
    let mut edit = package.edit().unwrap();
    let error = edit.set_shape_text(target(0), "LitchiMarker").unwrap_err();
    let mut source: Option<&(dyn std::error::Error + 'static)> = Some(&error);
    let mut review_history = false;
    while let Some(current) = source {
        review_history |= matches!(
            current.downcast_ref::<slide_order::Error>(),
            Some(slide_order::Error::Refused(
                slide_order::Refusal::ReviewHistoryDependency
            ))
        );
        source = current.source();
    }
    assert!(review_history, "{error}");
}
