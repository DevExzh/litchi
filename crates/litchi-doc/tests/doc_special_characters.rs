//! Special characters store a placeholder text: the run's `fSpec` flag and
//! `sprmCSymbol` name what Word displays. The stored text stays as it is;
//! `Run::displayed_text` and `Document::body_paragraph_displayed_texts`
//! give the displayed text, and an edit never writes over a placeholder.

use std::path::Path;

use litchi_core::Position;
use litchi_doc::Package;
use litchi_doc::body_text::Refusal;
use litchi_doc::writer::{Builder, CharacterFormatting, ParagraphFormatting};

/// A one-paragraph document whose runs are `(text, symbol)`: a run with a
/// symbol is formatted as the Wingdings envelope special character.
fn symbol_document(runs: &[(&str, bool)]) -> Vec<u8> {
    let runs = runs
        .iter()
        .map(|&(text, symbol)| {
            let formatting = if symbol {
                CharacterFormatting {
                    special: Some(true),
                    symbol: Some(("Wingdings".to_string(), 0xF0E0)),
                    ..CharacterFormatting::default()
                }
            } else {
                CharacterFormatting::default()
            };
            (text.to_string(), formatting)
        })
        .collect();
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(runs, ParagraphFormatting::default())
        .unwrap();
    writer.build().unwrap().to_bytes().unwrap()
}

fn fixture(name: &str) -> Package {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name);
    Package::from_bytes(&std::fs::read(path).unwrap()).unwrap()
}

#[test]
fn stored_run_breaks_have_plain_text_separators_when_displayed() {
    let bytes = symbol_document(&[("A\x0bB\x0cC\x0eD", false)]);
    let package = Package::from_bytes(&bytes).unwrap();
    let paragraphs = package.document().paragraphs().unwrap();
    let runs = paragraphs[0].runs().unwrap();
    let run = &runs[0];
    assert_eq!(run.text().unwrap(), "A\x0bB\x0cC\x0eD");
    assert_eq!(run.displayed_text(), "A\nB\nC\nD");
}

#[test]
fn a_symbol_run_displays_its_symbol_character() {
    // Word 6.0: "Man Months = A*(KDSI)B*" then a Symbol capital pi (0xF050).
    let package = fixture("621978.doc");
    let document = package.document();
    let paragraph = document
        .paragraphs()
        .unwrap()
        .into_iter()
        .find(|paragraph| {
            paragraph
                .text()
                .unwrap()
                .starts_with("\tThe fundamental REVIC equation")
        })
        .unwrap();
    let symbol = paragraph
        .runs()
        .unwrap()
        .into_iter()
        .find(|run| run.properties().symbol.is_some())
        .unwrap();
    assert_eq!(symbol.text().unwrap(), "(");
    assert_eq!(symbol.displayed_text(), "\u{f050}");
    let displayed = document.body_paragraph_displayed_texts().unwrap();
    let stored: Vec<_> = document
        .body_paragraphs()
        .collect::<Result<_, _>>()
        .unwrap();
    assert_eq!(displayed.len(), stored.len());
    let index = stored
        .iter()
        .position(|text| text.starts_with("\tThe fundamental REVIC equation"))
        .unwrap();
    assert!(stored[index].contains("B*(Fi"));
    assert!(displayed[index].contains("B*\u{f050}Fi"));
}

#[test]
fn the_page_number_character_displays_nothing() {
    // Word 6.0: each footer holds the current page number special character.
    let package = fixture("483117.doc");
    let document = package.document();
    let footers = document.headers_footers().unwrap();
    assert!(!footers.is_empty());
    for footer in &footers {
        for paragraph in footer.paragraphs().into_iter().flatten() {
            for run in paragraph.runs().unwrap() {
                if run.text().unwrap() == "\0" {
                    assert!(run.properties().is_spec);
                    assert_eq!(run.displayed_text(), "");
                }
            }
        }
    }
    assert!(
        document
            .body_paragraph_displayed_texts()
            .unwrap()
            .iter()
            .all(|text| !text.contains('\0'))
    );
}

#[test]
fn an_edit_never_writes_text_over_a_symbol() {
    let bytes = symbol_document(&[("(", true)]);
    let package = Package::from_bytes(&bytes).unwrap();
    let mut edit = package.edit().unwrap();
    let error = edit
        .replace_paragraph(Position::new(0), "MARKER")
        .unwrap_err();
    assert!(
        matches!(
            error,
            litchi_doc::package::edit::Error::Body(litchi_doc::body_text::Error::Refused(
                Refusal::StructuralContent
            ))
        ),
        "{error:?}"
    );
}

#[test]
fn a_source_backed_edit_never_writes_text_over_a_symbol() {
    use litchi_doc::source_backed;

    for (runs, replacement) in [
        (
            &[("Note ", false), ("(", true), (" end", false)][..],
            "XXXX X XXX",
        ),
        (&[("(", true)][..], "X"),
    ] {
        let package = source_backed::Package::from_bytes(symbol_document(runs)).unwrap();
        let mut edit = package.edit_paragraph(Position::new(0)).unwrap();
        let error = edit.set_text(replacement).unwrap_err();
        assert!(
            matches!(
                error,
                source_backed::Error::Refused(source_backed::Refusal::StructuralContent)
            ),
            "{error:?}"
        );
        let error = edit.commit().unwrap_err();
        assert!(
            matches!(
                error,
                source_backed::Error::Refused(source_backed::Refusal::StructuralContent)
            ),
            "{error:?}"
        );
    }
    // The same paragraph without the symbol formatting stays editable.
    let package =
        source_backed::Package::from_bytes(symbol_document(&[("Note ( end", false)])).unwrap();
    let mut edit = package.edit_paragraph(Position::new(0)).unwrap();
    edit.set_text("XXXX X XXX").unwrap();
    let edited = edit.commit().unwrap().into_package();
    assert_eq!(
        edited.paragraph(Position::new(0)).unwrap().text(),
        "XXXX X XXX"
    );
}

/// A document whose one paragraph is empty, its mark formatted as the
/// Wingdings envelope special character.
fn empty_symbol_mark_document() -> Package {
    let mut writer = Builder::new();
    writer
        .add_paragraph_with_format(
            "",
            CharacterFormatting {
                special: Some(true),
                symbol: Some(("Wingdings".to_string(), 0xF0E0)),
                ..CharacterFormatting::default()
            },
            ParagraphFormatting::default(),
        )
        .unwrap();
    Package::from_bytes(&writer.build().unwrap().to_bytes().unwrap()).unwrap()
}

#[test]
fn text_is_never_inserted_with_a_symbol_mark_s_formatting() {
    let package = empty_symbol_mark_document();
    let mut edit = package.edit().unwrap();
    let error = edit
        .replace_paragraph(Position::new(0), "MARKER")
        .unwrap_err();
    assert!(
        matches!(
            error,
            litchi_doc::package::edit::Error::Body(litchi_doc::body_text::Error::Refused(
                Refusal::StructuralContent
            ))
        ),
        "{error:?}"
    );
}

#[test]
fn an_inserted_paragraph_does_not_copy_a_symbol_mark() {
    let package = empty_symbol_mark_document();
    let mut edit = package.edit().unwrap();
    edit.insert_paragraph(Position::new(0), "new").unwrap();
    let edited = edit.commit().unwrap().into_package();
    let reopened = Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
    let document = reopened.document();
    let paragraphs = document.paragraphs().unwrap();
    assert_eq!(paragraphs[0].text().unwrap(), "new");
    for run in paragraphs[0].runs().unwrap() {
        assert!(run.properties().symbol.is_none(), "{run:?}");
        assert!(!run.properties().is_spec, "{run:?}");
    }
    assert_eq!(document.body_paragraph_displayed_texts().unwrap()[0], "new");
}

// Exhaustive downstream patterns require the public property set to stay stable.
#[test]
fn character_properties_support_exhaustive_patterns() {
    use litchi_doc::parts::chp::CharacterProperties;

    let CharacterProperties {
        is_bold,
        symbol: _,
        is_italic: _,
        underline: _,
        is_strikethrough: _,
        is_double_strikethrough: _,
        font_size: _,
        font_index: _,
        font_index_fe: _,
        font_index_other: _,
        color: _,
        underline_color: _,
        border: _,
        shading: _,
        highlight: _,
        vertical_position: _,
        position: _,
        hyphenation: _,
        text_effect: _,
        is_small_caps: _,
        is_all_caps: _,
        is_hidden: _,
        is_ole2: _,
        is_obj: _,
        is_spec: _,
        is_data: _,
        pic_offset: _,
        obj_offset: _,
        is_outline: _,
        is_shadow: _,
        is_emboss: _,
        is_imprint: _,
        char_spacing: _,
        kerning: _,
        char_scale: _,
        language_id: _,
        language_id_fe: _,
        is_bidi: _,
        is_bold_bidi: _,
        is_italic_bidi: _,
        font_index_bidi: _,
        language_id_bidi: _,
        color_index_bidi: _,
        font_size_bidi: _,
        script_hint: _,
        is_no_proof: _,
        is_complex_scripts: _,
        style_index: _,
        properties_preserved_for_revision: _,
        preserved_properties_for_revision: _,
        conditional_formats: _,
        is_vanish: _,
        is_revision_inserted: _,
        revision_author_index: _,
        revision_timestamp: _,
        revision_id: _,
        formatting_revision_save_id: _,
        insertion_revision_save_id: _,
        is_revision_deleted: _,
        deletion_author_index: _,
        deletion_timestamp: _,
        deletion_revision_id: _,
        deletion_revision_save_id: _,
        has_formatting_revision: _,
        formatting_revision_author_index: _,
        formatting_revision_timestamp: _,
        display_field_revision: _,
    } = CharacterProperties::default();
    assert_eq!(is_bold, None);
}
