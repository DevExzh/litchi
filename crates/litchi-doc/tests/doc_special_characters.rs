//! Special characters store a placeholder text: the run's `fSpec` flag and
//! `sprmCSymbol` name what Word displays. The stored text stays as it is;
//! `Run::displayed_text` and `Document::body_paragraph_displayed_texts`
//! give the displayed text, and an edit never writes over a placeholder.

use std::path::Path;

use litchi_core::Position;
use litchi_doc::Package;
use litchi_doc::body_text::Refusal;
use litchi_doc::writer::{Builder, CharacterFormatting, ParagraphFormatting};

fn fixture(name: &str) -> Package {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name);
    Package::from_bytes(&std::fs::read(path).unwrap()).unwrap()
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
    let mut writer = Builder::new();
    writer
        .add_paragraph_runs(
            vec![(
                "(".to_string(),
                CharacterFormatting {
                    special: Some(true),
                    symbol: Some(("Wingdings".to_string(), 0xF0E0)),
                    ..CharacterFormatting::default()
                },
            )],
            ParagraphFormatting::default(),
        )
        .unwrap();
    let bytes = writer.build().unwrap().to_bytes().unwrap();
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
