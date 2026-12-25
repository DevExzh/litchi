//! New notes and comments bring the styles of Word they refer to.
use litchi_core::Position;
use litchi_docx::document::{ElementPath, ElementStep, NewNote, NoteKind};
use litchi_docx::styles::Type;
use litchi_docx::styles::catalog::{NewStyle, StyleChange};

fn package(styles: &[(&str, &str, Type)]) -> litchi_docx::Package {
    let mut builder = litchi_docx::Builder::new().unwrap();
    builder.document().unwrap().add_paragraph_with_text("Claim");
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    for (id, name, kind) in styles {
        edit.add_style(
            &NewStyle::new(*id, *kind).with_change(StyleChange::default().with_name(*name)),
        )
        .unwrap();
    }
    edit.commit().unwrap().into_package()
}

fn add(package: &litchi_docx::Package, kind: NoteKind) -> litchi_docx::Package {
    let mut edit = package.edit().unwrap();
    let paragraph = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    edit.add_note_at(kind, &paragraph, None, &NewNote::new("Source."))
        .unwrap();
    edit.commit().unwrap().into_package()
}

fn part(package: &litchi_docx::Package, name: &str) -> String {
    let uri = litchi_opc::packuri::PackURI::new(name).unwrap();
    let part = package.opc_package().get_part(&uri).unwrap();
    String::from_utf8(part.blob().to_vec()).unwrap()
}

#[test]
fn notes_define_the_missing_styles_once() {
    let source = package(&[]);
    let before = source.style_catalog().unwrap().unwrap().entries().len();
    let one = add(&source, NoteKind::Footnote);
    let two = add(&one, NoteKind::Footnote);
    let both = add(&two, NoteKind::Endnote);
    let catalog = both.style_catalog().unwrap().unwrap();
    // A blank document has the two text styles already.
    assert_eq!(catalog.entries().len(), before + 2);
    assert!(part(&both, "/word/styles.xml").contains(
        r#"<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>"#
    ));
    assert!(catalog.get("EndnoteReference").is_some());
}

#[test]
fn notes_use_the_identifiers_of_a_localized_document() {
    let source = package(&[
        ("Funotenzeichen", "footnote reference", Type::Character),
        ("EndnoteReference", "something else", Type::Character),
    ]);
    let next = add(&add(&source, NoteKind::Footnote), NoteKind::Endnote);
    let document = part(&next, "/word/document.xml");
    assert!(document.contains(r#"<w:rStyle w:val="Funotenzeichen"/>"#));
    assert!(document.contains(r#"<w:rStyle w:val="EndnoteReference"/>"#));
    assert_eq!(
        part(&next, "/word/styles.xml"),
        part(&source, "/word/styles.xml")
    );
}
