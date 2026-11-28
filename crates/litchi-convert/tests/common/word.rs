//! Snapshots of DOC and DOCX documents: main-story paragraphs and tables.

use litchi_convert::FileFormat;

use super::{Block, Snapshot, normalize};

/// The snapshot of a DOC or DOCX document.
pub(crate) fn snapshot(bytes: &[u8], format: FileFormat) -> Snapshot {
    let (paragraphs, tables) = match format {
        FileFormat::Doc => {
            let package = litchi_doc::Package::from_bytes(bytes).expect("DOC opens");
            let document = package.document();
            let paragraphs: Vec<String> = document
                .body_paragraphs()
                .map(|paragraph| paragraph.expect("DOC paragraph text").to_owned())
                .collect();
            let tables: Vec<usize> = document
                .tables()
                .expect("DOC tables")
                .iter()
                .map(|table| table.row_count().expect("DOC table rows"))
                .collect();
            (paragraphs, tables)
        },
        FileFormat::Docx => {
            let package = litchi_docx::Package::from_bytes(bytes).expect("DOCX opens");
            let document = package.document().expect("DOCX document");
            let paragraphs: Vec<String> = document
                .paragraphs()
                .expect("DOCX paragraphs")
                .iter()
                .map(|paragraph| paragraph.text().expect("DOCX paragraph text").to_string())
                .collect();
            let tables: Vec<usize> = document
                .tables()
                .expect("DOCX tables")
                .iter()
                .map(|table| table.row_count().expect("DOCX table rows"))
                .collect();
            (paragraphs, tables)
        },
        other => panic!("{other:?} is not a word-processing format"),
    };
    let mut blocks: Vec<Block> = paragraphs
        .iter()
        .map(|text| normalize(&field_results(text)))
        .filter(|text| !text.is_empty())
        .map(Block::Paragraph)
        .collect();
    blocks.extend(tables.into_iter().map(|rows| Block::Table { rows }));
    Snapshot { blocks }
}

/// `text` with every field code removed, keeping field results, and without
/// the DOC control characters that mark anchors (footnote, comment, picture).
///
/// A DOC field is `0x13 code 0x14 result 0x15`, or `0x13 code 0x15` without
/// a result; fields nest.
pub(crate) fn field_results(text: &str) -> String {
    // One entry per open field: whether its code part is still running.
    let mut open: Vec<bool> = Vec::new();
    let mut out = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '\u{13}' => open.push(true),
            '\u{14}' => {
                if let Some(in_code) = open.last_mut() {
                    *in_code = false;
                }
            },
            '\u{15}' => {
                open.pop();
            },
            '\u{1}'..='\u{8}' => {},
            _ if open.iter().any(|in_code| *in_code) => {},
            _ => out.push(character),
        }
    }
    out
}
