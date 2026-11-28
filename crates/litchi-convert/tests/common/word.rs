//! Snapshots of DOC and DOCX documents: main-story paragraphs and tables,
//! and a richer [`WordSnapshot`] covering formatting, stories and
//! references.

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

/// The field instructions of a DOC text, outermost first.
fn field_codes(text: &str, codes: &mut Vec<String>) {
    let mut stack: Vec<(String, bool)> = Vec::new();
    for character in text.chars() {
        match character {
            '\u{13}' => stack.push((String::new(), true)),
            '\u{14}' => {
                if let Some((code, in_code)) = stack.last_mut() {
                    if *in_code {
                        codes.push(code.clone());
                    }
                    *in_code = false;
                }
            },
            '\u{15}' => {
                if let Some((code, in_code)) = stack.pop()
                    && in_code
                {
                    codes.push(code);
                }
            },
            _ => {
                if let Some((code, true)) = stack.last_mut() {
                    code.push(character);
                }
            },
        }
    }
}

/// The text and structure two equivalent word-processing documents share,
/// beyond the main-story text of [`Snapshot`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct WordSnapshot {
    /// Main-story blocks in order: paragraph text, or a table's shape.
    pub(crate) body: Vec<String>,
    /// Header and footer texts, sorted and deduplicated.
    pub(crate) headers: Vec<String>,
    pub(crate) footers: Vec<String>,
    pub(crate) footnotes: Vec<String>,
    pub(crate) endnotes: Vec<String>,
    /// `author: text` of every comment.
    pub(crate) comments: Vec<String>,
    /// Field instruction keywords in order, hyperlinks excluded.
    pub(crate) fields: Vec<String>,
    /// Hyperlink targets, sorted.
    pub(crate) hyperlinks: Vec<String>,
    /// Bookmark names, sorted, hidden ones excluded.
    pub(crate) bookmarks: Vec<String>,
    pub(crate) sections: usize,
    pub(crate) images: usize,
    pub(crate) list_items: usize,
}

impl WordSnapshot {
    /// `(field, left, right)` for every field that differs.
    pub(crate) fn fields_differing(&self, other: &Self) -> Vec<(&'static str, String, String)> {
        let mut out = Vec::new();
        macro_rules! check {
            ($($field:ident),*) => {$(
                if self.$field != other.$field {
                    out.push((stringify!($field), format!("{:?}", self.$field), format!("{:?}", other.$field)));
                }
            )*};
        }
        check!(
            body, headers, footers, footnotes, endnotes, comments, fields, hyperlinks, bookmarks,
            sections, images, list_items
        );
        out
    }
}

fn keyword(code: &str) -> String {
    code.split_whitespace()
        .next()
        .unwrap_or("")
        .to_ascii_uppercase()
}

fn hyperlink_target(code: &str) -> Option<String> {
    let mut words = code.split_whitespace();
    if !words.next()?.eq_ignore_ascii_case("HYPERLINK") {
        return None;
    }
    let rest: Vec<&str> = words.collect();
    let rest = rest.join(" ");
    if let Some(anchor) = rest.strip_prefix("\\l ") {
        let anchor = anchor.trim_start();
        let anchor = match anchor.strip_prefix('"') {
            Some(quoted) => quoted.split('"').next().unwrap_or(""),
            None => anchor.split_whitespace().next().unwrap_or(""),
        };
        return Some(format!("#{anchor}"));
    }
    let target = rest
        .split('"')
        .nth(1)
        .map_or(rest.as_str(), |target| target);
    Some(target.to_owned())
}

fn texts(values: impl IntoIterator<Item = String>) -> Vec<String> {
    values
        .into_iter()
        .map(|text| normalize(&field_results(&text)))
        .filter(|text| !text.is_empty())
        .collect()
}

fn sorted(mut values: Vec<String>) -> Vec<String> {
    values.sort();
    values.dedup();
    values
}

fn shown_bookmark(name: &str) -> bool {
    !name.starts_with('_')
}

/// The rich snapshot of a DOC or DOCX document.
pub(crate) fn word_snapshot(bytes: &[u8], format: FileFormat) -> WordSnapshot {
    match format {
        FileFormat::Doc => doc_snapshot(bytes),
        FileFormat::Docx => docx_snapshot(bytes),
        other => panic!("{other:?} is not a word-processing format"),
    }
}

fn doc_snapshot(bytes: &[u8]) -> WordSnapshot {
    let package = litchi_doc::Package::from_bytes(bytes).expect("DOC opens");
    let document = package.document();
    let mut snapshot = WordSnapshot::default();
    let mut codes = Vec::new();
    for element in document
        .body_blocks()
        .expect("DOC blocks")
        .elements()
        .expect("DOC elements")
    {
        match element {
            litchi_doc::Element::Paragraph(paragraph) => {
                let text = paragraph.text().expect("DOC text");
                field_codes(text, &mut codes);
                let text = normalize(&field_results(text));
                if !text.is_empty() {
                    snapshot.body.push(text);
                }
                if paragraph
                    .properties()
                    .list_format_override
                    .is_some_and(|lfo| lfo > 0)
                {
                    snapshot.list_items += 1;
                }
                for run in paragraph.runs().expect("DOC runs") {
                    if run.has_image() {
                        snapshot.images += 1;
                    }
                }
            },
            litchi_doc::Element::Table(table) => {
                let rows = table.rows().expect("DOC rows");
                let columns = rows
                    .iter()
                    .map(|row| row.cell_count().expect("DOC cells"))
                    .max()
                    .unwrap_or(0);
                let mut cells = Vec::new();
                for row in &rows {
                    for cell in row.cells().expect("DOC cells") {
                        for paragraph in cell.paragraphs().expect("DOC cell paragraphs") {
                            let text = paragraph.text().expect("DOC text");
                            field_codes(text, &mut codes);
                            for run in paragraph.runs().expect("DOC runs") {
                                if run.has_image() {
                                    snapshot.images += 1;
                                }
                            }
                            cells.push(normalize(&field_results(text)));
                        }
                    }
                }
                cells.retain(|text| !text.is_empty());
                snapshot.body.push(format!(
                    "table {}x{columns}: {}",
                    rows.len(),
                    cells.join(" | ")
                ));
            },
        }
    }
    for code in &codes {
        match hyperlink_target(code) {
            Some(target) => snapshot.hyperlinks.push(target),
            None => snapshot.fields.push(keyword(code)),
        }
    }
    snapshot.hyperlinks = sorted(snapshot.hyperlinks);
    let stories = document.headers_footers().expect("DOC headers");
    snapshot.headers = sorted(texts(
        stories
            .iter()
            .filter(|story| story.is_header())
            .map(|story| story.text().to_owned()),
    ));
    snapshot.footers = sorted(texts(
        stories
            .iter()
            .filter(|story| story.is_footer())
            .map(|story| story.text().to_owned()),
    ));
    snapshot.footnotes = texts(
        document
            .footnotes()
            .expect("DOC footnotes")
            .into_iter()
            .map(|note| note.text),
    );
    snapshot.endnotes = texts(
        document
            .endnotes()
            .expect("DOC endnotes")
            .into_iter()
            .map(|note| note.text),
    );
    snapshot.comments = document
        .comments()
        .expect("DOC comments")
        .into_iter()
        .map(|comment| {
            format!(
                "{}: {}",
                comment.author,
                normalize(&field_results(&comment.text))
            )
        })
        .collect();
    snapshot.bookmarks = sorted(
        document
            .bookmarks()
            .expect("DOC bookmarks")
            .into_iter()
            .map(|bookmark| bookmark.name)
            .filter(|name| shown_bookmark(name))
            .collect(),
    );
    snapshot.sections = document.sections().len();
    snapshot.images += count_floating_pictures(&document);
    snapshot
}

fn count_floating_pictures(document: &litchi_doc::Document) -> usize {
    document
        .shape_positions()
        .iter()
        .filter(|anchor| {
            document
                .floating_images_at(anchor.cp)
                .is_ok_and(|pictures| !pictures.is_empty())
        })
        .count()
}

fn docx_snapshot(bytes: &[u8]) -> WordSnapshot {
    let package = litchi_docx::Package::from_bytes(bytes).expect("DOCX opens");
    let document = package.document().expect("DOCX document");
    let mut snapshot = WordSnapshot::default();
    for block in document.body_blocks().expect("DOCX blocks").iter() {
        match block.to_block().expect("DOCX block") {
            litchi_docx::Block::Paragraph(paragraph) => {
                let text = normalize(&paragraph.text().expect("DOCX text"));
                if !text.is_empty() {
                    snapshot.body.push(text);
                }
            },
            litchi_docx::Block::Table(table) => {
                let rows = table.rows().expect("DOCX rows");
                let columns = rows
                    .iter()
                    .map(|row| row.cells().expect("DOCX cells").len())
                    .max()
                    .unwrap_or(0);
                let mut cells = Vec::new();
                for row in &rows {
                    for cell in row.cells().expect("DOCX cells") {
                        for paragraph in cell.paragraphs().expect("DOCX cell paragraphs") {
                            cells.push(normalize(&paragraph.text().expect("DOCX text")));
                        }
                    }
                }
                cells.retain(|text| !text.is_empty());
                snapshot.body.push(format!(
                    "table {}x{columns}: {}",
                    rows.len(),
                    cells.join(" | ")
                ));
            },
            _ => {},
        }
    }
    for field in document.fields().expect("DOCX fields") {
        match hyperlink_target(field.instruction()) {
            Some(target) => snapshot.hyperlinks.push(target),
            None => snapshot.fields.push(keyword(field.instruction())),
        }
    }
    for link in document.hyperlinks().expect("DOCX hyperlinks") {
        let target = match (link.url(), link.anchor()) {
            (Some(url), _) => url.to_owned(),
            (None, Some(anchor)) => format!("#{anchor}"),
            (None, None) => continue,
        };
        snapshot.hyperlinks.push(target);
    }
    snapshot.hyperlinks = sorted(snapshot.hyperlinks);
    snapshot.headers = sorted(texts(
        document
            .headers()
            .expect("DOCX headers")
            .iter()
            .map(|story| story.text().expect("DOCX header text")),
    ));
    snapshot.footers = sorted(texts(
        document
            .footers()
            .expect("DOCX footers")
            .iter()
            .map(|story| story.text().expect("DOCX footer text")),
    ));
    snapshot.footnotes = texts(
        document
            .footnotes()
            .expect("DOCX footnotes")
            .iter()
            .map(|note| note.text().expect("DOCX note text")),
    );
    snapshot.endnotes = texts(
        document
            .endnotes()
            .expect("DOCX endnotes")
            .iter()
            .map(|note| note.text().expect("DOCX note text")),
    );
    snapshot.comments = document
        .comments()
        .expect("DOCX comments")
        .iter()
        .map(|comment| {
            format!(
                "{}: {}",
                comment.author(),
                normalize(&comment.text().expect("DOCX comment text"))
            )
        })
        .collect();
    snapshot.bookmarks = sorted(
        document
            .bookmarks()
            .expect("DOCX bookmarks")
            .iter()
            .map(|bookmark| bookmark.name().to_owned())
            .filter(|name| shown_bookmark(name))
            .collect(),
    );
    snapshot.sections = document.sections().expect("DOCX sections").len();
    let xml = package
        .part_xml("/word/document.xml")
        .expect("DOCX document part")
        .map(|bytes| String::from_utf8_lossy(&bytes).into_owned())
        .unwrap_or_default();
    snapshot.images = xml.matches("<a:blip ").count() + xml.matches("<v:imagedata ").count();
    snapshot.list_items = document.list_items().expect("DOCX list items").len();
    snapshot
}
