//! Textual views of a RTF document.

use std::fmt;

use super::Rtf;
use super::children::{Block, Body};
use crate::error::{Code, Error, Result};
use crate::view::Mode;
use serde::Serialize;

/// A compact OfficeCLI-shaped JSON view for the RTF paragraph projection.
#[derive(Debug, Clone, Serialize)]
#[serde(untagged)]
pub(crate) enum Json {
    Text(TextJson),
    Annotated(AnnotatedJson),
    Outline(OutlineJson),
    Stats(StatsJson),
    Forms {
        forms: Vec<crate::format::forms::Form>,
    },
}

#[derive(Debug, Clone, Serialize)]
pub(crate) struct TextJson {
    #[serde(rename = "totalElements")]
    total_elements: usize,
    elements: Vec<TextElement>,
}

#[derive(Debug, Clone, Serialize)]
struct TextElement {
    path: String,
    #[serde(rename = "type")]
    kind: &'static str,
    text: String,
}

#[derive(Debug, Clone, Serialize)]
pub(crate) struct AnnotatedJson {
    view: &'static str,
    content: String,
}

#[derive(Debug, Clone, Serialize)]
pub(crate) struct OutlineJson {
    paragraphs: usize,
    elements: Vec<ParagraphJson>,
}

#[derive(Debug, Clone, Serialize)]
struct ParagraphJson {
    number: usize,
    text: String,
}

#[derive(Debug, Clone, Serialize)]
pub(crate) struct StatsJson {
    paragraphs: usize,
    words: usize,
    #[serde(rename = "totalCharacters")]
    total_characters: usize,
    #[serde(rename = "emptyParagraphs")]
    empty_paragraphs: usize,
    #[serde(rename = "consecutiveSpaces")]
    consecutive_spaces: usize,
}

// Field results occupy no bytes in the paragraph. Walk them once and
// allocate only where a result actually interrupts the body text.
fn with_fields(
    p: litchi_rtf::text::Paragraph<'_>,
    fields: &mut std::iter::Peekable<impl Iterator<Item = (usize, usize, String)>>,
) -> Option<String> {
    let range = p.text_range();
    let belongs = |&(_, at, _): &(usize, usize, String)| range.start <= at && at <= range.end;
    if !fields.peek().is_some_and(belongs) {
        return None;
    }
    let text = p.to_text();
    let mut out = String::new();
    let mut start = 0;
    while let Some((_, at, field)) = fields.next_if(belongs) {
        let end = at - range.start;
        out.push_str(text.get(start..end)?);
        out.push_str(&field);
        start = end;
    }
    out.push_str(text.get(start..)?);
    Some(out)
}

/// Build the requested JSON projection directly from native paragraph views.
pub(crate) fn view_json(doc: &Rtf, mode: Mode) -> Result<Json> {
    let paragraphs = doc.0.package.body().paragraphs();
    let count = doc.0.package.paragraph_count();
    match mode {
        Mode::Text => {
            let mut elements = Vec::with_capacity(count + doc.package().tables().len());
            let mut fields = doc.package().body_table_results().peekable();
            elements.extend(Body::visible(doc).map(|block| match block {
                Block::Paragraph(i, paragraph) => TextElement {
                    path: format!("/body/p[{}]", i + 1),
                    kind: "paragraph",
                    text:
                        with_fields(paragraph, &mut fields).unwrap_or_else(|| paragraph.to_text()),
                },
                Block::Table(i, table) => TextElement {
                    path: format!("/body/tbl[{}]", i + 1),
                    kind: "table",
                    text: TableText(table, doc.package().leading_cell_field_text(i)).to_string(),
                },
            }));
            for (i, _, text) in fields {
                elements.push(TextElement {
                    path: format!("/field[{}]", i + 1),
                    kind: "field",
                    text,
                });
            }
            Ok(Json::Text(TextJson {
                total_elements: elements.len(),
                elements,
            }))
        },
        Mode::Annotated => {
            let mut content = String::new();
            view_to(doc, mode, &mut content)?;
            Ok(Json::Annotated(AnnotatedJson {
                view: "annotated",
                content,
            }))
        },
        Mode::Outline => Ok(Json::Outline(OutlineJson {
            paragraphs: count,
            elements: paragraphs
                .enumerate()
                .map(|(index, paragraph)| ParagraphJson {
                    number: index + 1,
                    text: paragraph.to_text(),
                })
                .collect(),
        })),
        Mode::Stats => Ok(Json::Stats(stats(doc))),
        Mode::Forms => Ok(Json::Forms {
            forms: super::forms::list(doc),
        }),
        _ => Err(unsupported(mode)),
    }
}

fn stats(doc: &Rtf) -> StatsJson {
    let mut stats = StatsJson {
        paragraphs: doc.0.package.paragraph_count(),
        words: 0,
        total_characters: 0,
        empty_paragraphs: 0,
        consecutive_spaces: 0,
    };
    for paragraph in doc.0.package.body().paragraphs() {
        let text = paragraph.as_str().map_or_else(
            || std::borrow::Cow::Owned(paragraph.to_text()),
            std::borrow::Cow::Borrowed,
        );
        stats.words += text.split_whitespace().count();
        stats.total_characters += text.chars().count();
        stats.empty_paragraphs += usize::from(text.is_empty());
        stats.consecutive_spaces += text.matches("  ").count();
    }
    stats
}

/// Stream document views from the immutable native story.
pub(crate) fn view_to<W: fmt::Write>(doc: &Rtf, mode: Mode, out: &mut W) -> Result<()> {
    let paragraphs = doc.0.package.body().paragraphs();
    match mode {
        Mode::Forms => {
            return crate::format::forms::write(super::forms::list(doc), out).map_err(sink);
        },
        Mode::Text | Mode::Annotated => {
            let mut fields = doc.package().body_table_results().peekable();
            for block in Body::visible(doc) {
                match block {
                    Block::Paragraph(i, p) => {
                        if mode == Mode::Annotated {
                            write!(out, "[/body/p[{}]] ", i + 1).map_err(sink)?;
                        }
                        if let Some(text) = with_fields(p, &mut fields) {
                            writeln!(out, "{text}").map_err(sink)?;
                        } else {
                            writeln!(out, "{p}").map_err(sink)?;
                        }
                    },
                    Block::Table(i, t) => {
                        if mode == Mode::Annotated {
                            write!(out, "[/body/tbl[{}]] ", i + 1).map_err(sink)?;
                        }
                        writeln!(
                            out,
                            "{}",
                            TableText(t, doc.package().leading_cell_field_text(i))
                        )
                        .map_err(sink)?;
                    },
                }
            }
            for (i, _, text) in fields {
                if mode == Mode::Annotated {
                    write!(out, "[/field[{}]] ", i + 1).map_err(sink)?;
                }
                writeln!(out, "{text}").map_err(sink)?;
            }
        },
        Mode::Outline => {
            writeln!(out, "{} paragraphs", doc.0.package.paragraph_count()).map_err(sink)?;
            for (index, paragraph) in paragraphs.enumerate() {
                writeln!(out, "├── [{}] \"{paragraph}\"", index + 1).map_err(sink)?;
            }
        },
        Mode::Stats => {
            let stats = stats(doc);
            writeln!(out, "paragraphs: {}", stats.paragraphs).map_err(sink)?;
            writeln!(out, "words: {}", stats.words).map_err(sink)?;
            writeln!(out, "characters: {}", stats.total_characters).map_err(sink)?;
        },
        _ => return Err(unsupported(mode)),
    }
    Ok(())
}

struct TableText<'a>(&'a litchi_rtf::Table<'a>, Option<std::borrow::Cow<'a, str>>);

impl fmt::Display for TableText<'_> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if let Some(text) = &self.1 {
            f.write_str(text)?;
        }
        for (r, row) in self.0.rows().iter().enumerate() {
            if r != 0 {
                f.write_str("\n")?;
            }
            for (c, cell) in row.cells().iter().enumerate() {
                if c != 0 {
                    f.write_str("\t")?;
                }
                let mut start = 0;
                for nested in cell.nested_tables() {
                    f.write_str(&cell.text()[start..nested.text_offset])?;
                    if nested.text_offset > start
                        && !cell.text()[..nested.text_offset].ends_with('\n')
                    {
                        f.write_str("\n")?;
                    }
                    TableText(&nested.table, None).fmt(f)?;
                    start = nested.text_offset;
                    if start < cell.text().len() && !cell.text()[start..].starts_with('\n') {
                        f.write_str("\n")?;
                    }
                }
                f.write_str(&cell.text()[start..])?;
            }
        }
        Ok(())
    }
}

fn unsupported(mode: Mode) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        format!("the `{}` view is not supported for RTF", mode.name()),
    )
    .with_format(litchi_core::FileFormat::Rtf)
}
fn sink(_: fmt::Error) -> Error {
    Error::new(Code::IoError, "the RTF view output sink refused to write")
        .with_format(litchi_core::FileFormat::Rtf)
}
