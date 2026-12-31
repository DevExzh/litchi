//! Textual views of a legacy DOC document.

use std::fmt;

use super::Doc;
use crate::error::{Code, Error, Result};
use crate::format::forms::Form;
use crate::view::Mode;
use serde::Serialize;

/// A compact OfficeCLI-shaped JSON view for the DOC paragraph projection.
#[derive(Debug, Clone, Serialize)]
#[serde(untagged)]
pub(crate) enum Json {
    Text(TextJson),
    Forms { forms: Vec<Form> },
    Annotated(AnnotatedJson),
    Outline(OutlineJson),
    Stats(StatsJson),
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

fn forms(doc: &Doc) -> Result<Vec<Form>> {
    Ok(doc
        .reader()?
        .legacy_form_fields()?
        .iter()
        .enumerate()
        .map(|(i, field)| {
            use litchi_doc::parts::form_fields::CheckBoxState;
            Form {
                path: format!("/formfield[{}]", i + 1),
                kind: super::objects::form_kind(field).into(),
                name: field.form_data().map(|data| data.name().to_owned()),
                value: field.cached_result().map(str::to_owned),
                checked: field
                    .form_data()
                    .and_then(|d| d.checkbox_state())
                    .and_then(|state| match state {
                        CheckBoxState::Undefined => None,
                        CheckBoxState::Checked => Some(true),
                        CheckBoxState::Unchecked => Some(false),
                    }),
            }
        })
        .collect())
}

/// Build the typed JSON view without an intermediate textual JSON round trip.
pub(crate) fn view_json(doc: &Doc, mode: Mode) -> Result<Json> {
    if mode == Mode::Forms {
        return Ok(Json::Forms { forms: forms(doc)? });
    }
    let paragraphs = doc.body_paragraph_displayed_texts()?;
    match mode {
        Mode::Text => Ok(Json::Text(TextJson {
            total_elements: paragraphs.len(),
            elements: paragraphs
                .iter()
                .enumerate()
                .map(|(index, text)| TextElement {
                    path: format!("/body/p[{}]", index + 1),
                    kind: "paragraph",
                    text: text.clone(),
                })
                .collect(),
        })),
        Mode::Annotated => {
            let mut content = String::new();
            view_to(doc, mode, &mut content)?;
            Ok(Json::Annotated(AnnotatedJson {
                view: "annotated",
                content,
            }))
        },
        Mode::Outline => Ok(Json::Outline(OutlineJson {
            paragraphs: paragraphs.len(),
            elements: paragraphs
                .iter()
                .enumerate()
                .map(|(index, text)| ParagraphJson {
                    number: index + 1,
                    text: text.clone(),
                })
                .collect(),
        })),
        Mode::Stats => {
            let words = paragraphs
                .iter()
                .map(|text| text.split_whitespace().count())
                .sum();
            let total_characters = paragraphs.iter().map(|text| text.chars().count()).sum();
            let empty_paragraphs = paragraphs.iter().filter(|text| text.is_empty()).count();
            let consecutive_spaces = paragraphs
                .iter()
                .map(|text| text.matches("  ").count())
                .sum();
            Ok(Json::Stats(StatsJson {
                paragraphs: paragraphs.len(),
                words,
                total_characters,
                empty_paragraphs,
                consecutive_spaces,
            }))
        },
        _ => Err(Error::new(
            Code::UnsupportedCapability,
            format!("the `{}` view is not supported for DOC", mode.name()),
        )
        .with_format(litchi_core::FileFormat::Doc)),
    }
}

fn annotate_objects(out: &mut dyn fmt::Write, objects: Vec<super::Node<'_>>) -> Result<()> {
    for node in objects {
        if let super::node::Item::Ole(object) = node.item() {
            writeln!(
                out,
                "[{}] {}",
                node.path(),
                object.program.as_deref().unwrap_or_default()
            )
            .map_err(sink)?;
        }
    }
    Ok(())
}

/// Render the four document modes supported by the tier-2 DOC adapter.
pub(crate) fn view_to<W: fmt::Write>(doc: &Doc, mode: Mode, out: &mut W) -> Result<()> {
    if mode == Mode::Forms {
        return crate::format::forms::write(forms(doc)?, out).map_err(sink);
    }
    let paragraphs = doc.body_paragraph_displayed_texts()?;
    match mode {
        Mode::Text => {
            for paragraph in paragraphs.iter() {
                writeln!(out, "{paragraph}").map_err(sink)?;
            }
        },
        Mode::Annotated => {
            for (index, paragraph) in paragraphs.iter().enumerate() {
                writeln!(out, "[/body/p[{}]] {paragraph}", index + 1).map_err(sink)?;
                if paragraph.contains('\x13') {
                    let parent = super::Node::paragraph(doc, litchi_core::Position::new(index));
                    if let Some(p) = parent.native_paragraph()? {
                        annotate_objects(out, super::ole::nodes(&parent, p)?)?;
                    }
                }
            }
            if doc
                .parsed()
                .fields_table()
                .is_some_and(|t| !t.fields(litchi_doc::FieldStory::Textbox).is_empty())
                && let Some(boxes) = super::nav::tail(&super::Node::body(doc), &|k| {
                    k == super::spec::Kind::TextBox
                })?
            {
                for parent in boxes {
                    annotate_objects(out, super::ole::text_box_nodes(&parent)?)?;
                }
            }
        },
        Mode::Outline => {
            writeln!(out, "{} paragraphs", paragraphs.len()).map_err(sink)?;
            for (index, paragraph) in paragraphs.iter().enumerate() {
                writeln!(out, "├── [{}] \"{paragraph}\"", index + 1).map_err(sink)?;
            }
        },
        Mode::Stats => {
            let mut words = 0usize;
            let mut characters = 0usize;
            for paragraph in &paragraphs {
                words = words.saturating_add(paragraph.split_whitespace().count());
                characters = characters.saturating_add(paragraph.chars().count());
            }
            writeln!(out, "paragraphs: {}", paragraphs.len()).map_err(sink)?;
            writeln!(out, "words: {words}").map_err(sink)?;
            writeln!(out, "characters: {characters}").map_err(sink)?;
        },
        _ => {
            return Err(Error::new(
                Code::UnsupportedCapability,
                format!("the `{}` view is not supported for DOC", mode.name()),
            )
            .with_format(litchi_core::FileFormat::Doc));
        },
    }
    Ok(())
}

fn sink(_: fmt::Error) -> Error {
    Error::new(Code::IoError, "the DOC view output sink refused to write")
        .with_format(litchi_core::FileFormat::Doc)
}
