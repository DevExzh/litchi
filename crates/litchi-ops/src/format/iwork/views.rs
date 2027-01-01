//! Textual views of an iWork object tree: text, annotated text, outline and
//! statistics, in the shapes of the ODF object-tree adapter.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::fmt;

use serde::Serialize;

use super::Iwork;
use super::tree::{At, Item};
use crate::error::{Code, Error, Result};
use crate::node::NodePath;
use crate::view::Mode;

/// A JSON view of an object tree.
#[derive(Debug, Clone, Serialize)]
#[serde(untagged)]
pub(crate) enum Json {
    Text(TextJson),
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
    elements: Vec<OutlineElement>,
}

#[derive(Debug, Clone, Serialize)]
struct OutlineElement {
    path: String,
    #[serde(rename = "type")]
    kind: &'static str,
    depth: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    name: Option<String>,
    #[serde(rename = "childCount")]
    child_count: usize,
}

#[derive(Debug, Clone, Serialize)]
pub(crate) struct StatsJson {
    elements: usize,
    #[serde(rename = "byType")]
    by_type: BTreeMap<&'static str, usize>,
    words: usize,
    #[serde(rename = "totalCharacters")]
    total_characters: usize,
}

fn path(item: &Item) -> String {
    let path = NodePath::new(item.path()).to_string();
    if path.is_empty() {
        "/".to_owned()
    } else {
        path
    }
}

fn depth(item: &Item) -> usize {
    item.path().len()
}

/// Pages body paragraphs also appear in the section text. On a Keynote
/// slide, placeholders, shapes and notes each own the full text of their
/// paragraphs and runs. Keep the annotated view addressable at every level.
fn content_text<'a>(file: &Iwork, item: &'a Item) -> Option<Cow<'a, str>> {
    use crate::vocab::ElementKind;
    use litchi_core::FileFormat;

    match (file.format(), item.element_kind()) {
        (FileFormat::Pages, ElementKind::Section)
        | (FileFormat::Keynote, ElementKind::Paragraph | ElementKind::Run) => None,
        #[cfg(feature = "numbers")]
        (FileFormat::Numbers, ElementKind::Cell) => super::numbers::content_text(file, item),
        _ => item.text().map(Cow::Borrowed),
    }
    .filter(|text| !text.is_empty())
}

/// The `mode` view as JSON.
pub(crate) fn view_json(file: &Iwork, mode: Mode) -> Result<Json> {
    file.checked_tree()?;
    #[cfg(feature = "pages")]
    file.check_regions()?;
    let items = file.ordered(mode);
    file.check_materialized_parts()?;
    match mode {
        Mode::Text => {
            let elements: Vec<TextElement> = items
                .iter()
                .filter_map(|(_, item)| {
                    let text = content_text(file, item)?;
                    Some(TextElement {
                        path: path(item),
                        kind: item.type_name(),
                        text: text.into_owned(),
                    })
                })
                .collect();
            Ok(Json::Text(TextJson {
                total_elements: elements.len(),
                elements,
            }))
        },
        Mode::Annotated => {
            let mut content = String::new();
            view_to(file, mode, &mut content)?;
            Ok(Json::Annotated(AnnotatedJson {
                view: "annotated",
                content,
            }))
        },
        Mode::Outline => {
            let mut elements = Vec::with_capacity(items.len());
            for &(at, item) in &items {
                elements.push(OutlineElement {
                    path: path(item),
                    kind: item.type_name(),
                    depth: depth(item),
                    name: item.label().map(str::to_owned),
                    child_count: file.kids(at).len(),
                });
                #[cfg(feature = "numbers")]
                if let Some(cells) = axes_after(file, at, item) {
                    let table = NodePath::new(&cells.path).to_string();
                    for (kind, count) in axes(cells) {
                        for position in 1..=count {
                            elements.push(OutlineElement {
                                path: format!("{table}/{kind}[{position}]"),
                                kind,
                                depth: cells.path.len() + 1,
                                name: None,
                                child_count: 0,
                            });
                        }
                    }
                }
            }
            Ok(Json::Outline(OutlineJson { elements }))
        },
        Mode::Stats => Ok(Json::Stats(stats(file, &items))),
        _ => Err(unsupported(file, mode)),
    }
}

// Rows and columns follow the last cell or merge, or the table itself
// when there are no stored cells or merges. No view needs their sizes.
#[cfg(feature = "numbers")]
fn axes_after<'a>(file: &'a Iwork, at: At, item: &Item) -> Option<&'a super::numbers::Cells> {
    if file.format() != litchi_core::FileFormat::Numbers {
        return None;
    }
    let (part, next) = if at.part == 0 {
        (item.part(), 0)
    } else {
        (at.part, at.index + 1)
    };
    let Some(super::Part::Table(cells)) = file.built().parts.get(part.checked_sub(1)? as usize)
    else {
        return None;
    };
    (next == cells.axis_start()).then_some(cells)
}

#[cfg(feature = "numbers")]
fn axes(cells: &super::numbers::Cells) -> [(&'static str, u32); 2] {
    let [rows, columns] = cells.axes;
    [("row", rows), ("col", columns)]
}

fn stats(file: &Iwork, items: &[(At, &Item)]) -> StatsJson {
    let mut stats = StatsJson {
        elements: items.len(),
        by_type: BTreeMap::new(),
        words: 0,
        total_characters: 0,
    };
    #[cfg(feature = "numbers")]
    for part in &file.built().parts {
        #[cfg(not(any(feature = "pages", feature = "keynote")))]
        let super::Part::Table(cells) = part;
        #[cfg(any(feature = "pages", feature = "keynote"))]
        let super::Part::Table(cells) = part else {
            continue;
        };
        for (kind, count) in axes(cells) {
            if count != 0 {
                stats.elements += count as usize;
                *stats.by_type.entry(kind).or_default() += count as usize;
            }
        }
    }
    for (_, item) in items {
        *stats.by_type.entry(item.type_name()).or_default() += 1;
        if let Some(text) = content_text(file, item) {
            stats.words += text.split_whitespace().count();
            stats.total_characters += text.chars().count();
        }
    }
    stats
}

/// Stream the `mode` view as text.
pub(crate) fn view_to<W: fmt::Write>(file: &Iwork, mode: Mode, out: &mut W) -> Result<()> {
    file.checked_tree()?;
    #[cfg(feature = "pages")]
    file.check_regions()?;
    let items = file.ordered(mode);
    file.check_materialized_parts()?;
    let sink = |_: fmt::Error| {
        Error::new(Code::IoError, "the view output sink refused to write")
            .with_format(file.format())
    };
    match mode {
        Mode::Text => {
            for text in items
                .iter()
                .filter_map(|(_, item)| content_text(file, item))
            {
                writeln!(out, "{text}").map_err(sink)?;
            }
        },
        Mode::Annotated => {
            for (_, item) in &items {
                if let Some(text) = item.text().filter(|text| !text.is_empty()) {
                    writeln!(out, "[{}] {text}", path(item)).map_err(sink)?;
                }
            }
        },
        Mode::Outline => {
            for &(_at, item) in &items {
                let indent = "  ".repeat(depth(item));
                match item.label() {
                    Some(name) => writeln!(out, "{indent}{} \"{name}\"", path(item)),
                    None => writeln!(out, "{indent}{}", path(item)),
                }
                .map_err(sink)?;
                #[cfg(feature = "numbers")]
                if let Some(cells) = axes_after(file, _at, item) {
                    let table = NodePath::new(&cells.path).to_string();
                    let indent = "  ".repeat(cells.path.len() + 1);
                    for (kind, count) in axes(cells) {
                        for position in 1..=count {
                            writeln!(out, "{indent}{table}/{kind}[{position}]").map_err(sink)?;
                        }
                    }
                }
            }
        },
        Mode::Stats => {
            let stats = stats(file, &items);
            writeln!(out, "elements: {}", stats.elements).map_err(sink)?;
            for (kind, count) in &stats.by_type {
                writeln!(out, "{kind}: {count}").map_err(sink)?;
            }
            writeln!(out, "words: {}", stats.words).map_err(sink)?;
            writeln!(out, "characters: {}", stats.total_characters).map_err(sink)?;
        },
        _ => return Err(unsupported(file, mode)),
    }
    Ok(())
}

fn unsupported(file: &Iwork, mode: Mode) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        format!(
            "the `{}` view is not supported for this format",
            mode.name()
        ),
    )
    .with_format(file.format())
}
