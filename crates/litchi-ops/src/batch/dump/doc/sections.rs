//! A dump without the sections of a DOC file, for a body whose replay has no
//! room for them. Everything else keeps its place: headers and footers of the
//! first section, notes and fields.
use super::super::BatchItem;
use super::{Out, Props};
use crate::Key;
use std::collections::HashSet;

/// The number of `N` in the body path `/body/p[N]`.
fn paragraph(path: &str) -> Option<usize> {
    path.strip_prefix("/body/p[")?
        .strip_suffix(']')?
        .parse()
        .ok()
}

fn is_paragraph(item: &BatchItem<'_>) -> bool {
    item.parent.as_deref() == Some("/body") && item.kind.as_deref() == Some("paragraph")
}

/// Drop every command for a section from the `stories` that follow the body.
/// Text behind a break goes back into the command that writes its paragraph.
pub(super) fn leave_out(
    out: &mut Out,
    stories: Vec<BatchItem<'static>>,
) -> Vec<BatchItem<'static>> {
    let mut kept = Vec::with_capacity(stories.len());
    let mut texts = Vec::new();
    let begun = with_text(&out.items);
    // Whether the header or footer being written belongs to a later section.
    let mut later = false;
    // The paragraph whose text began with the last break.
    let mut opened: Option<String> = None;
    for mut item in stories {
        let parent = item.parent.as_deref().unwrap_or_default();
        let place = item.path.as_deref().unwrap_or(parent);
        let kind = item.kind.as_deref();
        match kind {
            Some("section") => {
                if parent == "/body" {
                    // The break also made the paragraph behind it.
                    let mut blank = BatchItem::new("add");
                    blank.parent = Some("/body".into());
                    blank.kind = Some("paragraph".into());
                    kept.push(blank);
                } else if opened.as_deref() != Some(parent) {
                    let first = kept
                        .last()
                        .is_none_or(|item: &BatchItem<'_>| item.parent.as_deref() != Some(parent));
                    let empty = paragraph(parent).is_some_and(|number| !begun.contains(&number));
                    opened = (first && empty).then(|| parent.to_owned());
                }
                continue;
            },
            Some("header" | "footer") => {
                later = parent.starts_with("/section[") && parent != "/section[1]";
                if parent == "/section[1]" {
                    item.parent = Some("/".into());
                }
                if later {
                    continue;
                }
            },
            _ if place.starts_with("/header[") || place.starts_with("/footer[") => {
                if later {
                    continue;
                }
            },
            // Only the switch for unused headers was written before.
            _ if place.starts_with("/section[") => {
                let unused = place == "/section[1]"
                    && item.props.as_ref().is_some_and(|props| {
                        props.len() == 1 && props.get(Key::wire("titlePage")).is_some()
                    });
                if !unused {
                    continue;
                }
            },
            Some("run") if opened.as_deref() == Some(parent) => {
                if let (Some(number), Some(props)) = (paragraph(parent), item.props.take()) {
                    texts.push((number, props));
                }
                opened = None;
                continue;
            },
            _ => {},
        }
        opened = None;
        kept.push(item);
    }
    write_texts(out, texts);
    kept
}

/// The numbers of the paragraphs whose own command writes text.
fn with_text(body: &[BatchItem<'_>]) -> HashSet<usize> {
    let mut number = 1;
    let mut found = HashSet::new();
    for item in body {
        let first = item.path.as_deref() == Some("/body/p[1]");
        number += usize::from(is_paragraph(item));
        if (first || is_paragraph(item))
            && item
                .props
                .as_ref()
                .is_some_and(|props| props.get(Key::wire("text")).is_some())
        {
            found.insert(if first { 1 } else { number });
        }
    }
    found
}

/// Put each text into the command of its body paragraph, and the formatting
/// of the text behind it. The paragraphs are in the order of the body.
fn write_texts(out: &mut Out, texts: Vec<(usize, Props<'static>)>) {
    if texts.is_empty() {
        return;
    }
    let body = std::mem::take(&mut out.items);
    let mut texts = texts.into_iter().peekable();
    // A new file already holds the first paragraph.
    let mut number = 1;
    let first = body
        .iter()
        .position(|item| item.path.as_deref() == Some("/body/p[1]"))
        .or_else(|| body.iter().position(is_paragraph))
        .unwrap_or(body.len());
    let mut write = |out: &mut Out, item: Option<BatchItem<'static>>, number: usize| {
        let Some((_, props)) = texts.next_if(|(paragraph, _)| *paragraph == number) else {
            out.items.extend(item);
            return;
        };
        let (text, look): (Props<'_>, Props<'_>) =
            props.into_iter().partition(|(key, _)| key == "text");
        let mut item = item.unwrap_or_else(|| {
            let mut item = BatchItem::new("set");
            item.path = Some("/body/p[1]".into());
            item
        });
        item.props.get_or_insert_default().extend(text);
        out.items.push(item);
        out.set(&format!("/body/p[{number}]/r[1]"), look);
    };
    let end = body.len();
    for (index, item) in body.into_iter().enumerate() {
        if index == first {
            if item.path.as_deref() == Some("/body/p[1]") {
                write(out, Some(item), 1);
                continue;
            }
            write(out, None, 1);
        }
        if is_paragraph(&item) {
            number += 1;
            write(out, Some(item), number);
        } else {
            out.items.push(item);
        }
    }
    if first == end {
        write(out, None, 1);
    }
}
