//! A dump without the sections of a DOC file, for a body whose replay has no
//! room for them. Everything else keeps its place: headers and footers of the
//! first section, notes and fields.
use super::super::BatchItem;
use super::{Out, Props};
use crate::Key;
use std::collections::{BTreeMap, HashSet};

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
/// `None` when the commands of the body have no place for one of these texts;
/// `out` is then of no use.
pub(super) fn leave_out(
    out: &mut Out,
    stories: Vec<BatchItem<'static>>,
) -> Option<Vec<BatchItem<'static>>> {
    let mut kept = Vec::with_capacity(stories.len());
    let mut texts = BTreeMap::new();
    let begun = with_text(&out.items);
    // Whether the header or footer being written belongs to a later section.
    let mut later = false;
    // The paragraph whose text began with the last break.
    let mut opened: Option<usize> = None;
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
                } else if opened.is_none() || opened != paragraph(parent) {
                    let first = kept
                        .last()
                        .is_none_or(|item: &BatchItem<'_>| item.parent.as_deref() != Some(parent));
                    opened = paragraph(parent).filter(|number| first && !begun.contains(number));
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
            Some("run") => {
                if let Some(number) = opened.take_if(|number| paragraph(parent) == Some(*number)) {
                    let props = item.props.take().unwrap_or_default();
                    if texts.insert(number, props).is_some() {
                        return None;
                    }
                    continue;
                }
            },
            _ => {},
        }
        opened = None;
        kept.push(item);
    }
    write_texts(out, texts).then_some(kept)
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

/// Put the text of each paragraph, by its number, into the command that adds
/// it, and the formatting of the text behind that. Return whether every text
/// found its paragraph.
fn write_texts(out: &mut Out, mut texts: BTreeMap<usize, Props<'static>>) -> bool {
    if texts.is_empty() {
        return true;
    }
    // A new file already holds the first paragraph, so no command adds it. Its
    // text comes behind all layout, which a replay refuses after new text.
    let opening = texts.remove(&1);
    let mut number = 1;
    for item in std::mem::take(&mut out.items) {
        let added = is_paragraph(&item);
        number += usize::from(added);
        if added && let Some(props) = texts.remove(&number) {
            write(out, item, number, props);
        } else {
            out.items.push(item);
        }
    }
    if let Some(props) = opening {
        let mut item = BatchItem::new("set");
        item.path = Some("/body/p[1]".into());
        write(out, item, 1, props);
    }
    texts.is_empty()
}

/// Write `item`, which adds or sets the paragraph `number`, with the text of
/// `props`.
fn write(out: &mut Out, mut item: BatchItem<'static>, number: usize, props: Props<'static>) {
    let (text, look): (Props<'_>, Props<'_>) =
        props.into_iter().partition(|(key, _)| key == "text");
    item.props.get_or_insert_default().extend(text);
    out.items.push(item);
    out.set(&format!("/body/p[{number}]/r[1]"), look);
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_core::FileFormat;

    fn add(parent: &str, kind: &'static str, text: Option<&'static str>) -> BatchItem<'static> {
        let mut item = BatchItem::new("add");
        item.parent = Some(parent.to_owned().into());
        item.kind = Some(kind.into());
        item.props = text.map(|text| Props::new().with(Key::wire("text"), text));
        item
    }

    fn text_of(item: &BatchItem<'_>) -> Option<String> {
        let text = item.props.as_ref()?.get(Key::wire("text"))?;
        text.as_text().map(str::to_owned)
    }

    #[test]
    fn a_text_goes_to_its_own_paragraph_or_the_dump_is_refused() {
        let story = |number: usize, text| {
            let parent = format!("/body/p[{number}]");
            [
                add(&parent, "section", None),
                add(&parent, "run", Some(text)),
            ]
        };
        let body = || {
            let mut out = Out::new(FileFormat::Doc);
            out.items.push(BatchItem::new("meta"));
            out.items.push(add("/body", "paragraph", None));
            out.items.push(add("/body", "paragraph", None));
            out
        };
        // The order of the commands does not matter.
        let mut out = body();
        let stories = [story(3, "Three"), story(1, "One"), story(2, "Two")].concat();
        assert_eq!(leave_out(&mut out, stories), Some(Vec::new()));
        let texts: Vec<_> = out.items.iter().filter_map(text_of).collect();
        assert_eq!(texts, ["Two", "Three", "One"]);
        assert_eq!(out.items[3].path.as_deref(), Some("/body/p[1]"));

        for stories in [
            story(4, "Four").to_vec(),
            [story(2, "Two"), story(1, "One"), story(2, "Again")].concat(),
        ] {
            assert_eq!(leave_out(&mut body(), stories), None);
        }
    }
}
