//! Edit ODP comments in the package annotation inventory.
use super::{Item, Kind, Node, SemanticLimits, WriteCommit, admit};
use crate::{Code, Error, Props, Result};
use litchi_odp::annotation::Annotation;

pub(super) fn write(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<WriteCommit> {
    let change = plan(node, props, limits, replay)?;
    super::commit_changes(node.file(), change.as_slice(), limits)
}

pub(super) fn plan(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<Option<litchi_odp::scene::Change>> {
    let file = node.file();
    let current = match node.item() {
        Item::Comment(i) => Some(&file.annotations()?[*i]),
        Item::Slide(_) => None,
        _ => unreachable!("annotation owner"),
    };
    let mut values = admit(file, current.map(|_| node), Kind::Comment, props, limits)?;
    let mut next = Annotation::new("");
    if current.is_some() || values.text.is_some() {
        next.clear_body();
    }
    if current.is_none() {
        let author = values.comment[0]
            .as_deref()
            .filter(|a| !a.is_empty())
            .ok_or_else(|| {
                Error::new(Code::MissingProperty, "comments require an author")
                    .with_property_wire("author")
            })?;
        // Only a newly authored comment gets generated initials. In a
        // dump their absence is itself part of the source metadata.
        if !replay && values.comment[1].is_none() {
            values.comment[1] = Some(
                author
                    .split_whitespace()
                    .filter_map(|w| w.chars().next())
                    .collect(),
            );
        }
    }
    if let Some(text) = values.text
        && current.is_none_or(|info| super::super::node::annotation_text(info) != text)
    {
        for line in text.split('\n') {
            next.push_paragraph(line);
        }
    }
    let [author, initials, date] = values.comment;
    if author.is_some() && current.and_then(|i| i.author()) != author {
        next.set_creator(author.as_deref());
    }
    if initials.is_some() && current.and_then(|i| i.initials()) != initials {
        next.set_initials(initials.as_deref());
    }
    if date.is_some() && current.and_then(|i| i.date()) != date {
        next.set_date(date.as_deref());
    }
    for (i, (key, local)) in [("svg:x", "x"), ("svg:y", "y")].into_iter().enumerate() {
        if let Some(v) = &values.geometry[i]
            && current
                .and_then(|i| i.coordinate(local))
                .and_then(|s| crate::value::Length::parse(s).ok())
                != crate::value::Length::parse(v).ok()
        {
            next.set_attribute(key, v).map_err(super::core_error)?;
        }
    }
    let change = (!next.children().is_empty() || !next.attributes().is_empty()).then(|| {
        litchi_odp::scene::Change::WriteComment {
            page: node.slide_position().unwrap_or_default(),
            index: current.map(|info| info.index),
            annotation: Box::new(next),
        }
    });
    Ok(change)
}
