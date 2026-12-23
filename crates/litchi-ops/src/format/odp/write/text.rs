//! Plan paragraph and run updates for a text formatting shortcut.
use super::{Node, Plan, unsupported_target};
use crate::Result;
use litchi_odp::scene::{Change, StoryRef, TextPropertyUpdate};

/// Character formatting of a whole story (a shape, table cell or notes):
/// every paragraph takes it through its paragraph style, and every run
/// whose own style chain sets a different value takes it too, so each run
/// reads the new value.
pub(super) fn format_story(
    node: &Node<'_>,
    story: &StoryRef,
    only: Option<usize>,
    format: &TextPropertyUpdate,
    plan: &mut Plan,
) -> Result<()> {
    let paragraphs = node
        .scene()
        .story(story)
        .ok_or_else(|| unsupported_target("this ODP element has no text story"))?
        .paragraphs();
    // Replacing text discards spans. Apply the style to the resulting
    // paragraphs, whose number can differ from the source.
    let replacement = match plan.changes.last() {
        Some(Change::SetStoryText { story: owner, text }) if owner == story && only.is_none() => {
            Some(text)
        },
        Some(Change::SetParagraphText {
            story: owner,
            paragraph,
            text,
        }) if owner == story && only == Some(*paragraph) => Some(text),
        _ => None,
    };
    if let Some(text) = replacement
        && node.text_member()?.as_deref() != Some(text)
    {
        let count = if only.is_some() {
            1
        } else {
            text.split('\n').count()
        };
        for i in 0..count {
            plan.changes.push(Change::SetTextProperties {
                story: story.clone(),
                paragraph: only.unwrap_or(i),
                run: None,
                properties: format.clone(),
            });
        }
        return Ok(());
    }
    let styles = node.file().automatic_styles()?;
    let common = node.file().common_styles()?;
    if paragraphs.is_empty() && node.element() == super::Kind::Shape {
        return Err(unsupported_target(
            "the ODP text story has no paragraphs to format",
        ));
    }
    let mut character = format.clone();
    character.align = None;
    character.attributes.retain(|(key, _)| !key.paragraph());
    let (start, count) = only.map_or((0, paragraphs.len()), |i| (i, 1));
    for (index, paragraph) in paragraphs.iter().enumerate().skip(start).take(count) {
        plan.changes.push(Change::SetTextProperties {
            story: story.clone(),
            paragraph: index,
            run: None,
            properties: format.clone(),
        });
        if character.is_empty() {
            continue;
        }
        for (run, item) in paragraph.runs().iter().enumerate() {
            if styles.nested_override(common, item, &character) {
                return Err(unsupported_target(
                    "the ODP paragraph contains nested text styles",
                ));
            }
            if overrides(&styles.resolve_run(common, item), &character) {
                plan.changes.push(Change::SetTextProperties {
                    story: story.clone(),
                    paragraph: index,
                    run: Some(run),
                    properties: character.clone(),
                });
            }
        }
    }
    Ok(())
}

/// Whether a run's own properties set a value `format` changes.
fn overrides(own: &litchi_odp::scene::TextProperties, format: &TextPropertyUpdate) -> bool {
    let differs =
        |set: Option<bool>, held: Option<bool>| set.zip(held).is_some_and(|(a, b)| a != b);
    own.overrides_scripts(format)
        || format.attributes.iter().any(|(key, _)| own.specifies(*key))
        || differs(format.bold, own.bold())
        || differs(format.italic, own.italic())
        || differs(format.underline, own.underline())
        || format
            .strike
            .zip(own.strike())
            .is_some_and(|(new, old)| new != old)
        || format.size.zip(own.size()).is_some_and(|(set, held)| {
            litchi_odf_common::value::LengthOrPercent::Length(set) != held
        })
        || format
            .color
            .zip(own.color())
            .is_some_and(|(set, held)| set != held)
        || format
            .font
            .as_deref()
            .zip(own.font())
            .is_some_and(|(set, held)| set != held)
}
