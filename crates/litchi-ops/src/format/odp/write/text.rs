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
    props: &crate::Props<'_>,
    limits: &super::SemanticLimits,
) -> Result<()> {
    let source = node
        .scene()
        .story(story)
        .ok_or_else(|| unsupported_target("this ODP element has no text story"))?;
    let paragraphs = source.paragraphs();
    // A retained run style can override a paragraph's character properties.
    let mut character = format.clone();
    character.align = None;
    character.attributes.retain(|(key, _)| !key.paragraph());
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
        let styled =
            only.is_none() && node.element() == super::Kind::Shape && !character.is_empty();
        let list = styled && paragraphs.iter().any(|p| p.level() > 0);
        let first = source.first_run_style();
        for i in 0..count {
            plan.changes.push(Change::SetTextProperties {
                story: story.clone(),
                paragraph: only.unwrap_or(i),
                run: None,
                properties: format.clone(),
            });
            let span = if list {
                paragraphs
                    .get(i)
                    .or_else(|| paragraphs.last())
                    .and_then(|p| p.runs().first())
                    .and_then(|r| r.style_name())
            } else {
                first
            };
            if styled && span.is_some() {
                plan.changes.push(Change::SetTextProperties {
                    story: story.clone(),
                    paragraph: i,
                    run: Some(0),
                    properties: character.clone(),
                });
            }
        }
        return Ok(());
    }
    if paragraphs.is_empty() && matches!(node.element(), super::Kind::Notes | super::Kind::Shape) {
        plan.cell_text.push(Change::InsertParagraph {
            story: story.clone(),
            index: 0,
            text: String::new(),
        });
        plan.changes.push(Change::SetTextProperties {
            story: story.clone(),
            paragraph: 0,
            run: None,
            properties: format.clone(),
        });
        return Ok(());
    }
    let styles = node.file().automatic_styles()?;
    let common = node.file().common_styles()?;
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
            let link = item.kind() == litchi_odp::scene::RunKind::Link;
            if link && !item.accepts_link_edit() {
                return Err(link_error(node, props, limits)?);
            }
            if link
                || styles.nested_override(common, item, &character)
                || overrides(&styles.resolve_run(common, item), &character)
            {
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

pub(super) fn add_run(
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &super::SemanticLimits,
) -> Result<(super::WriteCommit, crate::path::Path<'static>)> {
    use super::{Item, Kind, Placement, Position};
    use crate::{Code, Error};
    let file = parent.file();
    let error = |code, message: &'static str| {
        Error::new(code, message).with_format(litchi_core::FileFormat::Odp)
    };
    let Item::Paragraph(story, paragraph) = parent.item() else {
        return Err(error(Code::UnsupportedType, "runs go into a paragraph"));
    };
    let values = super::admit(file, None, Kind::Run, node.props(), limits)?;
    let count = parent
        .scene()
        .story(story)
        .and_then(|s| s.paragraphs().get(*paragraph))
        .ok_or_else(|| error(Code::PathNotFound, "the paragraph is gone"))?
        .runs()
        .len();
    let index = match node.placement() {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(at)) => at.get().min(count),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let sibling = crate::path::resolve::get(&super::Nav::new(file), path)?;
            match sibling.item() {
                Item::Run(s, p, r) if s == story && p == paragraph => {
                    r + usize::from(matches!(node.placement(), Some(Placement::After(_))))
                },
                _ => {
                    return Err(error(
                        Code::InvalidArgument,
                        "a run goes beside a run of the same paragraph",
                    ));
                },
            }
        },
        Some(Placement::Into(..)) => {
            return Err(error(
                Code::UnsupportedCapability,
                "a run is placed at the start, the end, a position or beside a sibling",
            ));
        },
    };
    let insert = Change::InsertRun {
        story: story.clone(),
        paragraph: *paragraph,
        index,
        text: values.text.unwrap_or_default(),
    };
    let style = (!values.format.is_empty()).then(|| Change::SetTextProperties {
        story: story.clone(),
        paragraph: *paragraph,
        run: Some(index),
        properties: values.format,
    });
    let commit = super::commit_scene(file, &[insert], style.as_slice(), limits)?;
    let mut steps = parent.steps().to_vec();
    steps.push(crate::node::PathStep::at("run", Position::new(index)));
    Ok((commit, super::owned_path(&steps)))
}

pub(super) fn add_notes(
    parent: &Node<'_>,
    page: usize,
    node: &crate::NewNode<'_>,
    limits: &super::SemanticLimits,
) -> Result<(super::WriteCommit, crate::path::Path<'static>)> {
    use super::{Item, Kind, Placement};
    use litchi_odp::scene::{ObjectRef, Scope};
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(unsupported_target("notes take no placement"));
    }
    let child = parent.child(Item::Notes(page), "notes", None);
    let file = parent.file();
    let commit = if child.own_story().is_some() {
        let plan = super::plan_set(std::slice::from_ref(&child), node.props(), limits, false)?;
        super::commit_scene(file, &plan.cell_text, &plan.changes, limits)?
    } else {
        let values = super::admit(file, None, Kind::Notes, node.props(), limits)?;
        let text = values.text.filter(|t| !t.is_empty()).ok_or_else(|| {
            crate::Error::new(
                crate::Code::PathNotFound,
                "the slide has no notes, and empty ones are not added; give their `text`",
            )
            .with_format(litchi_core::FileFormat::Odp)
        })?;
        let mut format = Vec::new();
        if !values.format.is_empty() {
            let position = parent
                .scene()
                .page(page)
                .and_then(|p| p.notes())
                .map_or(0, |n| n.objects().len());
            let mut object = ObjectRef::new(page, position);
            object.scope = Scope::Notes;
            let count = text.split('\n').count();
            super::bound(
                super::LimitKind::ExpandedTargets,
                count,
                limits.max_expanded_targets(),
            )?;
            for paragraph in 0..count {
                format.push(Change::SetTextProperties {
                    story: StoryRef::object(object.clone()),
                    paragraph,
                    run: None,
                    properties: values.format.clone(),
                });
            }
        }
        super::commit_scene(file, &[Change::InsertNotes { page, text }], &format, limits)?
    };
    Ok((commit, super::owned_path(child.steps())))
}

// Isolate the original character assignment for warning mode.
#[cold]
fn link_error(
    node: &Node<'_>,
    props: &crate::Props<'_>,
    limits: &super::SemanticLimits,
) -> Result<crate::Error> {
    let file = node.file();
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("text") {
            continue;
        }
        let mut single = crate::Props::new();
        single.push(key.reborrow(), value.reborrow());
        let one = super::admit(file, Some(node), node.element(), &single, limits)?;
        let mut format = one.format;
        format.align = None;
        format.attributes.retain(|(key, _)| !key.paragraph());
        if !format.is_empty() {
            return Ok(super::protected_link(key.as_str()));
        }
    }
    Ok(unsupported_target(
        "this hyperlink contains unsupported inline content",
    ))
}

/// Rich replacements depend on the original run boundaries. An assignment
/// after one of them must resolve against the published paragraph.
pub(super) fn inline(
    node: &Node<'_>,
    values: &mut super::Values,
    plan: &mut Plan,
    props: &crate::Props<'_>,
    limits: &super::SemanticLimits,
) -> Result<()> {
    use super::{Item, Kind};
    let Some(text) = &values.text else {
        return Ok(());
    };
    let (story, only) = match node.item() {
        Item::Paragraph(s, i) => (s.clone(), Some(*i)),
        Item::Object(_, Kind::Shape) | Item::Notes(_) | Item::Cell(..) => {
            let Some(s) = node.own_story() else {
                return Ok(());
            };
            (s, None)
        },
        _ => return Ok(()),
    };
    let Some(source) = node.scene().story(&story) else {
        return Ok(());
    };
    let blocked = || {
        let key = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case("text"))
            .map_or("text", |(key, _)| key.as_str());
        crate::Error::new(crate::Code::UnsupportedProperty,"This ODP selection contains an embedded object or unrecognized inline element. Edit its surrounding runs.").with_format(litchi_core::FileFormat::Odp).with_property_wire(key)
    };
    if only.is_none() && !source.paragraphs_only() && source.text() != *text {
        return Err(blocked());
    }
    let paragraphs = source.paragraphs();
    let selected = only.map_or(paragraphs, |i| &paragraphs[i..=i]);
    if !selected.iter().any(|p| p.rich_text()) {
        return Ok(());
    }
    plan.style_read = Some((story.clone(), only));
    let lines = if only.is_some() {
        vec![text.as_str()]
    } else {
        source.replacement_lines(text)
    };
    let mut same = lines.len() == selected.len();
    for (i, p) in selected.iter().enumerate() {
        let new = lines.get(i).copied();
        if Some(p.text()) == new {
            continue;
        }
        same = false;
        if p.rich_text() && !p.check_inline(new, &mut plan.removals) {
            return Err(blocked());
        }
        if !values.format.is_empty()
            && p.runs()
                .iter()
                .any(|r| r.kind() == litchi_odp::scene::RunKind::Link && !r.accepts_link_edit())
        {
            return Err(link_error(node, props, limits)?);
        }
    }
    if same {
        return Ok(());
    }
    super::bound(
        super::LimitKind::ExpandedTargets,
        lines.len(),
        limits.max_expanded_targets(),
    )?;
    let change = Change::ReplaceInline {
        story: story.clone(),
        paragraph: only,
        text: values.text.take().expect("text assignment"),
        matches: Vec::new(),
    };
    if values.format.is_empty() {
        plan.changes.push(change);
    } else {
        plan.cell_text.push(change);
        plan.changes.push(Change::FormatInline {
            story,
            paragraph: only,
            properties: std::mem::take(&mut values.format),
        });
    }
    Ok(())
}
