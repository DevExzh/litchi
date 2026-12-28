//! New comments and their fields.
use super::super::spec;
use super::{
    Code, Coerced, LeafNew, LeafNode, Props, Result, Staged, coerce, paragraph, refusal, required,
    text_of, wrong,
};
use crate::node::Value;
use litchi_odt::body::{CommentUpdate, Kind as LeafKind, NewComment};

pub(in crate::format::odt) fn value(comment: LeafNode<'_>, index: usize) -> Option<Value<'_>> {
    match index {
        0 => comment.text().ok().map(Value::Text),
        1 => comment.author().map(Value::Text),
        2 => comment.date().map(Value::Text),
        3 => comment.initials().map(Value::Text),
        // OfficeCLI reports `done` on every comment.
        4 => Some(Value::Bool(comment.resolved())),
        5 => Some(Value::Int(comment.comment_id()?.into())),
        6 => Some(Value::Int(comment.parent_comment_id()?.into())),
        7 => Some(Value::Int(comment.comment_start_run()? as i64)),
        _ => None,
    }
}

#[cold]
pub(super) fn rebound(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "this ODT document gives namespace prefixes a second meaning",
    )
    .with_property_wire(name)
}

/// Keep the original annotation operations on documents with local aliases.
pub(super) fn original(props: &Props<'_>, adding: bool) -> Result<()> {
    for (key, _) in props {
        let name = key.as_str();
        if !name.eq_ignore_ascii_case("text")
            && !(adding && name.eq_ignore_ascii_case("author"))
            && (name.eq_ignore_ascii_case("resolved")
                || spec::COMMENT_PROPS
                    .iter()
                    .any(|p| p.name.eq_ignore_ascii_case(name)))
        {
            return Err(rebound(name));
        }
    }
    Ok(())
}

#[cold]
fn unsupported(name: &str) -> crate::Error {
    refusal(
        Code::UnsupportedProperty,
        "cannot apply this property to an ODT comment",
    )
    .with_property_wire(name)
}

/// The fields and placement one call assigns.
fn read(props: &Props<'_>, held: Option<LeafNode<'_>>) -> Result<(NewComment, Option<bool>)> {
    let mut new = NewComment::default();
    let mut range = None;
    let mut seen = 0u16;
    for (wire, input) in props {
        let name = wire.as_str();
        let canonical = if name.eq_ignore_ascii_case("resolved") {
            "done"
        } else {
            name
        };
        let (index, spec) = spec::COMMENT_PROPS
            .iter()
            .enumerate()
            .find(|(_, spec)| {
                spec.name.eq_ignore_ascii_case(canonical)
                    && if held.is_some() {
                        spec.access.set
                    } else {
                        spec.access.add
                    }
            })
            .ok_or_else(|| unsupported(name))?;
        if seen & (1 << index) != 0 {
            return Err(unsupported(name));
        }
        seen |= 1 << index;
        if matches!(index, 1 | 2)
            && let Some(current) = held.and_then(|node| value(node, index))
            && paragraph::equal(input, spec.ty, &current).map_err(|e| e.with_property_wire(name))?
        {
            continue;
        }
        let key = spec.name;
        let mut apply = || {
            let input = coerce(input, spec.ty, key)?;
            // A new comment ignores an empty field, as before.
            if held.is_none() && input.is_none() {
                return Ok(());
            }
            match (index, required(input, key)?) {
                (4, Coerced::Bool(done)) => new.fields.done = Some(done),
                (6, Coerced::Int(id)) => {
                    new.parent = Some(u32::try_from(id).map_err(|_| wrong(key))?)
                },
                (7 | 9 | 10, Coerced::Int(run)) => {
                    if run < i64::from(index == 10) || run > 1 << 20 {
                        return Err(wrong(key));
                    }
                    let slot = match index {
                        7 => &mut new.after_runs,
                        9 => &mut new.end_run,
                        _ => &mut new.end_paragraph,
                    };
                    *slot = Some(run as usize);
                },
                (8, Coerced::Bool(flag)) => range = Some(flag),
                (_, value) => {
                    let text = required(text_of(Some(value), key)?, key)?;
                    let slot = match index {
                        0 => {
                            new.text = text;
                            return Ok(());
                        },
                        1 => &mut new.fields.author,
                        2 => &mut new.fields.date,
                        3 => &mut new.fields.initials,
                        _ => return Err(wrong(key)),
                    };
                    if index > 1
                        && text.is_empty()
                        && !(index == 3
                            && held.is_some_and(|node| node.initials().as_deref() == Some("")))
                        || index == 2 && litchi_odf_common::value::parse_date_time(&text).is_err()
                    {
                        return Err(wrong(key));
                    }
                    *slot = Some(text);
                },
            }
            Ok(())
        };
        apply().map_err(|error: crate::Error| error.with_property_wire(name))?;
    }
    Ok((new, range))
}

pub(super) fn new(props: &Props<'_>) -> Result<LeafNew> {
    let (mut new, range) = read(props, None)?;
    let end = new.end_run.is_some() || new.end_paragraph.is_some();
    if range == Some(false) && end {
        return Err(named(
            props,
            if new.end_run.is_some() {
                "runEnd"
            } else {
                "endParagraph"
            },
        ));
    }
    new.range = range.unwrap_or(end || new.after_runs.is_some());
    Ok(LeafNew::Comment(Box::new(new)))
}

fn named(props: &Props<'_>, key: &str) -> crate::Error {
    let wire = props
        .iter()
        .find(|(k, _)| k.as_str().eq_ignore_ascii_case(key));
    unsupported(wire.map_or(key, |(k, _)| k.as_str()))
}

/// Resolve positions before staging any part of a range. A staged reply
/// may refer to a comment added earlier in the same edit.
pub(super) fn validate(
    parent: LeafNode<'_>,
    new: &NewComment,
    props: &Props<'_>,
    staged: bool,
) -> Result<()> {
    let body = parent.body();
    if !staged && new.parent.is_some_and(|id| body.comment(id).is_none()) {
        return Err(named(props, "parentId"));
    }
    if new
        .after_runs
        .is_some_and(|count| count > parent.comment_runs())
    {
        return Err(named(props, "runStart"));
    }
    let last = match new.end_paragraph {
        Some(n) => body
            .comment_paragraph(n)
            .filter(|p| {
                parent
                    .parent()
                    .is_some_and(|root| root.kind() == LeafKind::Body)
                    && p.id() >= parent.id()
            })
            .ok_or_else(|| named(props, "endParagraph"))?,
        None => parent,
    };
    if new.end_run.is_some_and(|end| {
        end > last.comment_runs()
            || last.id() == parent.id() && end < new.after_runs.unwrap_or_default()
    }) {
        return Err(named(props, "runEnd"));
    }
    Ok(())
}

/// Stage a set of the fields of `node`.
pub(super) fn set(node: LeafNode<'_>, props: &Props<'_>) -> Result<Staged> {
    let (mut new, _) = read(props, Some(node))?;
    if node.comment_fields_agree(&new.fields) {
        if new.fields.done == Some(node.resolved()) {
            new.fields.done = None;
        }
        if new.fields.initials.is_some()
            && node.initials().as_deref() == new.fields.initials.as_deref()
        {
            new.fields.initials = None;
        }
    }
    let mut staged = Staged {
        reads_paragraph: true,
        ..Staged::default()
    };
    if let Some((key, _)) = props
        .iter()
        .find(|(k, _)| k.as_str().eq_ignore_ascii_case("text"))
        && !node.text().is_ok_and(|text| text == new.text)
    {
        staged.comment_text = true;
        staged.wire_name = Some(key.as_str().into());
        staged.text = Some(new.text);
    }
    if !new.fields.is_empty() {
        staged.comment = Some(Box::new(new.fields));
    }
    Ok(staged)
}

pub(super) fn bytes(update: &CommentUpdate) -> usize {
    [&update.author, &update.date, &update.initials]
        .into_iter()
        .flatten()
        .map(String::len)
        .sum()
}
