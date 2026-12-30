//! DOC comment commands. References are numbered in document order.
use super::super::{
    marks_write::{boolean, int, invalid},
    node::{Item, Story},
    spec::{COMMENT_PROPS, Kind},
    tracked,
};
use super::{Node, WriteCommit, limit, story_text, unsupported_property};
use crate::{
    Code, Error, NewNode, Props, Result,
    placement::Placement,
    transaction::{LimitKind, SemanticLimits},
};
use litchi_core::{
    Position,
    selector::{Path, Predicate, Step},
};
use litchi_doc::{CpRange, DateTime, Paragraph, body_text::CommentUpdate};

fn date(key: &str, text: &str) -> Result<DateTime> {
    let bad = || invalid("a DOC comment date must be an ISO date and time", key);
    let t = litchi_core::metadata::Timestamp::parse(text)
        .map_err(|_| bad())?
        .clock();
    if !(1900..=2411).contains(&t.year) || t.second != 0 || t.nanosecond != 0 {
        return Err(unsupported_property(
            key,
            "DOC comment dates have minute precision and years from 1900 to 2411",
        ));
    }
    DateTime::from_minute(
        t.year as u16,
        t.month as u8,
        t.day as u8,
        t.hour as u8,
        t.minute as u8,
    )
    .ok_or_else(bad)
}

#[derive(Default)]
struct Anchor {
    range: Option<bool>,
    run_start: Option<u32>,
    run_end: Option<u32>,
    paragraph: Option<u32>,
    start: Option<u32>,
    end: Option<u32>,
}

fn parse<'a>(
    props: &'a Props<'_>,
    add: bool,
    limits: &SemanticLimits,
) -> Result<(CommentUpdate<'a>, Anchor)> {
    limit(LimitKind::Operations, props.len(), limits.max_operations())?;
    let mut fields = CommentUpdate::default();
    let mut anchor = Anchor::default();
    let mut seen = [false; COMMENT_PROPS.len()];
    for (key, v) in props.iter() {
        let key = key.as_str();
        let i = COMMENT_PROPS
            .iter()
            .position(|p| {
                (if add { p.access.add } else { p.access.set }) && key.eq_ignore_ascii_case(p.name)
            })
            .ok_or_else(|| {
                unsupported_property(key, "this property cannot be written on a DOC comment")
            })?;
        if std::mem::replace(&mut seen[i], true) {
            return Err(invalid("a comment property can only be assigned once", key));
        }
        if i < 4 {
            let s = v
                .as_text()
                .ok_or_else(|| invalid("a DOC comment needs a text value", key))?;
            if s.chars()
                .any(|c| c.is_control() && !(i == 0 && matches!(c, '\n' | '\t')))
                || s.ends_with('\n')
            {
                return Err(invalid(
                    "use line feeds between comment paragraphs, without other control characters",
                    key,
                ));
            }
            match i {
                0 => fields.text = Some(s),
                1 if s.encode_utf16().count() > 55 => {
                    return Err(unsupported_property(
                        key,
                        "use at most 55 UTF-16 units for a DOC comment author",
                    ));
                },
                1 => fields.author = Some(s),
                2 if s.encode_utf16().count() > 9 => {
                    return Err(unsupported_property(
                        key,
                        "use at most nine UTF-16 units for DOC comment initials",
                    ));
                },
                2 => fields.initials = Some(s),
                _ => fields.date = Some(date(key, s)?),
            }
        } else if i == 5 {
            anchor.range = Some(boolean(v, key)?);
        } else {
            let n = u32::try_from(int(v, key)?)
                .map_err(|_| invalid("a comment position must be a nonnegative integer", key))?;
            match i {
                6 => anchor.run_start = Some(n),
                7 => anchor.run_end = Some(n),
                8 => anchor.paragraph = Some(n),
                9 => anchor.start = Some(n),
                _ => anchor.end = Some(n),
            }
        }
    }
    if add && fields.author.is_none() {
        return Err(
            Error::new(Code::MissingProperty, "a new DOC comment needs its author")
                .with_property_wire("author"),
        );
    }
    limit(
        LimitKind::StagedBytes,
        props
            .iter()
            .map(|(_, v)| v.as_text().map_or(0, str::len))
            .sum(),
        limits.max_staged_bytes(),
    )?;
    Ok((fields, anchor))
}

fn boundary(p: &Paragraph, offset: Option<u32>, run: Option<u32>, start: bool) -> Result<u32> {
    let span = p.content_cp_range().ok_or_else(|| {
        Error::new(
            Code::UnsupportedCapability,
            "the DOC paragraph has no range",
        )
    })?;
    if let Some(n) = offset {
        let key = if start { "start" } else { "end" };
        if run.is_some() {
            return Err(invalid("choose either a character or a run boundary", key));
        }
        let mut units = 0;
        for c in p.text()?.chars() {
            if units >= n {
                break;
            }
            units += c.len_utf16() as u32;
        }
        if n > span.len() || units != n {
            return Err(invalid(
                "the offset must be a UTF-16 character boundary in the paragraph",
                key,
            ));
        }
        return Ok(span.start() + n);
    }
    match run {
        Some(0) => Ok(span.start()),
        Some(n) => tracked::runs(p)
            .nth(n as usize - 1)
            .and_then(litchi_doc::Run::cp_range)
            .map(|r| r.end())
            .ok_or_else(|| {
                invalid(
                    "the run is outside the paragraph",
                    if start { "runStart" } else { "runEnd" },
                )
            }),
        None => Ok(if start { span.start() } else { span.end() }),
    }
}

impl Anchor {
    fn resolve(self, parent: &Node<'_>) -> Result<CpRange> {
        let bad = || {
            Error::new(
                Code::UnsupportedCapability,
                "add a DOC comment to a body paragraph or one of its direct runs",
            )
        };
        if parent.top_kind() != Some(Kind::Body) {
            return Err(bad());
        }
        let point = self.range == Some(false);
        if point && (self.start.is_some() || self.run_start.is_some()) {
            return Err(invalid("a point comment has no range start", "range"));
        }
        if let Some(span) = parent.run().and_then(litchi_doc::Run::cp_range) {
            if self
                .start
                .or(self.end)
                .or(self.run_start)
                .or(self.run_end)
                .or(self.paragraph)
                .is_some()
            {
                return Err(invalid(
                    "supply range boundaries on the paragraph that holds this run",
                    "range",
                ));
            }
            return if point {
                CpRange::new(span.end(), span.end()).ok_or_else(bad)
            } else {
                Ok(span)
            };
        }
        let first = parent.native_paragraph()?.ok_or_else(bad)?;
        let last = if let Some(n) = self.paragraph {
            let missing = || {
                invalid(
                    "endParagraph must name a body paragraph at or after the start",
                    "endParagraph",
                )
            };
            if parent
                .paragraph_position()
                .is_none_or(|i| n as usize <= i.get())
            {
                return Err(missing());
            }
            Some(
                parent
                    .doc
                    .reader()?
                    .body_paragraph(Position::new(n as usize - 1))?
                    .ok_or_else(missing)?,
            )
        } else {
            None
        };
        let end = boundary(
            last.as_ref().unwrap_or(first),
            self.end,
            self.run_end,
            false,
        )?;
        let start = if point {
            end
        } else {
            boundary(first, self.start, self.run_start, true)?
        };
        CpRange::new(start, end)
            .ok_or_else(|| invalid("a comment cannot end before it starts", "range"))
    }
}

pub(in crate::format::doc) fn add(
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "use the comment range to place its reference",
        ));
    }
    let props = node.props();
    let (fields, anchor) = parse(props, true, limits)?;
    let span = anchor.resolve(parent)?;
    let mut edit = parent.doc.native_edit(limits)?;
    use litchi_doc::body_text::{Error::Refused, Refusal};
    use litchi_doc::package::edit::Error::Body;
    let index = edit.insert_comment(span, fields).map_err(|e| {
        let message = match e {
            Body(Refused(Refusal::ComplexField)) =>
                "A DOC comment cannot start or end inside a field. Comment on the whole paragraph or select text outside the field.",
            Body(Refused(Refusal::AnchoredContent)) =>
                "A DOC comment cannot split a reply chain. End the range before the first comment mark or select the whole paragraph.",
            _ => return named(e, props),
        };
        Error::new(Code::UnsupportedCapability, message)
    })?;
    Ok((parent.doc.publish(edit, 1, limits)?, path(index)))
}

fn path(index: Position) -> Path<'static> {
    Path::from_steps([
        Step::new("comments"),
        Step::new("comment").with(Predicate::Index(index)),
    ])
}

impl super::Doc {
    /// A dump appends the comments in reference order. Each distinct
    /// paragraph still has its original offsets until its mark is added.
    pub(crate) fn comment_group(
        &self,
        items: &[crate::BatchItem<'_>],
        limits: &SemanticLimits,
        report: &mut crate::transaction::DocReport<'_>,
    ) -> Option<(Option<WriteCommit>, usize)> {
        self.check_source_for_write().ok()?;
        if self.parsed().has_tracked_changes() || self.parsed().comment_count() != 0 {
            return None;
        }
        let mut comments = Vec::new();
        let mut room = limits.max_staged_bytes();
        let mut last = None;
        for item in items {
            let Some((index, props)) = item.doc_comment() else {
                break;
            };
            if last.is_some_and(|i| i >= index.get()) {
                return None;
            }
            let (fields, anchor) = parse(props, true, limits).ok()?;
            if anchor.paragraph.is_some() || anchor.run_start.is_some() || anchor.run_end.is_some()
            {
                return None;
            }
            room = room.checked_sub(fields.text.map_or(0, str::len))?;
            self.slot(index).ok()?;
            let range = anchor.resolve(&Node::paragraph(self, index)).ok()?;
            comments.push((range, fields));
            last = Some(index.get());
        }
        let count = comments.len();
        if count < 2 {
            return None;
        }
        let mut edit = self.native_edit(limits).ok()?;
        edit.restore_comments(&comments).ok()?;
        let commit = self.publish(edit, count, limits).ok()?;
        for i in 0..count {
            report(true, Some(path(Position::new(i))), Vec::new());
        }
        Some((Some(commit), count))
    }
}

fn named(e: litchi_doc::package::edit::Error, props: &Props<'_>) -> Error {
    use litchi_doc::body_text::{Error as Body, Refusal};
    use litchi_doc::package::edit::Error::Body as Native;
    let (key, message) = match &e {
        Native(Body::Refused(Refusal::PositionDependency { fib_index: 36 })) => (
            "author",
            "the DOC comment owner table has no free entry; use an existing author",
        ),
        Native(Body::Refused(Refusal::PositionDependency { fib_index: 112 })) => (
            "date",
            "this DOC version cannot store comment dates; save in a newer Word format first",
        ),
        _ => {
            let names = || props.iter().map(|(key, _)| key.as_str());
            let key = names()
                .find(|k| k.eq_ignore_ascii_case("text"))
                .or_else(|| names().next())
                .unwrap_or("text");
            return story_text::placed(e, key);
        },
    };
    unsupported_property(
        story_text::key_of(props, |k| k.eq_ignore_ascii_case(key)),
        message,
    )
}

pub(in crate::format::doc) fn set(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (mut fields, _) = parse(props, false, limits)?;
    let Item::Story { story, .. } = node.item() else {
        return Err(Error::new(
            Code::InternalError,
            "the DOC comment has no story",
        ));
    };
    if let Story::Comment(comment) = story.as_ref() {
        if fields.text.is_some() && fields.text == node.text()?.as_deref() {
            fields.text = None;
        }
        if fields.date.is_some()
            && fields.date.map(super::super::objects::date)
                == comment
                    .extended_metadata
                    .and_then(|m| m.modified_at)
                    .map(super::super::objects::date)
        {
            fields.date = None;
        }
    }
    let mut edit = node.doc.native_edit(limits)?;
    let index = node
        .own_position()
        .ok_or_else(|| Error::new(Code::PathNotFound, "missing comment index"))?;
    edit.set_comment(index, fields)
        .map_err(|e| named(e, props))?;
    node.doc.publish(edit, props.len(), limits)
}

pub(in crate::format::doc) fn remove(
    node: &Node<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (which, count) = if node.element_kind() == Kind::Comments {
        (None, node.doc.reader()?.comment_count())
    } else {
        (
            Some(
                node.own_position()
                    .ok_or_else(|| Error::new(Code::PathNotFound, "missing comment index"))?,
            ),
            1,
        )
    };
    limit(
        LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    limit(LimitKind::Operations, count, limits.max_operations())?;
    let mut edit = node.doc.native_edit(limits)?;
    edit.remove_comment(which).map_err(|e| {
        use litchi_doc::body_text::{Error as Body, Refusal};
        if matches!(
            &e,
            litchi_doc::package::edit::Error::Body(Body::Refused(Refusal::TrackedText))
        ) {
            Error::new(
                Code::UnsupportedCapability,
                "review tracked changes in the DOC comment or its reference before removing it",
            )
        } else {
            e.into()
        }
    })?;
    node.doc.publish(edit, count, limits)
}
