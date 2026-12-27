//! Consecutive appends to the end of the body share one native splice and
//! patch: paragraphs, and runs added to the paragraph appended last.

use litchi_core::Position;
use litchi_core::selector::{Path, Predicate};
use litchi_docx::document::{NewParagraph, NewRun, ParagraphAppends};

use super::structure::{paragraph_path, run_path, simple_paragraph, simple_run};
use super::write::{Commit, WorkEdit};
use super::{Docx, DocxOwner};
pub(crate) mod cell;
use crate::{NewNode, PathArg, Placement, Result};

pub(crate) struct Run {
    pub(crate) first: usize,
    base: Docx,
    edit: Native,
    /// The paragraph appended last, which takes further runs.
    last: Option<Position>,
    /// Formatted content was staged without publishing each item, so later
    /// items of a source-backed run follow the same route.
    direct: bool,
}

/// An addition that can join an append run, converted to native content.
pub(crate) enum Item {
    Plain(NewParagraph),
    Formatted(NewParagraph),
    Run(NewRun),
}

/// Leave a value near the size the block reader checks to an edit of its
/// own, so that a refusal names its item.
const MAX_VALUE: usize = 32 * 1024;

impl Item {
    /// `None` leaves the addition, and any error in it, to the ordinary
    /// writer. `last` is the paragraph the pending run appended last.
    pub(crate) fn parse(
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        command: bool,
        last: Option<Position>,
    ) -> Option<Self> {
        if Run::accepts(parent, node, command) {
            return simple_paragraph(node.props()).map(Self::Plain);
        }
        let named = |a: &str, b: &str| {
            node.kind_name().eq_ignore_ascii_case(a) || node.kind_name().eq_ignore_ascii_case(b)
        };
        if !parent.path().is_absolute() || !matches!(node.placement(), None | Some(Placement::End))
        {
            return None;
        }
        let run = match parent.path().steps() {
            [body] if body.name() == "body" && body.predicates().is_empty() => false,
            [body, paragraph]
                if body.name() == "body"
                    && body.predicates().is_empty()
                    && paragraph.name() == "p"
                    && matches!(paragraph.predicates(), [Predicate::Index(at)] if Some(*at) == last) =>
            {
                true
            },
            _ => return None,
        };
        let admitted = node.props().iter().all(|(key, value)| {
            value.as_text().is_none_or(|text| {
                text.len() <= MAX_VALUE
                    && !litchi_ooxml_common::mce::mentions_namespace(text.as_bytes())
                    && !(command
                        && !run
                        && key.eq_ignore_ascii_case("text")
                        && text.contains(['\r', '\n', '\u{b}']))
            })
        });
        if !admitted {
            None
        } else if run {
            named("r", "run")
                .then(|| simple_run(node.props()))
                .flatten()
                .map(Self::Run)
        } else {
            named("p", "paragraph")
                .then(|| simple_paragraph(node.props()))
                .flatten()
                .map(Self::Formatted)
        }
    }

    pub(crate) const fn starts_run(&self) -> bool {
        !matches!(self, Self::Run(_))
    }
}

enum Native {
    Eager(Box<ParagraphAppends>),
    Source(Box<ParagraphAppends<litchi_docx::source_backed::Package>>),
}

impl Run {
    pub(crate) fn accepts(parent: &PathArg<'_>, node: &NewNode<'_>, command: bool) -> bool {
        parent.path().is_absolute()
            && matches!(parent.path().steps(), [body] if body.name() == "body" && body.predicates().is_empty())
            && (node.kind_name().eq_ignore_ascii_case("p")
                || node.kind_name().eq_ignore_ascii_case("paragraph"))
            && matches!(node.placement(), None | Some(Placement::End))
            && node.props().iter().all(|(key, value)| {
                key.eq_ignore_ascii_case("text")
                    && value.as_text().is_some_and(|text| {
                        !(litchi_ooxml_common::mce::mentions_namespace(text.as_bytes())
                            || command && text.contains(['\r', '\n', '\u{b}']))
                    })
            })
    }

    pub(crate) fn new(base: &Docx, budget: usize, first: usize) -> Result<Option<Self>> {
        base.owner().finish((|| {
            let Some(work) = body_edit(base, budget, true)? else {
                return Ok(None);
            };
            let edit = match work {
                WorkEdit::Eager(edit) => Native::Eager(Box::new(edit.append_paragraphs()?)),
                WorkEdit::Source(edit) => Native::Source(Box::new(edit.append_paragraphs()?)),
            };
            Ok(Some(Self {
                base: base.clone(),
                edit,
                first,
                last: None,
                direct: false,
            }))
        })())
    }

    pub(crate) fn last(&self) -> Option<Position> {
        self.last
    }

    pub(crate) fn push(&mut self, item: &Item, index: usize) -> Result<Option<Path<'static>>> {
        self.base.owner().finish((|| {
            let eager = matches!(self.edit, Native::Eager(_));
            let mut direct = self.direct || !matches!(item, Item::Plain(_));
            let checked = eager || self.direct;
            let mut indexed = None;
            if let (Item::Plain(paragraph), Native::Source(edit)) = (item, &mut self.edit)
                && !direct
            {
                indexed = edit
                    .try_push_indexed(self.base.cached_body(), paragraph)
                    .transpose();
                if indexed.is_none() && self.last.is_some() {
                    return Ok(None);
                }
                direct = indexed.is_none();
            }
            // Grouped content is checked against the default package limits.
            if direct && self.base.ooxml_read_limits() != litchi_opc::SourceLimits::default() {
                return Ok(None);
            }
            let result = match (item, &mut self.edit) {
                _ if indexed.is_some() => indexed.transpose(),
                (Item::Plain(paragraph) | Item::Formatted(paragraph), Native::Eager(edit)) => {
                    edit.try_push(paragraph)
                },
                (Item::Plain(paragraph) | Item::Formatted(paragraph), Native::Source(edit)) => {
                    edit.try_push(paragraph)
                },
                (Item::Run(run), Native::Eager(edit)) => edit.try_push_run(run),
                (Item::Run(run), Native::Source(edit)) => edit.try_push_run(run),
            };
            match result {
                Ok(Some(position)) => {
                    // The indexed route checks the policy of every item.
                    if (eager && index == self.first) || (direct && !checked) {
                        check_changed_policy(&self.base)?;
                    }
                    self.direct = direct;
                    Ok(Some(match (item, self.last) {
                        (Item::Run(_), Some(paragraph)) => run_path(paragraph, position),
                        _ => {
                            // The native tail counts every w:p, including display math.
                            let position = match self.last {
                                Some(last) => Position::new(last.get() + 1),
                                None => super::story::body_paragraph(
                                    &self.base,
                                    litchi_docx::document::BodyAnchor::End,
                                )?,
                            };
                            self.last = Some(position);
                            paragraph_path(position)
                        },
                    }))
                },
                Ok(None) => Ok(None),
                Err(litchi_docx::document::Error::Limit {
                    kind:
                        litchi_docx::document::LimitKind::Operations
                        | litchi_docx::document::LimitKind::ReplacementTextBytes,
                    ..
                }) if index > self.first => Ok(None),
                Err(error) => Err(error.into()),
            }
        })())
    }

    pub(crate) fn commit(self) -> Result<(Docx, Commit)> {
        let result = (|| {
            let edit = match self.edit {
                Native::Eager(edit) => WorkEdit::Eager(Box::new(edit.finish()?)),
                Native::Source(edit) => WorkEdit::Source(Box::new(edit.finish()?)),
            };
            edit.commit(&self.base)
        })();
        let commit = self.base.owner().finish(result)?;
        Ok((self.base, commit))
    }
}

pub(super) fn direct_body_edit(base: &Docx, budget: usize) -> Result<Option<WorkEdit>> {
    body_edit(base, budget, false)
}

/// Appends only need a proven body end. Reordering also needs the visible
/// and native paragraph positions to coincide.
fn body_edit(base: &Docx, budget: usize, appending: bool) -> Result<Option<WorkEdit>> {
    if base.signature() != crate::format::signature::Signature::Unsigned {
        return Ok(None);
    }
    let editor = base.edit_with_snapshot_budget(budget)?;
    let blocks = super::nav::load_body(base)?;
    let edit = WorkEdit::from(editor)?;
    if appending {
        return Ok(blocks.raw_positions_proven().then_some(edit));
    }
    let source = match &edit {
        WorkEdit::Eager(edit) => edit.source()?,
        WorkEdit::Source(edit) => edit.source()?,
    };
    Ok(blocks.has_direct_paragraph_layout(&source).then_some(edit))
}

pub(super) fn check_changed_policy(base: &Docx) -> Result<()> {
    match base.owner() {
        DocxOwner::Eager(package) => package.check_document_edit_policy()?,
        DocxOwner::Source(package) => package.check_document_edit_policy()?,
    }
    Ok(())
}

impl Docx {
    /// Repeated insertion before the same paragraph ordinal builds a prefix
    /// in reverse. Tracking the original paragraph, or naming a display
    /// equation whose ordinal does not shift, builds it in wire order.
    pub(crate) fn insert_before_group<'a>(
        &self,
        items: impl ExactSizeIterator<Item = Option<(PathArg<'a>, NewNode<'a>)>>,
        budget: usize,
    ) -> Option<(Commit, Vec<Path<'static>>)> {
        use super::structure::body_anchor;
        let mut anchor = None;
        let mut start = 0;
        let mut forward = true;
        let mut reverse = true;
        let mut paragraphs = Vec::with_capacity(items.len());
        let mut equation = None;
        for (i, item) in items.enumerate() {
            let (parent, node) = item?;
            if i == 0 {
                anchor = Some(body_anchor(self, node.placement(), false).ok()?);
                start = super::story::body_paragraph(self, anchor?).ok()?.get();
            }
            let Placement::Before(at) = node.placement()? else {
                return None;
            };
            let [body, target] = at.path().steps() else {
                return None;
            };
            let [Predicate::Index(pos)] = target.predicates() else {
                return None;
            };
            if !at.path().is_absolute() || body.name() != "body" || !body.predicates().is_empty() {
                return None;
            }
            match target.name() {
                "p" if equation.is_none() => {
                    reverse &= pos.get() == start;
                    forward &= pos.get() == start + i;
                },
                "equation" if i == 0 || equation == Some(*pos) => {
                    equation = Some(*pos);
                    reverse = false;
                },
                _ => return None,
            }
            if !forward && !reverse {
                return None;
            }
            let node = node.at(Placement::End);
            let (Item::Plain(p) | Item::Formatted(p)) = Item::parse(&parent, &node, true, None)?
            else {
                return None;
            };
            paragraphs.push(p);
        }
        let anchor = anchor?;
        if reverse {
            paragraphs.reverse();
        }
        if self.ooxml_read_limits() != litchi_opc::SourceLimits::default() {
            return None;
        }
        let edit = match body_edit(self, budget, true).ok()?? {
            WorkEdit::Eager(e) => WorkEdit::Eager(Box::new(
                e.try_insert_paragraphs(anchor, &paragraphs).ok()??,
            )),
            WorkEdit::Source(e) => WorkEdit::Source(Box::new(
                e.try_insert_paragraphs(anchor, &paragraphs).ok()??,
            )),
        };
        let commit = edit.commit(self).ok()?;
        let paths = (0..paragraphs.len())
            .map(|i| paragraph_path(Position::new(if reverse { start } else { start + i })))
            .collect();
        Some((commit, paths))
    }
}
