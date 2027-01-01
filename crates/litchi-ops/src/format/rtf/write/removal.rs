//! Direct removals against one RTF snapshot. Non-increasing indices
//! refer to survivors of prior deletions on the same axis.
//! Pictures instead resolve against the remaining pictures of a paragraph.

use litchi_core::selector::Path;
use litchi_rtf::edit::MAX_PICTURE_REMOVAL_OPERATIONS;

use super::{Commit, Rtf, coalesce, destination};
use crate::error::Result;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Axis {
    Picture,
    Ole,
    FormField,
    Note(bool),
    Comment,
    Paragraph,
}

/// Pending direct removals against one handle.
pub(crate) struct Removals {
    base: Rtf,
    axis: Axis,
    removed: Vec<usize>,
    remaining: usize,
    items: Vec<usize>,
    first_index: Option<usize>,
}

impl Removals {
    pub(crate) fn new(base: &Rtf) -> Self {
        Self {
            base: base.clone(),
            axis: Axis::Picture,
            removed: Vec::new(),
            remaining: 0,
            items: Vec::new(),
            first_index: None,
        }
    }

    /// The transaction index of the first staged command.
    pub(crate) const fn first_index(&self) -> Option<usize> {
        self.first_index
    }

    /// Whether the run already holds the most pictures one native removal
    /// accepts.
    pub(crate) fn is_full(&self) -> bool {
        self.axis == Axis::Picture && self.removed.len() >= MAX_PICTURE_REMOVAL_OPERATIONS
    }

    pub(crate) fn plan(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Option<(Axis, usize, usize)> {
        use super::destination::DirectPath;
        use coalesce::Target;
        let path = target.path()?;
        if path.raw
            || !matches!(
                path.origin(),
                crate::path::arg::Origin::Typed | crate::path::arg::Origin::Text(_)
            )
        {
            return None;
        }
        let doc = self.base.package();
        let next = match coalesce::direct_target(path.path()) {
            Some(Target::DestinationPath(DirectPath::Comment(i))) => Some((Axis::Comment, i)),
            Some(Target::DestinationPath(DirectPath::Note { footnotes, ordinal })) => {
                Some((Axis::Note(footnotes), ordinal))
            },
            Some(Target::Paragraph(i)) if !doc.list_overrides().is_empty() => {
                Some((Axis::Paragraph, i.get()))
            },
            _ => match path.path().steps() {
                [step] if path.path().is_absolute() && coalesce::name_is(step, "formfield") => {
                    Some((Axis::FormField, step.index()?.get()))
                },
                [step] if path.path().is_absolute() && coalesce::name_is(step, "ole") => {
                    Some((Axis::Ole, step.index()?.get()))
                },
                _ => None,
            },
        };
        if let Some((axis, i)) = next {
            if limits != &SemanticLimits::default() {
                return None;
            }
            if let Some(&last) = self.removed.last() {
                return (self.axis == axis && i <= last && i < self.remaining).then_some((
                    axis,
                    i,
                    self.remaining,
                ));
            }
            let count = match axis {
                Axis::Note(foot) => doc.notes().iter().filter(|n| n.is_footnote == foot).count(),
                Axis::Comment => doc.annotations().len(),
                Axis::FormField => doc.raw().form_fields().len(),
                Axis::Ole => doc.ole_count().ok()?,
                Axis::Paragraph
                    if doc.fields().is_empty()
                        && doc.tables().is_empty()
                        && doc.pictures().is_empty()
                        && doc.notes().is_empty()
                        && doc.annotations().is_empty()
                        && doc.raw().bookmarks().bookmarks().is_empty() =>
                {
                    doc.paragraph_count()
                },
                _ => return None,
            };
            return (i < count).then_some((axis, i, count));
        }
        if self.axis != Axis::Picture {
            return None;
        }
        let (paragraph, ordinal) = picture_path(path.path())?;
        let paragraph = self.base.0.package.body().paragraphs().nth(paragraph)?;
        crate::format::rtf::stories::pictures(
            &self.base,
            crate::format::rtf::stories::anchor_range(paragraph),
        )
        .filter(|index| !self.removed.contains(index))
        .nth(ordinal)
        .map(|i| (Axis::Picture, i, 0))
    }

    pub(crate) fn stage(&mut self, (axis, position, count): (Axis, usize, usize), index: usize) {
        self.axis = axis;
        self.remaining = count.saturating_sub(1);
        self.first_index.get_or_insert(index);
        self.removed.push(position);
        self.items.push(index);
    }

    pub(crate) fn commit(self, limits: &SemanticLimits) -> Result<(Rtf, Commit)> {
        use litchi_rtf::edit::{StoryId, StoryPlaces, StoryUpdate};
        self.base.admit_edit()?;
        let mut indices = self.removed;
        indices.reverse();
        // In ascending rank order each deletion occupies the first original
        // slot at or after its rank that is not already selected.
        if matches!(
            self.axis,
            Axis::Comment | Axis::Ole | Axis::FormField | Axis::Note(_)
        ) {
            let mut next = 0;
            for i in &mut indices {
                *i = (*i).max(next);
                next = *i + 1;
            }
        }
        let doc = self.base.package();
        let mut edit = super::native_edit(&self.base, limits)?;
        let native = match self.axis {
            Axis::FormField => {
                let forms: Vec<_> = indices.into_iter().map(|i| (i, None)).collect();
                edit.commit_forms(&forms)?
            },
            Axis::Ole => {
                edit.commit_inline(litchi_rtf::edit::InlineChange::RemoveObjects(&indices))?
            },
            Axis::Comment => edit.commit_comments(&indices, None)?,
            Axis::Note(foot) => {
                let places = StoryPlaces::new(doc)?;
                let mut selected = indices.iter().peekable();
                let mut updates = Vec::with_capacity(indices.len());
                for (ordinal, (i, _)) in doc
                    .notes()
                    .iter()
                    .enumerate()
                    .filter(|(_, n)| n.is_footnote == foot)
                    .enumerate()
                {
                    if selected.next_if(|&&n| n == ordinal).is_some() {
                        updates.push(StoryUpdate::Remove(StoryId::Note(i)));
                    }
                }
                edit.commit_stories(&places, &updates, None)?
            },
            Axis::Paragraph if indices.len() == 1 => {
                edit.remove_paragraph(litchi_core::Position::new(indices[0]))?;
                edit.commit()?
            },
            Axis::Paragraph => edit.commit_numbered_removals(&indices).map_err(|error| {
                let litchi_rtf::edit::Error::Update { index, source } = error else {
                    return crate::Error::from(error);
                };
                let error = crate::Error::from(*source);
                if let Some(&item) = self.items.iter().rev().nth(index) {
                    error.with_item(item)
                } else {
                    error
                }
            })?,
            Axis::Picture => {
                indices.sort_unstable();
                let commit = destination::remove_pictures(&self.base, &indices, limits)?;
                return Ok((self.base, commit));
            },
        };
        let commit = super::publish_format(&self.base, native, limits)?;
        Ok((self.base, commit))
    }
}

/// `(paragraph, picture)` of the exact path `/body/p[N]/picture[M]` (or
/// `image`, `img`), both zero-based.
pub(super) fn picture_path(path: &Path<'_>) -> Option<(usize, usize)> {
    let [body, paragraph, picture] = path.steps() else {
        return None;
    };
    if !path.is_absolute() || !coalesce::body_step(body) {
        return None;
    }
    let paragraph_named = ["p", "paragraph"]
        .iter()
        .any(|name| paragraph.name().eq_ignore_ascii_case(name));
    let picture_named = ["picture", "image", "img"]
        .iter()
        .any(|name| picture.name().eq_ignore_ascii_case(name));
    if !(paragraph_named && picture_named) {
        return None;
    }
    Some((paragraph.index()?.get(), picture.index()?.get()))
}
