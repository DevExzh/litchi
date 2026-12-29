//! Point bookmarks and bookmarked plain text.

mod relocate;
use super::super::{check_name, escape};
use super::{Error, Expected, InlineObject, InlinePlace, Package};
use std::collections::HashSet;

impl InlineObject {
    /// Whether replaying a run as a plain bookmark label keeps its formatting.
    #[must_use]
    pub fn plain_bookmark_run(run: crate::text::Run<'_>) -> bool {
        // The blank replay target has no named font. Slot zero in the
        // source can nevertheless have an explicit name or RGB colour.
        let format = run.format();
        format.raw() == &crate::types::Formatting::default()
            && format.font().is_none()
            && format.foreground_color().is_none()
    }

    /// Whether an RTF bookmark name can be written, including hidden names.
    #[must_use]
    pub fn valid_bookmark_name(name: &str) -> bool {
        check_name(name).is_ok()
    }

    /// Create a bookmark that marks a position.
    ///
    /// # Errors
    /// Refuses an empty or overlong name, braces, backslashes and controls.
    pub fn bookmark(name: String) -> Result<Self, Error> {
        Self::bookmark_with_text(name, String::new())
    }

    /// Create a bookmark enclosing a new plain run in the same paragraph.
    ///
    /// # Errors
    /// Refuses invalid names and control characters other than tabs in the text.
    pub fn bookmark_with_text(name: String, content: String) -> Result<Self, Error> {
        check_name(&name)?;
        if content.chars().any(|c| c.is_control() && c != '\t') {
            return Err(Error::unsupported_source(
                "a bookmark label must be plain text",
            ));
        }
        // The skip count belongs to the destination, whatever the text around
        // it sets.
        let scope = if name.is_ascii() { "" } else { r"\uc1" };
        let text = escape(&name);
        let mut bytes = format!(r"{{\*\bkmkstart{scope} {text}}}");
        if !content.is_empty() {
            bytes.push_str(r"{\plain\uc1 ");
            bytes.push_str(&escape(&content));
            bytes.push('}');
        }
        bytes.push_str(&format!(r"{{\*\bkmkend{scope} {text}}}"));
        Ok(Self::new(
            bytes.into_bytes(),
            Expected::Bookmark(name, content),
        ))
    }
}

/// Refuse a new bookmark whose name the package or an earlier item has.
pub(super) fn admit(
    places: &super::InlinePlaces,
    items: &[(InlinePlace, InlineObject)],
) -> Result<(), Error> {
    let mut names = None;
    for (i, (_, object)) in items.iter().enumerate() {
        let Expected::Bookmark(name, _) = &object.expected else {
            continue;
        };
        let names = match &mut names {
            Some(held) => held,
            None => names.insert(
                places
                    .bookmark_names()
                    .map_err(|e| e.at_update(i))?
                    .collect::<HashSet<_>>(),
            ),
        };
        if !names.insert(name.as_str()) {
            return Err(Error::DuplicateBookmark.at_update(i));
        }
    }
    Ok(())
}

impl super::Commit {
    /// Append point bookmarks at paragraph ends in source order in the same undo step.
    ///
    /// # Errors
    /// Refuses duplicate names, missing paragraphs, out-of-order destinations and edit limits.
    pub fn append_bookmarks(
        self,
        marks: Vec<(usize, String)>,
        options: crate::edit::EditOptions,
    ) -> Result<Self, Error> {
        if marks.is_empty() {
            return Ok(self);
        }
        let edit = self.snapshot.edit_with_options(options);
        let count = self
            .diagnostics
            .operation_count()
            .saturating_add(marks.len());
        let places = super::InlinePlaces::new(&self.snapshot)?;
        let mut items = Vec::with_capacity(marks.len());
        for (p, name) in marks {
            let place = places
                .end(p)
                .ok_or(Error::DestinationOutOfRange("paragraph"))?;
            items.push((place, InlineObject::bookmark(name)?));
        }
        let next = edit.commit_inline(super::InlineChange::Insert(&places, items))?;
        Ok(Self::new(
            self.patch.before,
            next.into_package(),
            count,
            Vec::new(),
        ))
    }
}

/// New bookmark labels occupy whole runs. Compare the original formatting
/// on the portions between labels, independently of their Unicode spelling.
pub(super) fn compare_runs(
    old: &Package,
    new: &Package,
    items: &[(InlinePlace, InlineObject)],
) -> Result<(), usize> {
    if !items.iter().any(
        |(_, object)| matches!(&object.expected,Expected::Bookmark(_,text) if !text.is_empty()),
    ) {
        return super::compare_source_runs(old, new);
    }
    let mut shift = 0;
    let mut inserted = items
        .iter()
        .filter_map(|(place, object)| {
            let start = place.position + shift;
            shift += object.expected.inserted().len();
            matches!(&object.expected,Expected::Bookmark(_,text) if !text.is_empty())
                .then_some(start..place.position + shift)
        })
        .peekable();
    let mut before = old.body().runs().enumerate();
    let mut index = 0;
    for p in new.body().paragraphs() {
        let mut at = p.text_range().start;
        for inline in p.inlines() {
            use crate::text::{Break, Inline};
            match inline {
                Inline::Text(run) => {
                    let start = at;
                    at += run.text().len();
                    if let Some(r) = inserted.peek()
                        && r.contains(&start)
                    {
                        if at > r.end {
                            return Err(index);
                        }
                        if at == r.end {
                            inserted.next();
                        }
                    } else {
                        let (i, previous) = before.next().ok_or(index)?;
                        if !previous.same_format(run) || previous.text() != run.text() {
                            return Err(i);
                        }
                        index = i + 1;
                    }
                },
                Inline::Break(kind) => at += usize::from(kind == Break::Line),
            }
        }
    }
    if before.next().is_some() || inserted.next().is_some() {
        return Err(index);
    }
    Ok(())
}
