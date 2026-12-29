//! Point bookmarks: a start and an end destination without text in between.

use super::super::{check_name, escape};
use super::{Error, Expected, InlineObject, InlinePlace, Package};
use std::collections::HashSet;

impl InlineObject {
    /// Create a bookmark that marks a position.
    ///
    /// # Errors
    /// Refuses an empty or overlong name, braces, backslashes and controls.
    pub fn bookmark(name: String) -> Result<Self, Error> {
        check_name(&name)?;
        // The skip count belongs to the destination, whatever the text around
        // it sets.
        let scope = if name.is_ascii() { "" } else { r"\uc1" };
        let text = escape(&name);
        let bytes = format!(r"{{\*\bkmkstart{scope} {text}}}{{\*\bkmkend{scope} {text}}}");
        Ok(Self::new(bytes.into_bytes(), Expected::Bookmark(name)))
    }
}

/// Refuse a new bookmark whose name the package or an earlier item has.
pub(super) fn admit(package: &Package, items: &[(InlinePlace, InlineObject)]) -> Result<(), Error> {
    let mut names = None;
    for (i, (_, object)) in items.iter().enumerate() {
        let Expected::Bookmark(name) = &object.expected else {
            continue;
        };
        let names = names.get_or_insert_with(|| {
            let held = package.model().bookmarks().bookmarks().iter();
            held.map(|mark| mark.name.as_ref()).collect::<HashSet<_>>()
        });
        if !names.insert(name.as_str()) {
            return Err(
                Error::unsupported_source("another RTF bookmark already has this name")
                    .at_update(i),
            );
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
        edit.ensure_operation_room_for(count)?;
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
