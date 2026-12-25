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
