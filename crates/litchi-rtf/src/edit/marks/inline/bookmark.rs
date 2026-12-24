//! Point bookmarks: a start and an end destination without text in between.

use super::super::{check_name, escape};
use super::{Error, Expected, InlineObject, Package};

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

/// Bookmark names are unique in a document.
pub(super) fn admit(package: &Package, items: &[(usize, InlineObject)]) -> Result<(), Error> {
    let added = || {
        items
            .iter()
            .enumerate()
            .filter_map(|(i, (_, object))| match &object.expected {
                Expected::Bookmark(name) => Some((i, name.as_str())),
                _ => None,
            })
    };
    let mut names: Vec<_> = added().map(|(_, name)| name).collect();
    if names.is_empty() {
        return Ok(());
    }
    let held = package.model().bookmarks().bookmarks();
    names.extend(held.iter().map(|mark| mark.name.as_ref()));
    names.sort_unstable();
    for (i, name) in added() {
        let first = names.partition_point(|held| *held < name);
        if names.get(first + 1) == Some(&name) {
            return Err(
                Error::unsupported_source("another RTF bookmark already has this name")
                    .at_update(i),
            );
        }
    }
    Ok(())
}
