//! Point bookmarks: a start and an end destination without text in between.

use super::super::{check_name, escape};
use super::{Error, Expected, InlineObject};

impl InlineObject {
    /// Create a bookmark that marks a position. The caller sees to it that
    /// the name is not in use.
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
