//! The fonts that an edit adds to a presentation. Text names its typeface by
//! a position in the font list of the document.

use super::{Ppt, Result, elements::invalid, unsupported_target};
use litchi_ppt::package::edit;

/// The most typefaces that a presentation can list.
pub(crate) const MAX: usize = 129;

/// Whether a presentation can list a typeface of this name. The names of
/// theme fonts, such as `+mn-lt`, only have a meaning in PPTX files.
pub(crate) fn valid(name: &str) -> bool {
    !name.is_empty()
        && name.trim() == name
        && name.encode_utf16().count() < 32
        && !name.contains(char::is_control)
        && !name.starts_with("+mn-")
        && !name.starts_with("+mj-")
}

/// The typefaces of an edit that the presentation does not have yet.
#[derive(Default)]
pub(super) struct NewFonts(Vec<String>);

impl NewFonts {
    /// The position of a typeface, which is new if the presentation and the
    /// edit do not have it.
    pub(super) fn index(&mut self, file: &Ppt, name: &str) -> Result<u16> {
        let base = file.reader()?.base_fonts()?.ok_or_else(|| {
            unsupported_target("the presentation has no font list to add a typeface to")
        })?;
        let same = |other: &str| other.eq_ignore_ascii_case(name);
        let index = match base.fonts.iter().position(|font| same(&font.name)) {
            Some(index) => index,
            None if !valid(name) => {
                return Err(invalid(
                    "a PPT typeface name has 1 to 31 characters, no space at either end, and is \
                     not a theme font such as +mn-lt",
                ));
            },
            None => {
                let new = self.0.iter().position(|other| same(other));
                base.fonts.len()
                    + new.unwrap_or_else(|| {
                        self.0.push(name.to_owned());
                        self.0.len() - 1
                    })
            },
        };
        if index >= MAX {
            return Err(unsupported_target(
                "the presentation already has the most typefaces that a PPT file can list",
            ));
        }
        u16::try_from(index).map_err(|_| unsupported_target("the font list is too long"))
    }

    /// How many typefaces are new.
    pub(super) fn len(&self) -> usize {
        self.0.len()
    }

    /// Add the typefaces before the text that uses them.
    pub(super) fn stage(&self, edit: &mut edit::Edit) -> std::result::Result<(), edit::Error> {
        if self.0.is_empty() {
            return Ok(());
        }
        let names: Vec<_> = self.0.iter().map(String::as_str).collect();
        edit.add_fonts(&names).map(drop)
    }
}
