//! The fonts that an edit adds to a presentation. Text names its typeface by
//! a position in the font list of the document.

use super::{Ppt, Result, unsupported_target};
use litchi_ppt::package::edit;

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
            None => {
                let new = self.0.iter().position(|other| same(other));
                base.fonts.len()
                    + new.unwrap_or_else(|| {
                        self.0.push(name.to_owned());
                        self.0.len() - 1
                    })
            },
        };
        u16::try_from(index).map_err(|_| unsupported_target("the font list is too long"))
    }

    pub(super) fn len(&self) -> usize {
        self.0.len()
    }

    /// Add the typefaces before the text that uses them.
    pub(super) fn stage(&self, edit: &mut edit::Edit) -> std::result::Result<(), edit::Error> {
        for name in &self.0 {
            edit.add_font(name)?;
        }
        Ok(())
    }
}
