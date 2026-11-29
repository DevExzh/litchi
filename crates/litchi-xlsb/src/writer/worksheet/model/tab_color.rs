//! The sheet tab colour of a builder worksheet.

use super::semantic::Worksheet;

impl Worksheet {
    /// Sets the sheet tab colour as RGB, or clears it with `None`.
    pub fn set_tab_color(&mut self, rgb: Option<[u8; 3]>) {
        self.tab_color = rgb;
    }

    /// The sheet tab colour as RGB, if set.
    #[must_use]
    pub const fn tab_color(&self) -> Option<[u8; 3]> {
        self.tab_color
    }
}
