//! Supply a date format without hiding a new cell's row or column default.
use super::{Address, Cell, Result, Sheet, invalid};
use crate::LocalStyle;

impl Sheet<'_> {
    /// Apply an implicit date format, respecting a formatted row before its column.
    #[doc(hidden)]
    pub fn default_date_format(&mut self, at: Address, fallback: &str) -> Result<&mut Self> {
        let sheet = self
            .edit
            .base
            .sheet(self.position)?
            .ok_or_else(|| invalid("worksheet edit target disappeared"))?;
        if matches!(
            sheet.cell(at)?,
            crate::cell::View::Missing | crate::cell::View::Stored(Cell::Empty)
        ) {
            let style = if sheet.row(at.row())?.custom_format() {
                sheet.row_style(at.row())?
            } else {
                sheet.column_style(at.column())?
            };
            if let Some(LocalStyle::Shared(style)) = style {
                let format = style.format()?;
                if let Some(code) = format.number_format().code()
                    && !code.eq_ignore_ascii_case("General")
                {
                    return self.number_format(at, Some(code));
                }
            }
        }
        self.number_format(at, Some(fallback))
    }
}
