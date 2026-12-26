//! Workbook-wide flags, theme values and defined-name comments.

use super::{Edit, Error, Result, record_with_limits};
use crate::raw::{Limits, Records, kind};
use crate::workbook::Flags;
use litchi_drawingml::theme::direct;

impl Edit {
    /// Set the verifier of a worksheet's protection password
    /// ([`litchi_sheet::protection::verifier`]), or remove the password with
    /// 0. A verifier protects the sheet and replaces a stronger hash.
    ///
    /// # Errors
    /// Returns an error for a missing worksheet or a malformed stream.
    pub fn set_password(&mut self, sheet: usize, verifier: u16) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        let updated = super::edit_sheet(
            self.staged.blob(&uri)?,
            self.staged.raw_limits(),
            &super::Change::default(),
            None,
            [None; 2],
            Some(verifier),
        )?;
        self.staged.replace_worksheet(&uri, updated)?;
        Ok(())
    }

    /// Change the given privacy, display and protection flags of the
    /// workbook. Absent fields keep their stored value.
    pub fn set_workbook_flags(&mut self, flags: &Flags) -> Result<()> {
        let book = self.staged.opc().main_document_part()?;
        let uri = book.partname().clone();
        let updated = flags.write(book.blob(), self.staged.raw_limits())?;
        self.staged.replace_blob(&uri, updated)?;
        Ok(())
    }

    /// Set or remove the comment of the defined name at `ordinal`, its
    /// position among the workbook's name records.
    ///
    /// # Errors
    /// Refuses a missing name and a comment longer than 255 characters.
    pub fn set_name_comment(&mut self, ordinal: usize, comment: Option<&str>) -> Result<()> {
        let book = self.staged.opc().main_document_part()?;
        let uri = book.partname().clone();
        let limits = self.staged.raw_limits();
        let mut records = Records::new(book.blob(), limits);
        let mut left = ordinal;
        while let Some(record) = records.step() {
            let record = record?;
            if record.kind() != kind::NAME {
                continue;
            }
            if left > 0 {
                left -= 1;
                continue;
            }
            let payload = crate::named_ranges::with_comment(record.payload(), comment, limits)?;
            if payload == record.payload() {
                return Ok(());
            }
            let record_bytes = record_with_limits(kind::NAME, &payload, limits)?;
            let span = record.offset()..records.offset();
            let updated = crate::part_edit::splice(book.blob(), span, &record_bytes);
            self.staged.replace_blob(&uri, updated)?;
            return Ok(());
        }
        Err(Error::InvalidFormat("the defined name is missing"))
    }

    /// Change direct theme colours, in the order of
    /// [`direct::SLOTS`], and heading and body typefaces, in the order of
    /// [`direct::Fields::fonts`]. Everything else in the theme stays. Fonts
    /// that follow a changed typeface get its name, as Excel does.
    ///
    /// # Errors
    /// Refuses a workbook without a theme and a value that the theme does
    /// not state directly.
    pub fn set_theme_fields(
        &mut self,
        colors: &[Option<[u8; 3]>; 12],
        fonts: &[Option<String>; 4],
    ) -> Result<()> {
        let refuse = |reason| {
            Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "set_theme_fields",
                reason,
            )
        };
        let uri = crate::theme::direct::editable(self.staged.opc())?.ok_or_else(|| {
            refuse("editing theme properties requires an existing workbook theme")
        })?;
        let xml = self.staged.blob(&uri)?;
        let (_, updated) = direct::rewrite(xml, colors, fonts).map_err(|error| match error {
            direct::Error::Refused(reason) => refuse(reason),
            direct::Error::Theme(error) => error.into(),
            _ => refuse(direct::AMBIGUOUS),
        })?;
        let Some(updated) = updated else {
            return Ok(());
        };
        let before = direct::read(xml).fonts;
        let book = self.staged.opc().main_document_part()?;
        let main = book.partname().clone();
        let own = own_theme(book.blob(), self.staged.raw_limits())?;
        self.staged.replace_blob(&uri, updated)?;
        if let Some(own) = own {
            self.staged.replace_blob(&main, own)?;
        }
        if fonts.iter().any(Option::is_some)
            && let Some(uri) = crate::conditional_formatting::edit::styles_part(self.staged.opc())?
        {
            let styles = self.staged.blob(&uri)?;
            let limits = self.staged.raw_limits();
            let updated = crate::cell_values::rename_theme_fonts(styles, &before, fonts, limits)?;
            self.staged.replace_blob(&uri, updated)?;
        }
        Ok(())
    }
}

/// The workbook stream with a cleared version of the default theme in
/// `BrtWbProp` ([MS-XLSB] 2.4.868); `None` without that record. Excel shows
/// its built-in theme of that version instead of the theme part, and writes
/// it back when it saves the workbook.
fn own_theme(book: &[u8], limits: Limits) -> Result<Option<Vec<u8>>> {
    let mut records = Records::new(book, limits);
    while let Some(record) = records.step() {
        let record = record?;
        if record.kind() != kind::WORKBOOK_PROP {
            continue;
        }
        // The next record follows a payload that is too short.
        if record.payload().len() < 8 {
            return Err(Error::InvalidFormat("truncated workbook flags"));
        }
        let start = records.offset() - record.payload().len() + 4;
        let mut updated = book.to_vec();
        updated[start..start + 4].fill(0);
        return Ok(Some(updated));
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_theme_version_is_cleared_only_inside_its_record() {
        let limits = Limits::DEFAULT;
        for length in 0..=12 {
            let mut book =
                record_with_limits(kind::WORKBOOK_PROP, &vec![7; length], limits).unwrap();
            let start = book.len() - length;
            book.extend(record_with_limits(kind::NAME, &[9; 16], limits).unwrap());
            let updated = own_theme(&book, limits);
            if length < 8 {
                assert!(
                    matches!(updated, Err(Error::InvalidFormat(_))),
                    "{length} bytes"
                );
            } else {
                book[start + 4..start + 8].fill(0);
                assert_eq!(updated.unwrap(), Some(book), "{length} bytes");
            }
        }
        let other = record_with_limits(kind::NAME, &[9; 16], limits).unwrap();
        assert_eq!(own_theme(&other, limits).unwrap(), None);
    }
}
