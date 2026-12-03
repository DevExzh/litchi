//! Caller-selected bounds on the external-link records an XLS reader keeps.

use std::fmt;

use crate::error::{Error, LimitKind, Result};

/// One bound of [`ExternalLinkLimits`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum ExternalLinkLimitKind {
    /// `SupBook` records of one workbook.
    SupportingBooks,
    /// Sheet names of one external workbook's `SupBook` record.
    ExternalSheets,
    /// Cached cell values (`CRN` record values) of all external workbooks.
    CachedCells,
    /// `ExternName` records of one workbook.
    ExternalNames,
    /// Payload bytes of all `ExternName` records and their `Continue`
    /// records.
    ExternalNameBytes,
    /// Values of one DDE or OLE link's cached value matrix.
    DdeOleValues,
}

impl ExternalLinkLimitKind {
    /// What the bound counts, in the plural.
    pub(crate) const fn description(self) -> &'static str {
        match self {
            Self::SupportingBooks => "supporting books",
            Self::ExternalSheets => "sheets of one external workbook",
            Self::CachedCells => "external cached cells",
            Self::ExternalNames => "external names",
            Self::ExternalNameBytes => "external name bytes",
            Self::DdeOleValues => "DDE/OLE matrix values",
        }
    }

    /// The name of the [`ExternalLinkLimits`] setter that raises the bound.
    #[must_use]
    pub const fn setter(self) -> &'static str {
        match self {
            Self::SupportingBooks => "with_max_supporting_books",
            Self::ExternalSheets => "with_max_external_sheets",
            Self::CachedCells => "with_max_cached_cells",
            Self::ExternalNames => "with_max_external_names",
            Self::ExternalNameBytes => "with_max_external_name_bytes",
            Self::DdeOleValues => "with_max_dde_ole_values",
        }
    }

    /// The largest value [`ExternalLinkLimits`] accepts for the bound.
    #[must_use]
    pub const fn ceiling(self) -> usize {
        match self {
            Self::SupportingBooks => ExternalLinkLimits::MAX_SUPPORTING_BOOKS,
            Self::ExternalSheets => ExternalLinkLimits::MAX_EXTERNAL_SHEETS,
            Self::CachedCells => ExternalLinkLimits::MAX_CACHED_CELLS,
            Self::ExternalNames => ExternalLinkLimits::MAX_EXTERNAL_NAMES,
            Self::ExternalNameBytes => ExternalLinkLimits::MAX_EXTERNAL_NAME_BYTES,
            Self::DdeOleValues => ExternalLinkLimits::MAX_DDE_OLE_VALUES,
        }
    }
}

impl fmt::Display for ExternalLinkLimitKind {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(self.description())
    }
}

/// Bounds on the external-link records (`SupBook`, `ExternName`, `XCT`,
/// `CRN`, [MS-XLS] 2.4.271, 2.4.105, 2.4.352, 2.4.65) an XLS reader keeps.
///
/// The reader retains every cached value of every linked workbook, so these
/// bounds keep its memory proportional to what the caller accepts. The
/// defaults are the bounds the reader always applied; a workbook that
/// exceeds one fails to open with [`Error::Limit`] naming the
/// [`ExternalLinkLimitKind`]. Each setter accepts `1..=` its `MAX_*`
/// ceiling. At the ceilings a workbook may retain up to 16,777,216 cached
/// values (each a number, a Boolean, an error or a string of up to 255
/// characters), so raise them only for trusted input.
///
/// Both opens apply the bounds while they open the workbook: an eager open
/// as it reads the records, and a source-backed (path) open as it scans the
/// workbook globals, counting the cached values without keeping them. A
/// well-formed workbook is therefore refused, with the same
/// [`Error::Limit`], on both routes. On a workbook with a malformed
/// external-link record the first error can differ: the eager open reports
/// that record, while the path open stops checking at it and the error
/// surfaces when a read first loads the eager workbook. The edits,
/// conversions and validation of an opened workbook keep the bounds it was
/// opened with. Records an edit authors (the sheet names of a linked
/// workbook, a DDE or OLE value matrix) stay within the default bounds
/// whatever these are.
///
/// ```
/// use litchi_xls::{ExternalLinkLimits, OpenOptions};
///
/// let limits = ExternalLinkLimits::new()
///     .with_max_external_sheets(1024)?
///     .with_max_cached_cells(1_048_576)?;
/// assert_eq!(limits.max_external_sheets(), 1024);
/// let options = OpenOptions::new().external_link_limits(limits);
/// assert_eq!(options.external_link_limits_value(), limits);
/// # Ok::<(), litchi_xls::Error>(())
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ExternalLinkLimits {
    supporting_books: usize,
    external_sheets: usize,
    cached_cells: usize,
    external_names: usize,
    external_name_bytes: usize,
    dde_ole_values: usize,
}

impl Default for ExternalLinkLimits {
    fn default() -> Self {
        Self::new()
    }
}

impl ExternalLinkLimits {
    /// Default `SupBook` records of one workbook.
    pub const DEFAULT_MAX_SUPPORTING_BOOKS: usize = 1024;
    /// Default sheet names of one external workbook.
    pub const DEFAULT_MAX_EXTERNAL_SHEETS: usize = 256;
    /// Default cached cell values of all external workbooks.
    pub const DEFAULT_MAX_CACHED_CELLS: usize = 65_536;
    /// Default `ExternName` records of one workbook.
    pub const DEFAULT_MAX_EXTERNAL_NAMES: usize = 4096;
    /// Default `ExternName` payload bytes of one workbook.
    pub const DEFAULT_MAX_EXTERNAL_NAME_BYTES: usize = 1_048_576;
    /// Default values of one DDE or OLE value matrix.
    pub const DEFAULT_MAX_DDE_OLE_VALUES: usize = 65_536;

    /// Ceiling for `SupBook` records: an `XTI` names its supporting book
    /// with a 16-bit index.
    pub const MAX_SUPPORTING_BOOKS: usize = 65_535;
    /// Ceiling for one external workbook's sheet names: `SupBook.ctab` is a
    /// 16-bit count.
    pub const MAX_EXTERNAL_SHEETS: usize = 65_535;
    /// Ceiling for cached cell values: as many as one BIFF8 worksheet holds
    /// (256 columns by 65,536 rows).
    pub const MAX_CACHED_CELLS: usize = 16_777_216;
    /// Ceiling for `ExternName` records.
    pub const MAX_EXTERNAL_NAMES: usize = 1_048_576;
    /// Ceiling for `ExternName` payload bytes.
    pub const MAX_EXTERNAL_NAME_BYTES: usize = 64 * 1024 * 1024;
    /// Ceiling for one DDE or OLE value matrix: 256 columns by 65,536 rows.
    pub const MAX_DDE_OLE_VALUES: usize = 16_777_216;

    /// The default bounds.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            supporting_books: Self::DEFAULT_MAX_SUPPORTING_BOOKS,
            external_sheets: Self::DEFAULT_MAX_EXTERNAL_SHEETS,
            cached_cells: Self::DEFAULT_MAX_CACHED_CELLS,
            external_names: Self::DEFAULT_MAX_EXTERNAL_NAMES,
            external_name_bytes: Self::DEFAULT_MAX_EXTERNAL_NAME_BYTES,
            dde_ole_values: Self::DEFAULT_MAX_DDE_OLE_VALUES,
        }
    }

    /// The bound of `kind`.
    #[must_use]
    pub const fn get(self, kind: ExternalLinkLimitKind) -> usize {
        match kind {
            ExternalLinkLimitKind::SupportingBooks => self.supporting_books,
            ExternalLinkLimitKind::ExternalSheets => self.external_sheets,
            ExternalLinkLimitKind::CachedCells => self.cached_cells,
            ExternalLinkLimitKind::ExternalNames => self.external_names,
            ExternalLinkLimitKind::ExternalNameBytes => self.external_name_bytes,
            ExternalLinkLimitKind::DdeOleValues => self.dde_ole_values,
        }
    }

    /// Set the bound of `kind` to `value`.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] when `value` is zero or above the
    /// kind's [`ExternalLinkLimitKind::ceiling`].
    pub const fn with(mut self, kind: ExternalLinkLimitKind, value: usize) -> Result<Self> {
        if value == 0 || value > kind.ceiling() {
            return Err(Error::InvalidLimit {
                kind: LimitKind::ExternalLink(kind),
                value: value as u64,
                maximum: kind.ceiling() as u64,
            });
        }
        match kind {
            ExternalLinkLimitKind::SupportingBooks => self.supporting_books = value,
            ExternalLinkLimitKind::ExternalSheets => self.external_sheets = value,
            ExternalLinkLimitKind::CachedCells => self.cached_cells = value,
            ExternalLinkLimitKind::ExternalNames => self.external_names = value,
            ExternalLinkLimitKind::ExternalNameBytes => self.external_name_bytes = value,
            ExternalLinkLimitKind::DdeOleValues => self.dde_ole_values = value,
        }
        Ok(self)
    }

    /// Set the most `SupBook` records one workbook may hold.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above
    /// [`Self::MAX_SUPPORTING_BOOKS`].
    pub const fn with_max_supporting_books(self, value: usize) -> Result<Self> {
        self.with(ExternalLinkLimitKind::SupportingBooks, value)
    }

    /// Set the most sheet names one external workbook may declare.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above
    /// [`Self::MAX_EXTERNAL_SHEETS`].
    pub const fn with_max_external_sheets(self, value: usize) -> Result<Self> {
        self.with(ExternalLinkLimitKind::ExternalSheets, value)
    }

    /// Set the most cached cell values all external workbooks may hold
    /// together.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above
    /// [`Self::MAX_CACHED_CELLS`].
    pub const fn with_max_cached_cells(self, value: usize) -> Result<Self> {
        self.with(ExternalLinkLimitKind::CachedCells, value)
    }

    /// Set the most `ExternName` records one workbook may hold.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above
    /// [`Self::MAX_EXTERNAL_NAMES`].
    pub const fn with_max_external_names(self, value: usize) -> Result<Self> {
        self.with(ExternalLinkLimitKind::ExternalNames, value)
    }

    /// Set the most `ExternName` payload bytes one workbook may hold.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above
    /// [`Self::MAX_EXTERNAL_NAME_BYTES`].
    pub const fn with_max_external_name_bytes(self, value: usize) -> Result<Self> {
        self.with(ExternalLinkLimitKind::ExternalNameBytes, value)
    }

    /// Set the most values one DDE or OLE value matrix may hold.
    ///
    /// # Errors
    ///
    /// Returns [`Error::InvalidLimit`] for zero or a value above
    /// [`Self::MAX_DDE_OLE_VALUES`].
    pub const fn with_max_dde_ole_values(self, value: usize) -> Result<Self> {
        self.with(ExternalLinkLimitKind::DdeOleValues, value)
    }

    /// The most `SupBook` records one workbook may hold.
    #[must_use]
    pub const fn max_supporting_books(self) -> usize {
        self.supporting_books
    }

    /// The most sheet names one external workbook may declare.
    #[must_use]
    pub const fn max_external_sheets(self) -> usize {
        self.external_sheets
    }

    /// The most cached cell values all external workbooks may hold.
    #[must_use]
    pub const fn max_cached_cells(self) -> usize {
        self.cached_cells
    }

    /// The most `ExternName` records one workbook may hold.
    #[must_use]
    pub const fn max_external_names(self) -> usize {
        self.external_names
    }

    /// The most `ExternName` payload bytes one workbook may hold.
    #[must_use]
    pub const fn max_external_name_bytes(self) -> usize {
        self.external_name_bytes
    }

    /// The most values one DDE or OLE value matrix may hold.
    #[must_use]
    pub const fn max_dde_ole_values(self) -> usize {
        self.dde_ole_values
    }

    /// The error for `observed` entries of `kind`, more than this bound.
    pub(crate) fn exceeded(self, kind: ExternalLinkLimitKind, observed: usize) -> Error {
        Error::Limit {
            kind: LimitKind::ExternalLink(kind),
            observed: observed as u64,
            maximum: self.get(kind) as u64,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn defaults_are_the_former_fixed_bounds() {
        let limits = ExternalLinkLimits::default();
        assert_eq!(limits.max_supporting_books(), 1024);
        assert_eq!(limits.max_external_sheets(), 256);
        assert_eq!(limits.max_cached_cells(), 65_536);
        assert_eq!(limits.max_external_names(), 4096);
        assert_eq!(limits.max_external_name_bytes(), 1_048_576);
        assert_eq!(limits.max_dde_ole_values(), 65_536);
    }

    #[test]
    fn setters_accept_one_through_the_ceiling() {
        for kind in [
            ExternalLinkLimitKind::SupportingBooks,
            ExternalLinkLimitKind::ExternalSheets,
            ExternalLinkLimitKind::CachedCells,
            ExternalLinkLimitKind::ExternalNames,
            ExternalLinkLimitKind::ExternalNameBytes,
            ExternalLinkLimitKind::DdeOleValues,
        ] {
            let ceiling = kind.ceiling();
            assert_eq!(
                ExternalLinkLimits::new().with(kind, 1).unwrap().get(kind),
                1
            );
            assert_eq!(
                ExternalLinkLimits::new()
                    .with(kind, ceiling)
                    .unwrap()
                    .get(kind),
                ceiling
            );
            for value in [0, ceiling + 1] {
                assert!(matches!(
                    ExternalLinkLimits::new().with(kind, value),
                    Err(Error::InvalidLimit {
                        kind: LimitKind::ExternalLink(observed),
                        value: requested,
                        maximum,
                    }) if observed == kind && requested == value as u64 && maximum == ceiling as u64
                ));
            }
        }
    }
}
