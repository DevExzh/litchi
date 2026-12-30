//! The kinds of content a worksheet holds besides its cells.

/// Which kinds of content a worksheet stores.
///
/// The Excel readers fill this in from record types, element names and part
/// relationships, without decoding the content, so a kind is reported even
/// where one of its items is damaged.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct Content {
    /// Frozen or split panes.
    pub panes: bool,
    /// A zoom, a text direction, or hidden gridlines or headings.
    pub view: bool,
    /// Legacy notes.
    pub notes: bool,
    /// Threaded comments.
    pub threads: bool,
    /// Conditional formatting. An XLSX sheet whose rules are all data bars
    /// does not count.
    pub conditional_formatting: bool,
    /// Data validation.
    pub validation: bool,
    /// Hyperlinks.
    pub hyperlinks: bool,
    /// Array result ranges in an XLSB worksheet.
    pub arrays: bool,
    /// What-if data tables in an XLSB worksheet.
    pub data_tables: bool,
    /// Sheet protection.
    pub protection: bool,
    /// Page settings other than Excel's default margins.
    pub page: bool,
    /// Manual page breaks.
    pub breaks: bool,
    /// Drawing shapes, where the reader tells them from pictures and charts.
    pub shapes: bool,
}
