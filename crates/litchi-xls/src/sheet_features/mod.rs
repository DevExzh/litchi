//! Worksheet features of an opened workbook: legacy notes, hyperlinks,
//! drawing pictures and shapes, conditional formats, data validations,
//! the auto-filter and manual page breaks.
//!
//! [`Package::sheet_features`] reads them from one worksheet substream
//! without decoding its cells: the records after the cell table, the
//! page-break records before it, the drawing group for pictures, and the
//! globals' `_FilterDatabase` name for the auto-filter range.
//! [`crate::sheet_features::edit`] changes them at the record level: every record it does not edit
//! keeps its bytes.
//!
//! ```
//! use litchi_xls::Package;
//! use litchi_xls::sheet_features::{FeatureSet, edit::PageBreak};
//!
//! let package = Package::new()?;
//! let mut edit = package.edit_sheet_features()?;
//! edit.set_row_breaks(0, &[PageBreak::new(9)])?;
//! let package = edit.commit()?.into_package();
//! let features = package.sheet_features(0, FeatureSet::PAGE_BREAKS)?;
//! assert_eq!(features.row_breaks[0].index, 9);
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

mod copy;
pub(crate) use copy::copy_drawings;
mod detach;
mod drawing;
pub(crate) use detach::detach_drawings;
pub mod edit;
mod encode;
mod equation;
mod pictures;
pub use pictures::{PictureFormat, PictureFrame, Pictures};
mod read;
mod stream;
pub(crate) use encode::{cond_fmt_header, ref8};
pub(crate) use stream::{record, repair_legacy_index, splice};

use crate::Package;

pub use equation::{Equation, EquationKind, MAX_EQUATION_NATIVE_BYTES};

pub use read::{
    AutoFilter, ChartAnchor, ColorScale, ConditionalFormat, CustomGeometry, DataBar, Drawing,
    DrawingContent, DrawingKind, DrawingObject, Features, Fill, FormatColor, IconSet, Line, Note,
    Rule, RuleType, SheetSettings, Style, Threshold, Validation, VisualDetails,
};

/// A zero-based inclusive cell rectangle of the BIFF8 grid.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Area {
    /// The first row.
    pub first_row: u16,
    /// The last row.
    pub last_row: u16,
    /// The first column.
    pub first_column: u16,
    /// The last column.
    pub last_column: u16,
}

impl Area {
    /// One cell.
    #[must_use]
    pub const fn cell(row: u16, column: u16) -> Self {
        Self {
            first_row: row,
            last_row: row,
            first_column: column,
            last_column: column,
        }
    }

    /// A rectangle; the corners are ordered.
    #[must_use]
    pub fn new(first_row: u16, first_column: u16, last_row: u16, last_column: u16) -> Self {
        Self {
            first_row: first_row.min(last_row),
            last_row: first_row.max(last_row),
            first_column: first_column.min(last_column),
            last_column: first_column.max(last_column),
        }
    }

    /// Whether two rectangles share a cell.
    #[must_use]
    pub const fn overlaps(self, other: Self) -> bool {
        self.first_row <= other.last_row
            && other.first_row <= self.last_row
            && self.first_column <= other.last_column
            && other.first_column <= self.last_column
    }
}

/// A manual page break: the row (or column) it precedes and the column (or
/// row) span it covers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PageBreak {
    /// The zero-based row (column) the break precedes.
    pub index: u16,
    /// The first column (row) of the break.
    pub min: u16,
    /// The last column (row) of the break.
    pub max: u16,
}

impl PageBreak {
    /// A break across the whole sheet before `index` (`max` is filled in
    /// for the axis when the break is written).
    #[must_use]
    pub const fn new(index: u16) -> Self {
        Self {
            index,
            min: 0,
            max: 0,
        }
    }
}

/// Which feature kinds a read decodes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FeatureSet(u16);

impl FeatureSet {
    /// Legacy notes.
    pub const NOTES: Self = Self(1);
    /// Hyperlinks.
    pub const HYPERLINKS: Self = Self(1 << 1);
    /// Drawing pictures and shapes.
    pub const DRAWINGS: Self = Self(1 << 2);
    /// Conditional formats.
    pub const FORMATS: Self = Self(1 << 3);
    /// Data validations.
    pub const VALIDATIONS: Self = Self(1 << 4);
    /// The auto-filter.
    pub const AUTO_FILTER: Self = Self(1 << 5);
    /// Manual page breaks.
    pub const PAGE_BREAKS: Self = Self(1 << 6);
    /// Every feature returned in [`Features`]. Use [`WorksheetRecords::drawing_content`]
    /// for publishing geometry and picture references.
    pub const ALL: Self = Self(0x7f);

    /// Whether every kind of `other` is selected.
    #[must_use]
    pub const fn contains(self, other: Self) -> bool {
        self.0 & other.0 == other.0
    }

    /// The union of two selections.
    #[must_use]
    pub const fn union(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }
}

impl std::ops::BitOr for FeatureSet {
    type Output = Self;

    fn bitor(self, other: Self) -> Self {
        self.union(other)
    }
}

impl Package {
    /// Read view and protection settings at a zero-based workbook tab position.
    ///
    /// # Errors
    ///
    /// Returns a typed error when the tab has no worksheet grid or its window
    /// or protection records cannot be read.
    pub fn sheet_settings(&self, sheet: usize) -> crate::package::Result<SheetSettings> {
        self.sheet_settings_with_print(sheet).map(|(view, _)| view)
    }

    /// Read the primary view and print settings in one worksheet scan.
    /// Encrypted and legacy sheets return only their view settings.
    ///
    /// # Errors
    /// Returns an error for an absent grid or unreadable view or protection records.
    pub fn sheet_settings_with_print(
        &self,
        sheet: usize,
    ) -> crate::package::Result<(SheetSettings, edit::PrintSettings)> {
        if self.is_encrypted() || self.legacy_version().is_some() {
            let index = self
                .sheet_catalog()?
                .get(sheet)
                .and_then(|tab| tab.parsed_worksheet_index())
                .ok_or_else(|| crate::Error::WorksheetNotFound(sheet.to_string()))?;
            let worksheet = self.reader_ref()?.xls_worksheet(index)?;
            return Ok((
                SheetSettings::from_view(
                    worksheet.worksheet_view(),
                    worksheet.protection().is_protected(),
                ),
                edit::PrintSettings::default(),
            ));
        }
        Ok(read::settings(&self.workbook_stream()?, sheet)?)
    }

    /// The features of the worksheet at catalog position `sheet`.
    ///
    /// # Errors
    ///
    /// Returns an error when the position is not an ordinary worksheet or
    /// the records the selection reads are malformed.
    pub fn sheet_features(
        &self,
        sheet: usize,
        select: FeatureSet,
    ) -> crate::package::Result<Features> {
        self.sheet_feature_reader()?.read(sheet, select)
    }

    /// Capture the workbook globals once for a sequence of worksheet feature reads.
    ///
    /// # Errors
    ///
    /// Returns an error if the workbook stream or its globals are unreadable.
    pub fn sheet_feature_reader(&self) -> crate::package::Result<Reader<'_>> {
        let bytes = self.workbook_stream()?;
        let globals = stream::Globals::parse(&bytes)?;
        Ok(Reader {
            package: self,
            bytes,
            globals,
            limits: self.raw_record_limits()?,
        })
    }

    /// The workbook palette (`Palette`, or the default one), the colors a
    /// conditional format's palette indexes name.
    ///
    /// # Errors
    ///
    /// Returns an error when the Workbook stream cannot be read.
    pub fn palette(&self) -> crate::package::Result<crate::Palette> {
        let stream = self.workbook_stream()?;
        let globals = stream::Globals::parse(&stream).map_err(crate::package::Error::Reader)?;
        Ok(read::palette(&stream, &globals))
    }

    /// Start a worksheet-feature edit over this package.
    ///
    /// # Errors
    ///
    /// Returns [`edit::Error::Package`] for an encrypted workbook. Workbook
    /// stream errors are returned by the first feature verb or commit after
    /// deferred materialization.
    pub fn edit_sheet_features(&self) -> edit::Result<edit::Edit> {
        self.refuse_read_only("edit sheet features")?;
        edit::Edit::new(self)
    }

    /// Apply a worksheet-feature patch to the exact package it was made
    /// from.
    ///
    /// # Errors
    ///
    /// Returns [`edit::Error::PatchConflict`] when this package is not the
    /// patch's source.
    pub fn apply_sheet_features(&self, patch: &edit::Patch) -> edit::Result<edit::Commit> {
        self.refuse_read_only("apply a sheet-feature patch")?;
        edit::apply(self, patch)
    }
}

/// A read-only view of worksheet feature records sharing the workbook stream and tab catalog.
#[non_exhaustive]
pub struct Reader<'a> {
    package: &'a Package,
    bytes: std::sync::Arc<[u8]>,
    globals: stream::Globals,
    limits: crate::SourceLimits,
}

/// The record layout of one worksheet within a feature reader.
#[non_exhaustive]
pub struct WorksheetRecords<'a> {
    reader: &'a Reader<'a>,
    index: usize,
    layout: stream::Sheet,
}

impl Reader<'_> {
    /// Check a catalog tab for a chart without decoding drawings or chart contents.
    pub fn has_chart(&self, sheet: usize) -> bool {
        self.chart_and_equation_presence(sheet).0
    }

    /// Whether the tab contains a chart and whether it contains an OLE
    /// equation, respectively. Inspect the object class in the sheet
    /// records without opening any embedded storage or preview.
    #[must_use]
    pub fn chart_and_equation_presence(&self, sheet: usize) -> (bool, bool) {
        let Some(bound) = self.globals.bounds.get(sheet) else {
            return (false, false);
        };
        if bound.kind != 0 {
            return (bound.kind == 2, false);
        }
        let mut chart = false;
        let mut equation = false;
        // Retain the presence flags even if a later record is damaged.
        let _ = stream::visit_substream(&self.bytes, bound.position, |record| {
            if record.kind == stream::BOF && record.start != bound.position {
                chart |= record.payload(&self.bytes).get(2..4) == Some(&[0x20, 0]);
            } else if record.kind == stream::OBJ && !equation {
                equation = drawing::ole_link(record.payload(&self.bytes), record.start)
                    .is_some_and(|link| link.is_equation());
            }
        });
        (chart, equation)
    }

    /// The kinds of content a catalog tab stores, from one walk over its record types.
    /// What precedes a damaged record is kept.
    pub fn content(&self, sheet: usize) -> litchi_sheet::content::Content {
        let mut content = litchi_sheet::content::Content::default();
        let Some(bound) = self.globals.bounds.get(sheet).filter(|b| b.kind == 0) else {
            return content;
        };
        let _ = stream::visit_substream(&self.bytes, bound.position, |record| {
            stream::note_content(&self.bytes, &record, &mut content);
        });
        content.notes |= self
            .package
            .legacy_notes(sheet)
            .is_some_and(|notes| !notes.is_empty());
        content
    }

    /// Locate a worksheet once for multiple independent projections.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid sheet or malformed record framing.
    pub fn worksheet(&self, index: usize) -> crate::package::Result<WorksheetRecords<'_>> {
        let start = self.globals.worksheet(index)?;
        Ok(WorksheetRecords {
            reader: self,
            index,
            layout: stream::Sheet::parse(&self.bytes, start)?,
        })
    }
    /// Read selected worksheet features at the given catalog position.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid sheet or unreadable selected records.
    pub fn read(&self, sheet: usize, select: FeatureSet) -> crate::package::Result<Features> {
        if select == FeatureSet::DRAWINGS
            && stream::has_no_drawings(&self.bytes, self.globals.worksheet(sheet)?)?
        {
            return Ok(Features::default());
        }
        self.worksheet(sheet)?.features(select)
    }
}

impl WorksheetRecords<'_> {
    /// Whether the sheet contains OfficeArt records, including comment
    /// anchors and objects without a visible drawing projection.
    pub fn has_drawing_records(&self) -> bool {
        self.layout
            .records
            .iter()
            .any(|r| r.kind == stream::MSO_DRAWING)
    }

    /// Whether the worksheet contains an embedded chart substream.
    pub fn has_chart(&self) -> bool {
        self.layout.records.iter().skip(1).any(|r| {
            r.kind == stream::BOF && stream::u16_at(r.payload(&self.reader.bytes), 2) == 0x0020
        })
    }
    /// Project geometry, picture references and chart anchors without decoding image bytes.
    pub fn drawing_content(&self) -> DrawingContent {
        read::drawing_content(&self.reader.bytes, &self.layout)
    }
    /// Read the requested worksheet features.
    ///
    /// # Errors
    ///
    /// Returns an error when a selected record is invalid.
    pub fn features(&self, select: FeatureSet) -> crate::package::Result<Features> {
        let mut features = read::read(
            &self.reader.bytes,
            &self.reader.globals,
            &self.layout,
            self.index,
            select,
            &self.reader.limits,
        )?;
        if select.contains(FeatureSet::NOTES)
            && let Some(notes) = self.reader.package.legacy_notes(self.index)
        {
            features.notes.try_reserve(notes.len()).map_err(|source| {
                crate::package::Error::Allocation {
                    resource: "legacy notes",
                    source,
                }
            })?;
            features.notes.extend_from_slice(notes);
        }
        Ok(features)
    }
}
