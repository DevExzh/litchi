//! SpreadsheetML object parts published alongside an authored workbook.

use super::{
    drawing::Drawing,
    model::{ConditionalFormat, Range, RowInfo, Sheet},
};
use crate::conditional_formatting::{ColorScale, DataBar, IconSet, Icons};
use std::{collections::BTreeMap, sync::Arc};

/// Visual comparison applied to a cell range.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum VisualRule {
    /// Color ramp and its thresholds.
    ColorScale(ColorScale),
    /// Data-bar limits, direction and color.
    DataBar(DataBar),
    /// Icon family and its thresholds.
    IconSet(Icons<IconSet>),
}

#[derive(Debug, Clone)]
pub(super) struct VisualFormat {
    pub(super) ranges: Vec<Range>,
    pub(super) rule: VisualRule,
    pub(super) stop_if_true: bool,
}

#[derive(Default)]
pub(super) struct SheetObjects {
    pub(super) resolved_styles: bool,
    pub(super) rows_hidden_by_default: bool,
    pub(super) row_runs: Vec<(std::ops::Range<u32>, RowInfo)>,
    pub(super) drawings: Vec<Drawing>,
    pub(super) code_name: Option<String>,
    pub(super) visuals: BTreeMap<usize, Vec<VisualFormat>>,
}

pub(super) enum Format<'a> {
    Classic(&'a ConditionalFormat),
    Visual(&'a VisualFormat),
}

pub(super) struct FormatGroup<'a> {
    pub(super) ranges: &'a [Range],
    pub(super) rules: Vec<(usize, Format<'a>)>,
}

impl SheetObjects {
    /// SpreadsheetML puts all rule priorities for an sqref in one element.
    pub(super) fn format_groups<'a>(&'a self, sheet: &'a Sheet) -> Vec<FormatGroup<'a>> {
        let mut slots = BTreeMap::new();
        let mut groups = Vec::new();
        for (ordinal, format) in self.formats(sheet).enumerate() {
            let ranges = match format {
                Format::Classic(rule) => rule.ranges.as_slice(),
                Format::Visual(rule) => rule.ranges.as_slice(),
            };
            let slot = *slots.entry(ranges).or_insert_with(|| {
                groups.push(FormatGroup {
                    ranges,
                    rules: Vec::new(),
                });
                groups.len() - 1
            });
            groups[slot].rules.push((ordinal + 1, format));
        }
        groups
    }

    fn formats<'a>(&'a self, sheet: &'a Sheet) -> impl Iterator<Item = Format<'a>> {
        (0..=sheet.conditional_formats.len()).flat_map(move |index| {
            self.visuals
                .get(&index)
                .into_iter()
                .flatten()
                .map(Format::Visual)
                .chain(sheet.conditional_formats.get(index).map(Format::Classic))
        })
    }
}

/// Drawings, visual conditional formats and optional VBA content for
/// [`super::write_to_with_parts`]. Sheet positions are zero-based.
#[derive(Default)]
#[non_exhaustive]
pub struct ObjectParts {
    pub(super) open_document: bool,
    pub(super) external_links: BTreeMap<usize, Vec<u8>>,
    pub(super) sheets: BTreeMap<usize, SheetObjects>,
    pub(super) macro_enabled: bool,
    pub(super) workbook_code_name: Option<String>,
    pub(super) vba_project: Option<Arc<Vec<u8>>>,
}

impl ObjectParts {
    /// Create parts for an imported OpenDocument workbook. Its cell
    /// formats are already resolved, including explicit resets to XF zero.
    /// Preserve document language, separate keywords and subsecond dates.
    #[must_use]
    pub fn for_open_document() -> Self {
        Self {
            open_document: true,
            ..Self::default()
        }
    }

    /// Retain inert names and cell caches for an external workbook directory
    /// at the given zero-based position in the authored workbook.
    pub fn set_external_link_data(
        &mut self,
        index: usize,
        book: &super::model::ExternalBook,
        defined_names: Vec<crate::external_links::DefinedName>,
        cached_sheets: Vec<crate::external_links::SheetData>,
    ) -> Result<(), crate::external_links::Error> {
        use crate::external_links::{Link, Target, Workbook};
        let link = Link::Workbook(Workbook {
            target: Target {
                relationship_id: "rId1".into(),
                target: book.target.clone(),
                relationship_type: super::opc::REL_EXTERNAL_LINK_PATH.into(),
            },
            sheet_names: book.sheets.clone(),
            defined_names,
            cached_sheets,
            alternate_urls: None,
        });
        let data = link.to_xml(&litchi_opc::SourceLimits::default())?;
        self.external_links.insert(index, data);
        Ok(())
    }

    /// Select the macro-enabled SpreadsheetML main part even for an empty project.
    pub fn set_macro_enabled(&mut self, enabled: bool) {
        self.macro_enabled = enabled;
    }
    /// Set the original VBA streams, packaged as a standalone compound file.
    pub fn set_vba_project(&mut self, bytes: Vec<u8>) {
        self.vba_project = Some(Arc::new(bytes));
        self.macro_enabled = true;
    }
    /// Bind the workbook to its VBA document module.
    pub fn set_workbook_code_name(&mut self, name: impl Into<String>) {
        self.workbook_code_name = Some(name.into());
    }
    /// Bind the worksheet or chart sheet to its VBA document module.
    pub fn set_sheet_code_name(&mut self, sheet: usize, name: impl Into<String>) {
        self.sheets.entry(sheet).or_default().code_name = Some(name.into());
    }
    /// Set the worksheet's default row visibility. Explicit row records override this default.
    pub fn set_rows_hidden_by_default(&mut self, sheet: usize, hidden: bool) {
        self.sheets.entry(sheet).or_default().rows_hidden_by_default = hidden;
    }
    /// Append properties for a half-open range of zero-based worksheet rows.
    /// Supply runs in row order and leave the sheet's explicit row map empty.
    ///
    /// # Errors
    ///
    /// Returns an error for empty, out-of-grid or overlapping runs.
    pub fn add_row_run(
        &mut self,
        sheet: usize,
        rows: std::ops::Range<u32>,
        info: RowInfo,
    ) -> crate::Result<()> {
        if rows.is_empty() || rows.end > litchi_sheet::ROWS {
            return Err(crate::Error::Invalid(
                "row run must be nonempty and within the worksheet".into(),
            ));
        }
        let runs = &mut self.sheets.entry(sheet).or_default().row_runs;
        if runs.last().is_some_and(|(prev, _)| prev.end > rows.start) {
            return Err(crate::Error::Invalid(
                "row runs must be ordered and disjoint".into(),
            ));
        }
        runs.push((rows, info));
        Ok(())
    }
    /// Append a drawing object in stacking order.
    pub fn add_drawing(&mut self, sheet: usize, drawing: Drawing) {
        self.sheets.entry(sheet).or_default().drawings.push(drawing);
    }
    /// Insert a visual rule after the specified number of classic rules.
    /// Visual rules at the same position retain insertion order.
    pub fn add_visual_rule(
        &mut self,
        sheet: usize,
        preceding_classic: usize,
        ranges: Vec<Range>,
        rule: VisualRule,
        stop_if_true: bool,
    ) {
        self.sheets
            .entry(sheet)
            .or_default()
            .visuals
            .entry(preceding_classic)
            .or_default()
            .push(VisualFormat {
                ranges,
                rule,
                stop_if_true,
            });
    }
}
