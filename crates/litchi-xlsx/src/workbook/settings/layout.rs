//! Independent sheet presentation settings and sheet-scoped print titles.

use super::{Commit, guard, splice, unsupported};
use crate::page_margins::PageMargin;
use crate::part_edit::{Staged, exclusively_owned};
use crate::{EditOptions, Package, Result};
use litchi_sheet::{Column, Row};
use std::ops::Range;

mod titles;
pub(crate) use titles::{check_title_rename, is_print_title};
mod worksheet;

/// Explicit view, printing and protection assignments for one worksheet.
/// Unspecified fields are preserved. Restrictions do not enable protection.
/// A true restriction forbids the operation while sheet protection is on.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct SheetLayout {
    /// Display the first column on the right.
    pub right_to_left: Option<bool>,
    /// Show cell gridlines on screen.
    pub gridlines: Option<bool>,
    /// Show row and column headings on screen.
    pub headings: Option<bool>,
    /// Physical margins in left, right, top, bottom, header, footer order.
    /// Creating a missing block fills omitted fields with the standard
    /// 0.7, 0.7, 0.75, 0.75, 0.3 and 0.3 inch margins.
    pub margins: [Option<PageMargin>; 6],
    /// Restrict cell formatting.
    pub format_cells: Option<bool>,
    /// Restrict row insertion.
    pub insert_rows: Option<bool>,
    /// Restrict sorting.
    pub sort: Option<bool>,
    /// Restrict use of the auto-filter.
    pub auto_filter: Option<bool>,
    /// Inclusive row interval repeated on every printed page.
    pub title_rows: Option<(Row, Row)>,
    /// Inclusive column interval repeated on every printed page.
    pub title_columns: Option<(Column, Column)>,
}

fn ambiguous() -> crate::Error {
    unsupported("ambiguous or unsupported worksheet layout markup")
}

type Edits = Vec<(Range<usize>, String)>;

impl SheetLayout {
    fn has_titles(&self) -> bool {
        self.title_rows.is_some() || self.title_columns.is_some()
    }

    fn has_restrictions(&self) -> bool {
        self.format_cells.is_some()
            || self.insert_rows.is_some()
            || self.sort.is_some()
            || self.auto_filter.is_some()
    }
}

/// A replayable subset of the worksheet layout. Each omission flag identifies
/// a block that could not be represented without losing information.
#[derive(Clone, Copy, Debug, Default)]
#[non_exhaustive]
pub struct LayoutReplay {
    /// Independently recoverable layout assignments.
    pub layout: SheetLayout,
    /// Restore the sheet switch after all cell edits and restrictions.
    pub enable_protection: bool,
    /// Ambiguous or unsupported sheet view.
    pub skipped_view: bool,
    /// A zoom level or pane configuration without a replay command.
    pub skipped_view_options: bool,
    /// A physical tab colour is present.
    pub has_tab_color: bool,
    /// Tab colour ownership cannot be resolved unconditionally.
    pub skipped_tab_color: bool,
    /// A physical sheet filter is present.
    pub has_filter: bool,
    /// Filter ownership cannot be resolved unconditionally.
    pub skipped_filter: bool,
    /// Criteria or sort settings that a filter range alone cannot restore.
    pub skipped_filter_options: bool,
    /// Incomplete, conditional or ambiguous margins.
    pub skipped_margins: bool,
    /// Print options without equivalent layout assignments.
    pub skipped_print_options: bool,
    /// Protection that cannot be replayed in full, including password verifiers.
    pub skipped_protection: bool,
    /// Conditional, ambiguous or unsupported print titles.
    pub skipped_titles: bool,
}

/// Workbook-scoped physical title index for a sequence of worksheet projections.
/// A new owner invalidates both successful and failed resolutions.
#[derive(Default)]
pub struct LayoutIndex {
    eager: std::sync::Weak<crate::workbook::Inner>,
    source: std::sync::Weak<crate::workbook::source::SourceInner>,
    titles: Option<titles::Table>,
}

impl LayoutIndex {
    pub(crate) fn source(
        &mut self,
        owner: &std::sync::Arc<crate::workbook::source::SourceInner>,
        xml: &[u8],
        count: usize,
    ) {
        if !std::ptr::eq(self.source.as_ptr(), std::sync::Arc::as_ptr(owner)) {
            *self = Self {
                source: std::sync::Arc::downgrade(owner),
                titles: titles::Table::for_replay(xml, count).ok(),
                ..Default::default()
            };
        }
    }

    pub(crate) fn project(
        &self,
        xml: &[u8],
        workbook: &[u8],
        sheet: usize,
        name: &str,
    ) -> LayoutReplay {
        let mut result = worksheet::project(xml);
        match self
            .titles
            .as_ref()
            .and_then(|table| table.project(workbook, sheet, name).ok())
        {
            Some(titles) => {
                result.layout.title_rows = titles.title_rows;
                result.layout.title_columns = titles.title_columns;
            },
            None => result.skipped_titles = true,
        }
        result
    }
}

impl crate::Worksheet {
    /// Explicit view, print and protection assignments for replay.
    pub fn replay_layout(&self) -> Result<SheetLayout> {
        Ok(self.layout_replay()?.layout)
    }

    /// Recover assignable settings and identify blocks omitted from replay.
    pub fn layout_replay(&self) -> Result<LayoutReplay> {
        self.layout_replay_with(&mut LayoutIndex::default())
    }

    /// Reuse the physical title index while projecting a workbook.
    pub fn layout_replay_with(&self, index: &mut LayoutIndex) -> Result<LayoutReplay> {
        let workbook = self.owner.package.main_document_part()?.blob();
        if !std::ptr::eq(index.eager.as_ptr(), std::sync::Arc::as_ptr(&self.owner)) {
            *index = LayoutIndex {
                eager: std::sync::Arc::downgrade(&self.owner),
                titles: titles::Table::for_replay(workbook, self.owner.sheets.len()).ok(),
                ..Default::default()
            };
        }
        Ok(index.project(
            crate::workbook::worksheet::xml(self)?,
            workbook,
            self.position(),
            self.name(),
        ))
    }
}

impl Package {
    /// Apply one layout to the zero-based worksheet positions as a single patch.
    ///
    /// # Errors
    /// Refuses ambiguous owners, non-worksheet tabs, reversed title intervals,
    /// unsupported print-title formulas and signed changes.
    pub fn set_sheet_layout(
        &self,
        positions: &[usize],
        update: SheetLayout,
        options: EditOptions,
    ) -> Result<Commit> {
        if update.title_rows.is_some_and(|(a, b)| a > b)
            || update.title_columns.is_some_and(|(a, b)| a > b)
        {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "set_sheet_layout",
                "print titles require an ordered interval",
            ));
        }
        let mut staged = Staged::new_with_options(self, "set_sheet_layout", options)?;
        let main = guard::owner(self.opc())?;
        let xml = main.blob();
        let book = self.workbook_ref();
        let layout = guard::workbook(xml, book.len())?;
        let catalog = crate::raw::parse_catalog(xml, &self.opc().read_limits())?;
        let mut ids = std::collections::HashSet::new();
        if catalog.sheets.len() != book.len()
            || catalog
                .sheets
                .iter()
                .any(|s| !ids.insert(&s.relationship_id))
        {
            return Err(ambiguous());
        }
        let mut selected = std::collections::BTreeSet::new();
        for &i in positions {
            if !selected.insert(i) {
                continue;
            }
            let uri = staged.worksheet(i)?;
            let tab = catalog.sheets.get(i).ok_or_else(ambiguous)?;
            let link = main
                .rels()
                .get(&tab.relationship_id)
                .ok_or_else(ambiguous)?;
            if link.is_external()
                || link.target_fragment().is_some()
                || link.target_query().is_some()
                || link.target_partname()? != uri
                || !exclusively_owned(self.opc(), [&uri])?
            {
                return Err(ambiguous());
            }
            let source = staged.blob(&uri)?;
            if let Some(bytes) = worksheet::edited(source, update)? {
                staged.replace_blob(&uri, bytes)?;
            }
        }
        if update.has_titles() && !selected.is_empty() {
            let bytes = titles::edited(xml, &layout, &catalog, &selected, update)?;
            staged.replace_blob(main.partname(), bytes)?;
        }
        Ok(Commit::new(staged.commit()?))
    }
}
