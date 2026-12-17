//! Independent sheet presentation settings and sheet-scoped print titles.

use super::{Commit, guard, splice, unsupported};
use crate::page_margins::PageMargin;
use crate::part_edit::{Staged, exclusively_owned};
use crate::{EditOptions, Package, Result};
use litchi_sheet::{Column, Row};
use std::ops::Range;

mod titles;
mod worksheet;

/// Explicit view, printing and protection assignments for one worksheet.
/// Unspecified fields are preserved. Setting any protection restriction also
/// turns on sheet protection. A true restriction forbids the operation.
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

    fn protected(&self) -> bool {
        self.format_cells.is_some()
            || self.insert_rows.is_some()
            || self.sort.is_some()
            || self.auto_filter.is_some()
    }

    /// Explicit, reproducible settings for a sheet with its local defined names.
    /// Ambiguous optional blocks do not prevent dumping unrelated cell content.
    pub(crate) fn project(
        xml: &[u8],
        names: &[crate::raw::DefinedName],
        sheet: usize,
        name: &str,
    ) -> Self {
        let mut result = worksheet::read(xml).unwrap_or_default();
        let mut candidates = names.iter().filter(|n| {
            n.local_sheet_id == Some(sheet as u32) && n.name.eq_ignore_ascii_case(titles::NAME)
        });
        if let Some(title) = candidates.next()
            && candidates.next().is_none()
            && let Ok(existing) = titles::parse(&title.reference, name)
        {
            result.title_rows = existing.title_rows;
            result.title_columns = existing.title_columns;
        }
        result
    }
}

impl crate::Worksheet {
    /// Explicit view, print and protection assignments for replay.
    pub fn replay_layout(&self) -> Result<SheetLayout> {
        Ok(SheetLayout::project(
            crate::workbook::worksheet::xml(self)?,
            &self.owner.defined_names,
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
