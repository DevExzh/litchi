//! Sort worksheet records in a single package edit.

use super::{guard, splice};
use crate::part_edit::{Staged, exclusively_owned};
use crate::{Address, ColumnIndex, EditOptions, Error, Package, Rect, Result, Worksheet, raw};
use litchi_core::edit::RefusalKind;
use quick_xml::events::Event;
use std::ops::Range;

mod anchors;
mod plan;
mod related;
mod state;

pub(crate) use plan::Order;
pub(crate) use state::read;

type Key = (ColumnIndex, bool);

pub(crate) fn refused(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedProperty, "sort", reason)
}

fn invalid(reason: &'static str) -> Error {
    Error::refused(RefusalKind::InvalidValue, "sort", reason)
}

pub(crate) fn attribute(tag: &[u8], key: &[u8]) -> Result<Range<usize>> {
    match quick_xml::Reader::from_reader(tag)
        .read_event()
        .map_err(crate::error::malformed)?
    {
        Event::Start(e) | Event::Empty(e) => guard::attribute(tag, 0, &e, key),
        _ => Err(refused("missing row or cell markup")),
    }
}

fn overlaps(a: Rect, b: Rect) -> bool {
    a.start().row().get() < b.end().0
        && b.start().row().get() < a.end().0
        && a.start().column().get() < b.end().1
        && b.start().column().get() < a.end().1
}

impl Package {
    /// Stably sort an A1 rectangle or the used sheet by (column, descending)
    /// pairs. An empty list clears the saved sort without changing row order.
    /// With no header override, only a sheet sort with an auto-filter skips the first row.
    ///
    /// # Errors
    /// Refuses ambiguous ownership, protected or merged cells, partial tables,
    /// pivot results and grouped formulas that cannot move independently.
    #[cold]
    pub fn sort_rows(
        &self,
        position: usize,
        range: Option<Rect>,
        keys: &[(ColumnIndex, bool)],
        header: Option<bool>,
        options: EditOptions,
    ) -> Result<crate::opc::Commit> {
        let (commit, skipped) =
            self.sort_rows_with_diagnostics(position, range, keys, header, options)?;
        if skipped {
            return Err(refused("some drawing anchors cannot follow their rows"));
        }
        Ok(commit)
    }

    /// Sort as in [Self::sort_rows] and report whether unsafe drawing
    /// anchors remained in place. The boolean is true for a partial drawing move.
    ///
    /// # Errors
    /// Returns the errors of [Self::sort_rows] except for skipped drawing anchors.
    pub fn sort_rows_with_diagnostics(
        &self,
        position: usize,
        range: Option<Rect>,
        keys: &[(ColumnIndex, bool)],
        header: Option<bool>,
        options: EditOptions,
    ) -> Result<(crate::opc::Commit, bool)> {
        self.sort_rows_with_prior(position, range, keys, header, options, None)
    }

    /// Supply the original batch image for a key invalidated by an earlier edit.
    /// The caller reports the first such key. Its value is used only for ordering.
    #[doc(hidden)]
    pub fn sort_rows_with_prior(
        &self,
        position: usize,
        range: Option<Rect>,
        keys: &[Key],
        header: Option<bool>,
        options: EditOptions,
        prior: Option<(&Package, &mut crate::sort::BatchKeys)>,
    ) -> Result<(crate::opc::Commit, bool)> {
        let mut staged = Staged::new_with_options(self, "sort", options)?;
        let skipped = self.apply_sort(&mut staged, position, range, keys, header, prior)?;
        Ok((crate::opc::Commit::new(staged.commit()?), skipped))
    }

    fn apply_sort(
        &self,
        staged: &mut Staged,
        position: usize,
        range: Option<Rect>,
        keys: &[Key],
        header: Option<bool>,
        prior: Option<(&Package, &mut crate::sort::BatchKeys)>,
    ) -> Result<bool> {
        let uri = staged.worksheet(position)?;
        let book = self.workbook_ref();
        let sheet = book
            .sheet(position)?
            .ok_or_else(|| refused("missing worksheet"))?;
        if !exclusively_owned(self.opc(), [&uri])?
            || book
                .sheets()
                .any(|s| s.position() != position && s.part_uri().is_equivalent_to(&uri))
        {
            return Err(refused("shared worksheet ownership"));
        }
        let xml = staged.blob(&uri)?;
        if keys.is_empty() {
            state::clear(staged, &sheet, &uri, range)?;
            return Ok(false);
        }
        let filter = state::filter(xml)?;
        let requested = match range {
            Some(r) => r,
            None => sheet
                .stored_extent()?
                .ok_or_else(|| refused("the sheet has no used cells"))?,
        };
        let (bottom, right) = requested.end();
        let start = requested.start();
        let has_header = header.unwrap_or(range.is_none() && filter.is_some());
        let area = if has_header {
            if requested.rows() == 1 {
                return Err(invalid("no data rows after the header"));
            }
            Rect::new(
                Address::new(crate::RowIndex::new(start.row().get() + 1)?, start.column()),
                bottom,
                right,
            )?
        } else {
            requested
        };
        if keys.len() > crate::table::MAX_SORT_CONDITIONS {
            return Err(invalid("Excel supports at most 64 sort keys"));
        }
        for (i, &(column, _)) in keys.iter().enumerate() {
            if column < start.column() || column.get() >= right {
                return Err(invalid("sort column outside the selected range"));
            }
            if keys[..i].iter().any(|k| k.0 == column) {
                return Err(invalid("duplicate sort column"));
            }
        }
        let mut table = None;
        let tables = sheet.tables()?;
        for part in &tables {
            let t = part.table();
            if overlaps(t.range()?, area) {
                let data = t
                    .data_range()?
                    .ok_or_else(|| refused("the table has no data rows"))?;
                if data != area || table.is_some() {
                    return Err(Error::PartialTableSort(data));
                }
                table = Some(part);
            }
        }
        // A saved state describes the last sort. Edits since then can have
        // changed the order, including edits in the same transaction.
        let previous = if let Some(part) = table {
            part.table()
                .sort_state
                .as_ref()
                .and_then(crate::sort::SortState::row_keys)
        } else {
            sheet.sort_state().ok().flatten().and_then(|s| s.row_keys())
        };
        let same = previous.filter(|(saved, old)| {
            old == keys && (*saved == area || header.is_none() && state::matches(requested, *saved))
        });
        let area = same.as_ref().map_or(area, |(saved, _)| *saved);
        for pivot in &sheet.pivot_reports()? {
            if overlaps(Rect::from_a1(&pivot.table.location_ref)?, area) {
                return Err(refused("cannot sort a pivot table result"));
            }
        }
        let mut prior = prior;
        let order = Order::new(
            &sheet,
            area,
            keys,
            book.date_system(),
            prior.as_mut().map(|(p, context)| (*p, &mut **context)),
        )?;
        if same.is_some() && !order.changed() {
            return Ok(false);
        }
        let mut bytes = raw::worksheet::edit::sort::reorder(xml, &sheet, requested, &order)?;
        let mut skipped = false;
        if order.changed() {
            if memchr::memmem::find(&bytes, b"hyperlink").is_some()
                || memchr::memmem::find(&bytes, b"dataValidation").is_some()
            {
                bytes = order.references(&bytes)?;
            }
            order.notes(staged, &uri)?;
            // Drawing edits stage only after all marker splices are ready.
            // An unreadable drawing stays intact and gets one warning.
            skipped = order
                .drawings(self, staged, &sheet, &uri, range)
                .unwrap_or(true);
            let main = guard::owner(self.opc())?;
            staged.replace_blob(main.partname(), raw::recalc::invalidate(main.blob())?)?;
            crate::workbook::edit::drop_chain(book, staged)?;
        }
        // Preserve unmodelled sort attributes when only the rows changed.
        if same.is_none() {
            if let Some(part) = table {
                state::table(staged, &uri, part.relationship_id(), area, keys)?;
            } else {
                let filtered = filter
                    .is_some_and(|f| f.union(area) == f && f.start().row() < area.start().row());
                bytes = state::write(&bytes, area, keys, false, filtered)?;
            }
        }
        staged.replace_blob(&uri, bytes)?;
        if order.changed() {
            crate::workbook::edit::arrays::invalidate_parts(
                book,
                staged,
                crate::workbook::edit::arrays::Event::Sort(position, area, &|row| {
                    order.destination(row)
                }),
            )?;
            if let Some((_, context)) = prior {
                // Preserve the exact permutation used by the worksheet writer.
                // Keys move with their formula even when the text is translated.
                context.permutation = Some(std::sync::Arc::new((position, area, order.sources)));
            }
        }
        Ok(skipped)
    }
}
