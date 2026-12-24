//! Sort worksheet records in a single package edit.

use super::{guard, splice};
use crate::part_edit::{Staged, exclusively_owned};
use crate::{Address, ColumnIndex, EditOptions, Error, Package, Rect, Result, Worksheet, raw};
use litchi_core::edit::RefusalKind;
use litchi_opc::PackURI;
use quick_xml::events::Event;
use std::ops::Range;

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
        let mut staged = Staged::new_with_options(self, "sort", options)?;
        self.apply_sort(&mut staged, position, range, keys, header)?;
        Ok(crate::opc::Commit::new(staged.commit()?))
    }

    fn apply_sort(
        &self,
        staged: &mut Staged,
        position: usize,
        range: Option<Rect>,
        keys: &[Key],
        header: Option<bool>,
    ) -> Result<()> {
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
        let previous = sheet.sort_state()?;
        if keys.is_empty() && range.is_none() {
            if let Some(state) = previous {
                if sheet.protection_details()?.protected {
                    return Err(refused("the worksheet is protected"));
                }
                let after =
                    state::write(xml, Rect::from_a1(&state.ref_range)?, keys, false, false)?;
                staged.replace_blob(&uri, after)?;
            }
            return Ok(());
        }
        let filter = if memchr::memmem::find(xml, b"autoFilter").is_some() {
            sheet
                .auto_filter()?
                .and_then(|f| f.reference)
                .map(|r| Rect::from_a1(r.as_str()))
                .transpose()?
        } else {
            None
        };
        let requested = match range {
            Some(r) => r,
            None => sheet
                .stored_extent()?
                .ok_or_else(|| refused("the sheet has no used cells"))?,
        };
        let (bottom, right) = requested.end();
        let start = requested.start();
        let has_header = header.unwrap_or(range.is_none() && filter.is_some());
        let area = if has_header && !keys.is_empty() {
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
        let equals = |state: &crate::sort::SortState| {
            state.row_keys().is_some_and(|(saved, old)| {
                old == keys
                    && (saved == area
                        || header.is_none()
                            && (range.is_none() || state::matches(requested, saved)))
            })
        };
        if previous.as_ref().is_some_and(equals) {
            return Ok(());
        }
        let mut table = None;
        for part in &sheet.tables()? {
            let t = part.table();
            if overlaps(t.range()?, area) {
                if t.sort_state.as_ref().is_some_and(equals) {
                    return Ok(());
                }
                if t.data_range()? != Some(area) || table.is_some() {
                    return Err(refused("select exactly the table's data rows"));
                }
                table = Some(PackURI::new(part.part_name()).map_err(crate::error::malformed)?);
            }
        }
        if keys.is_empty()
            && table.is_none()
            && previous.is_none_or(|s| {
                !Rect::from_a1(&s.ref_range).is_ok_and(|r| state::matches(requested, r))
            })
        {
            return Ok(());
        }
        for pivot in &sheet.pivot_reports()? {
            if overlaps(Rect::from_a1(&pivot.table.location_ref)?, area) {
                return Err(refused("cannot sort a pivot table result"));
            }
        }
        let order = Order::new(&sheet, area, keys)?;
        let mut bytes = raw::worksheet::edit::sort::reorder(xml, &sheet, requested, &order)?;
        if order.changed() {
            if memchr::memmem::find(&bytes, b"hyperlink").is_some()
                || memchr::memmem::find(&bytes, b"dataValidation").is_some()
            {
                bytes = order.references(&bytes)?;
            }
            order.notes(staged, &uri)?;
            let main = guard::owner(self.opc())?;
            staged.replace_blob(main.partname(), raw::recalc::invalidate(main.blob())?)?;
            if main
                .rels()
                .iter()
                .any(|r| r.reltype().ends_with("/calcChain"))
            {
                staged.update(|opc| crate::workbook::edit::discard_chain(book, opc))?;
            }
        }
        if let Some(name) = table {
            if !exclusively_owned(self.opc(), [&name])? {
                return Err(refused("shared table ownership"));
            }
            let after = state::write(staged.blob(&name)?, area, keys, true, false)?;
            staged.replace_blob(&name, after)?;
        } else {
            let filtered =
                filter.is_some_and(|f| f.union(area) == f && f.start().row() < area.start().row());
            bytes = state::write(&bytes, area, keys, false, filtered)?;
        }
        staged.replace_blob(&uri, bytes)?;
        Ok(())
    }
}
