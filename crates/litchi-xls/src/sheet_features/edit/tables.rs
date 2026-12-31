//! Splice one ListObject in the worksheet's contiguous FEAT11 family.
use super::{Edit, Result, merges::editable, settings::unsupported, u16_at, u32_at};
use crate::list_object::{
    CONTINUE_FRT11_RECORD_TYPE as CONTINUE, FEAT_HDR11_RECORD_TYPE as HEADER,
    FEATURE11_RECORD_TYPE as FEATURE, FEATURE12_RECORD_TYPE as FEATURE12, ISF_LIST,
    LIST12_RECORD_TYPE as LIST, ListObject, feature_header_record,
};

impl ListObject {
    /// Whether a new table can use this name in an otherwise empty workbook.
    #[must_use]
    pub fn has_valid_name(&self) -> bool {
        super::names::name_bytes(self.name()).is_ok()
    }
}

impl Edit {
    /// Append, replace or drop the BIFF records of one worksheet table.
    /// The caller supplies the original table on replacement or removal and
    /// coordinates header cells and workbook-wide name allocation separately.
    /// A replacement takes its range, captions, name, style, row visibility
    /// filter arrows and column totals from the new table. Other metadata is retained.
    ///
    /// # Errors
    ///
    /// Refuses protected sheets, stale selections and edits that would
    /// discard dependent table records.
    pub fn change_table(
        &mut self,
        sheet: usize,
        before: Option<&ListObject>,
        after: Option<&ListObject>,
    ) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let (globals, layout) = self.sheet(sheet)?;
        let bytes = &self.stream;
        let records = &layout.records;
        let list = |i: usize| u16_at(records[i].payload(bytes), 12) == ISF_LIST;
        let header = layout
            .tail()
            .find(|(i, r)| r.kind == HEADER && list(*i))
            .map(|(i, _)| i);
        let mut end = header.map_or_else(|| layout.before_rank(22, &[]), |i| i + 1);
        let mut found = None;
        let mut count = 0;
        if header.is_some() {
            while end < layout.eof() {
                let r = &records[end];
                match r.kind {
                    FEATURE | FEATURE12 if list(end) => {
                        count += 1;
                        if before.is_some_and(|t| t.id().value() == u32_at(r.payload(bytes), 39)) {
                            found = Some(end);
                        } else if found.is_some() {
                            break;
                        }
                    },
                    CONTINUE
                    | LIST
                    | super::AUTO_FILTER12
                    | super::CONTINUE_FRT12
                    | crate::sort_data::SORT_DATA_RECORD_TYPE => {},
                    _ => break,
                }
                end += 1;
            }
        }
        if let Some(t) = after
            && before.is_none_or(|old| old.name() != t.name())
        {
            super::names::name_bytes(t.name())?;
        }
        if let Some(old) = before
            && after.is_none_or(|new| {
                new.name() != old.name()
                    || new.range() != old.range()
                    || new
                        .columns()
                        .iter()
                        .map(crate::ListObjectColumn::name)
                        .ne(old.columns().iter().map(crate::ListObjectColumn::name))
            })
        {
            use crate::consolidation::{ConsolidationSource, DCON_NAME_RECORD_TYPE, parse_source};
            for r in &globals.records {
                if r.kind == DCON_NAME_RECORD_TYPE
                    && let ConsolidationSource::DefinedName { name, file } =
                        parse_source(r.kind, r.payload(bytes))?
                    && file.is_none_or(|f| f.is_self_reference())
                    && crate::sheet_name::equivalent(&name, old.name())
                {
                    return Err(unsupported(
                        "change the pivot table source before editing its source table",
                    ));
                }
            }
        }
        let mut out = Vec::new();
        let mut start = end;
        if let Some(old) = before {
            start = found.ok_or_else(|| unsupported("the worksheet table is missing"))?;
            let mut reader = crate::list_object::ListObjectCollector::new();
            let hdr = header.ok_or_else(|| unsupported("the worksheet table header is missing"))?;
            reader.feed_record(HEADER, records[hdr].payload(bytes))?;
            for r in &records[start..end] {
                reader.feed_record(r.kind, r.payload(bytes))?;
            }
            if reader.finish_counting()?.0.first() != Some(old) {
                return Err(unsupported("the worksheet table has changed"));
            }
            if let Some(t) = after
                && old.name() == t.name()
                && old.range() == t.range()
                && old.style() == t.style()
                && old.has_header_row() == t.has_header_row()
                && old.has_totals_row() == t.has_totals_row()
                && old.shows_autofilter() == t.shows_autofilter()
                && old.columns() == t.columns()
            {
                return Ok(());
            }
            if old.external_metadata().is_some()
                || old.source_metadata().is_some()
                || old.opaque_feature().is_some()
            {
                return Err(unsupported("unlink the external or mapped table first"));
            }
            if let Some(table) = after {
                let span = &records[start..end];
                if (old.range() != table.range()
                    || old.shows_autofilter() != table.shows_autofilter())
                    && span.iter().any(|r| {
                        matches!(
                            r.kind,
                            super::AUTO_FILTER12 | crate::sort_data::SORT_DATA_RECORD_TYPE
                        )
                    })
                {
                    return Err(unsupported(
                        "clear the table sort and filter criteria first",
                    ));
                }
                let following = span[1..].partition_point(|r| r.kind == CONTINUE) + 1;
                let mut feature = span[0].payload(bytes).to_vec();
                for r in &span[1..following] {
                    feature.extend_from_slice(&r.payload(bytes)[12..]);
                }
                out = old.patch_feature(table, feature)?;
                for r in &span[following..] {
                    if r.kind == LIST && old.patch_list(table, r.payload(bytes), &mut out)? {
                        continue;
                    }
                    out.extend_from_slice(&bytes[r.start..r.end]);
                }
                if old.style().is_none() && table.style().is_some() {
                    out.extend_from_slice(&table.to_list12_record_bytes()?[1]);
                }
            } else if count == 1 {
                start = hdr;
            }
        } else if let Some(table) = after {
            if header.is_none() {
                out = feature_header_record(std::slice::from_ref(table))?;
            }
            for r in table
                .to_feature_record_bytes()?
                .into_iter()
                .chain(table.to_following_record_bytes()?)
            {
                out.extend(r);
            }
        } else {
            return Err(unsupported("provide a table to add or remove"));
        }
        if start < end && out == bytes[records[start].start..records[end - 1].end] {
            return Ok(());
        }
        editable(bytes, &globals, &layout)?;
        self.replace(&layout, start, end, &out)?;
        if before.is_none()
            && let (Some(i), Some(table)) = (header, after)
        {
            let offset = records[i].start + 4 + 23;
            let id = u32_at(&self.stream, offset).max(table.id().value().saturating_add(1));
            self.stream[offset..offset + 4].copy_from_slice(&id.to_le_bytes());
        }
        self.operations = next;
        Ok(())
    }
}

/// A table has its own filter. The worksheet filter must stay outside it.
pub(super) fn check_filter(layout: &super::Sheet, bytes: &[u8], area: super::Area) -> Result<()> {
    for (_, r) in layout
        .tail()
        .filter(|(_, r)| matches!(r.kind, FEATURE | FEATURE12))
    {
        let p = r.payload(bytes);
        if u16_at(p, 12) == ISF_LIST
            && (p.len() < 35
                || u16_at(p, 19) != 1
                || area.overlaps(super::Area::new(
                    u16_at(p, 27),
                    u16_at(p, 31),
                    u16_at(p, 29),
                    u16_at(p, 33),
                )))
        {
            return Err(super::Error::Refused(litchi_core::edit::Refusal::new(
                super::RefusalKind::UnsupportedProperty,
                "range",
                "choose a worksheet filter range outside the table",
            )));
        }
    }
    Ok(())
}

impl Edit {
    /// Make the table's column records agree with edited headings and
    /// totals in the workbook this transaction started from.
    ///
    /// # Errors
    /// Refuses invalid captions or a table with dependent records.
    pub fn follow_table_cells(
        &mut self,
        sheet: usize,
        index: usize,
        cells: &[crate::cell_values::Reference],
    ) -> Result<()> {
        let base = self.base.clone();
        let book = base.reader_ref()?;
        let ws = book
            .sheets()
            .get(sheet)
            .and_then(crate::SheetMetadata::parsed_worksheet_index)
            .ok_or_else(|| unsupported("missing worksheet"))?;
        let grid = book.xls_worksheet(ws)?;
        let old = grid
            .list_objects()
            .get(index)
            .ok_or_else(|| unsupported("missing table definition"))?;
        let new = old.follow_cells(grid, cells).map_err(unsupported)?;
        self.change_table(sheet, Some(old), Some(&new))?;
        if old.has_totals_row() {
            let row = old.range().last_row();
            let mut literals = [None; 256];
            for at in cells.iter().filter(|c| c.row() == row) {
                if let Some(n) = grid
                    .get_cell(row.into(), at.column().into())
                    .and_then(crate::Cell::formula)
                    .and_then(|f| f.trim_start_matches('=').parse::<f64>().ok())
                    .filter(|n| n.is_finite())
                {
                    literals[at.column() as usize] = Some(n);
                }
            }
            // Ordinary formula writes leave a recalculation placeholder.
            // A constant has a known value even before the first recalc.
            if literals.iter().any(Option::is_some) {
                let (_, layout) = self.sheet(sheet)?;
                for record in layout.records.iter().filter(|r| r.kind == 0x0006) {
                    let p = record.payload(&self.stream);
                    if u16_at(p, 0) == row
                        && let Some(Some(n)) = literals.get(usize::from(u16_at(p, 2)))
                        && (crate::records::formula_is_pending(p)
                            || p.get(6..14) == Some(&[3, 0, 0, 0, 0, 0, 255, 255]))
                    {
                        let start = record.start + 4 + 6;
                        self.stream[start..start + 8].copy_from_slice(&n.to_le_bytes());
                    }
                }
            }
        }
        Ok(())
    }
}
