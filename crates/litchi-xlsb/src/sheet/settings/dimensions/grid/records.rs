//! Shift addresses in worksheet records while preserving the original framing.

use super::policy::{Role, Stream, role};
use super::results::Effects;
use super::{Action, Line};
use super::{
    Encoder, Records, Result, Shift, get, is_cell_kind, kind, outside, put, refused, spans,
};
use crate::cell_values::scalar_sst::is_unsupported_cell_family;
use crate::raw::Kind;

#[cold]
fn unhandled(part: &str, k: Kind) -> super::Error {
    super::blocked(part, &format!("cannot shift BIFF12 record {}", k.get()))
}

impl Shift<'_> {
    #[cold]
    fn reserved_row(&self, row: u32) -> super::Error {
        super::Error::GridDependency {
            reason: format!("row {} of {} has a reserved cell record. Resave the sheet in Excel before changing those cells", row.saturating_add(1), self.sheet_name()).into_boxed_str(),
            placement: !self.rows,
        }
    }

    #[cold]
    fn obstacle(
        &self,
        error: super::Error,
        k: Kind,
        p: &[u8],
        part: &str,
        tab: usize,
    ) -> super::Error {
        let super::Error::Refused(reason) = error else {
            return error;
        };
        // A formula group on another tab can read the edited one.
        let tab = match k {
            kind::SHR_FMLA | kind::ARR_FMLA => tab,
            _ => self.sheet,
        };
        let sheet = (self.context.worksheet_names.get(tab)).map_or("", String::as_str);
        let what = match k {
            kind::BEGIN_LIST => "a table ",
            kind::BEGIN_A_FILTER => "an auto-filter",
            kind::SHR_FMLA => "a shared formula",
            kind::ARR_FMLA => "an array formula",
            kind::TABLE => "a what-if table",
            kind::MERGE_CELL => "a merge",
            kind::H_LINK => "a hyperlink",
            _ => return super::blocked(part, reason.reason()),
        };
        let Ok(range) = crate::formula::Range::parse_binary(p, self.limits) else {
            return error;
        };
        let mut name = "";
        if k == kind::BEGIN_LIST
            && let Ok(id) = get(p, 20)
            && let Some(t) = self
                .context
                .tables
                .iter()
                .find(|t| t.table_id() == id && t.sheet_index() == self.sheet)
        {
            name = t.display_name();
        }
        let reference = range.to_a1();
        let split = reason.kind() == litchi_core::edit::RefusalKind::UnsupportedTarget;
        let location = format_args!("{what}{name} at {sheet}!{reference} in {part}");
        let message = if split {
            format!("cannot split {location}")
        } else {
            format!("{} ({location})", reason.reason())
        };
        super::Error::GridDependency {
            reason: message.into_boxed_str(),
            placement: split,
        }
    }

    /// The target of a hyperlink to cells of this workbook that move.
    fn moved_target(&self, p: &[u8]) -> Result<Option<String>> {
        let link = crate::hyperlinks::Hyperlink::parse(p, self.limits)?;
        // The place in another file has a relationship.
        Ok(link.location.filter(|target| {
            link.r_id.is_empty()
                && litchi_spreadsheet_drawing::grid::is_moved(target, self.sheet_name(), &|area| {
                    self.moves(area)
                })
        }))
    }

    #[inline(never)]
    fn range(&self, p: &mut [u8], offset: usize, rigid: bool) -> Result<()> {
        let (a, b) = (get(p, offset)?, get(p, offset + 4)?);
        if a > b || b >= self.limit() {
            return Err(outside());
        }
        if a == 0 && b == self.limit() - 1 && !rigid {
            return Ok(());
        }
        let (first, last) = self
            .interval(a, b)?
            .ok_or_else(|| refused("cannot delete an entire dependent range"))?;
        if rigid
            && (last - first != b - a
                || matches!(self.action,Action::Move(to) if a<=self.at.min(to) && b>=self.at.max(to)))
        {
            return Err(super::split());
        }
        if last >= self.limit() {
            return Err(outside());
        }
        put(p, offset, first)?;
        put(p, offset + 4, last)
    }

    fn ranges(&self, p: &mut [u8], at: usize) -> Result<()> {
        for i in 0..get(p, at)? as usize {
            self.range(p, at + 4 + i * 16 + if self.rows { 0 } else { 8 }, false)?;
        }
        Ok(())
    }

    #[inline(never)]
    fn address(&self, p: &mut [u8], at: usize) -> Result<()> {
        let n = get(p, at)?;
        put(p, at, self.point(n)?)
    }

    #[inline(never)]
    fn view_point(&self, p: &mut [u8], at: usize) -> Result<()> {
        if self.removed(get(p, at)?) {
            put(p, at, self.at)
        } else {
            self.address(p, at)
        }
    }

    fn adjust(&self, k: Kind, p: &mut [u8], row_break: bool) -> Result<()> {
        let axis = if self.rows { 0 } else { 4 };
        match k {
            kind::ROW_HDR if self.rows => self.address(p, 0)?,
            k if !self.rows && is_cell_kind(k) => self.address(p, 0)?,
            kind::COL_INFO if !self.rows => self.range(p, 0, false)?,
            kind::MERGE_CELL | kind::H_LINK => {
                self.range(p, axis * 2, self.action != Action::Insert)?
            },
            kind::PANE if self.action != Action::Insert => {
                return Err(refused("cannot remove or move lines under frozen panes"));
            },
            kind::BRK if matches!(self.action, Action::Move(_)) => {
                return Err(refused("cannot reorder page breaks"));
            },

            kind::BEGIN_LIST | kind::SHR_FMLA | kind::ARR_FMLA | kind::BEGIN_A_FILTER => {
                self.range(p, axis * 2, true)?
            },
            kind::BEGIN_COND_FORMATTING => self.ranges(p, 8)?,
            kind::D_VAL => self.ranges(p, 4)?,
            // The destination follows the single FRTSqref header. Its
            // source range is a separate formula, possibly on another tab.
            kind::SPARKLINE => self.range(p, 16 + axis * 2, true)?,

            kind::CELL_WATCH => self.address(p, axis)?,
            kind::BRK if row_break == self.rows => self.address(p, 0)?,
            kind::BRK => self.range(p, 4, false)?,
            kind::SEL => {
                self.view_point(p, 4 + axis)?;
                for i in 0..get(p, 16)? as usize {
                    let at = 20 + i * 16 + axis * 2;
                    let (a, b) = (get(p, at)?, get(p, at + 4)?);
                    if self.removed(a) && self.removed(b) {
                        put(p, at, self.at)?;
                        put(p, at + 4, self.at)?;
                    } else {
                        self.range(p, at, false)?;
                    }
                }
            },
            kind::WS_PROP if get(p, 11 + axis)? != u32::MAX => self.address(p, 11 + axis)?,
            kind::BEGIN_WS_VIEW
                if get(p, 6 + axis)? != 0
                    && (self.action != Action::Insert || get(p, 6 + axis)? != self.at) =>
            {
                self.view_point(p, 6 + axis)?
            },
            kind::PANE => {
                if p.len() < 29 || p[28] & 3 == 0 {
                    return Err(refused("cannot shift split panes"));
                }
                let at = if self.rows { 8 } else { 0 };
                let n = litchi_core::binary::read_f64_le_at(p, at)?;
                if n > f64::from(self.at) {
                    p[at..at + 8].copy_from_slice(&(n + f64::from(self.count)).to_le_bytes());
                }
                if get(p, 16 + axis)? > self.at {
                    self.address(p, 16 + axis)?;
                }
            },
            kind::SHEET_PROTECTION if get(p, 2)? == 0 => {},
            kind::SHEET_PROTECTION
            | kind::SHEET_PROTECTION_ISO
            | kind::RANGE_PROTECTION
            | kind::RANGE_PROTECTION_ISO
            | kind::RANGE_PROTECTION14
            | kind::RANGE_PROTECTION_ISO14 => {
                return Err(refused("cannot shift protected rows or columns"));
            },
            kind::BEGIN_USER_SH_VIEWS
            | kind::BEGIN_SCEN_MAN
            | kind::BEGIN_SORT_STATE
            | kind::BEGIN_SORT_COND
            | kind::BEGIN_CELL_IGNORE_ECS
            | kind::BEGIN_CELL_IGNORE_ECS14
            | kind::BEGIN_SMART_TAGS
            | kind::DRAWING
            | kind::LEGACY_DRAWING => {
                return Err(refused(
                    "cannot shift custom views, scenarios, sorting, error checks, objects or drawings",
                ));
            },
            _ => {},
        }
        Ok(())
    }

    // BrtTable precedes its stored results. The bordering row and column
    // hold the input values and formulas, outside the result rectangle.
    fn move_table(&self, data: &mut [u8]) -> Result<()> {
        let axis = if self.rows { 0 } else { 4 };
        let flags = *data.get(32).ok_or_else(outside)?;
        let header = get(data, 2 * axis)?.checked_sub(1).ok_or_else(outside)?;
        if self.removed(header) {
            return Err(refused(
                "cannot remove the headings of a surviving what-if table",
            ));
        }
        self.range(data, 2 * axis, true)?;
        if self.point(header)? + 1 != get(data, 2 * axis)? {
            return Err(super::split());
        }
        // Only live inputs are references. Excel retains the former
        // coordinates of deleted inputs and reserves the unused pair.
        for (offset, live) in [(16, flags & 4 == 0), (24, flags & 10 == 2)] {
            if live {
                if self.removed(get(data, offset + axis)?) {
                    return Err(refused(
                        "change the what-if table input before deleting its cell",
                    ));
                }
                self.address(data, offset + axis)?;
            }
        }
        Ok(())
    }

    pub(super) fn rewrite(
        &self,
        data: &[u8],
        local: bool,
        effects: &mut Effects,
        lines: &[Line],
        stream: Stream,
        part: &str,
    ) -> Result<Vec<u8>> {
        // BrtWsDim uses A1 for an empty sheet. Derive the new extent
        // from the surviving cells, so that placeholder never moves.
        let mut dimension = None;
        let mut extent = [litchi_sheet::ROWS, 0, litchi_sheet::COLUMNS, 0];
        let mut include = |row: u32, col: u32| {
            extent[0] = extent[0].min(row);
            extent[1] = extent[1].max(row);
            extent[2] = extent[2].min(col);
            extent[3] = extent[3].max(col);
        };
        let mut row = 0;
        let mut header = None;
        let mut row_stays = true;
        let mut anchor = 0;
        let mut content_changed = self.action == Action::Insert;
        let mut out = Vec::with_capacity(data.len());
        let mut row_break = false;
        let mut in_data = false;
        let mut alternate = false;
        let mut deleted_row = false;
        let mut prefix = None;
        let mut columns = None;
        let mut records = Records::new(data, self.limits);
        while let Some(record) = records.next() {
            let r = record?;
            let k = r.kind();
            let p = r.payload();
            let end = records.offset();
            let context = if in_data { Stream::Data } else { stream };
            if k == kind::ROW_HDR && in_data {
                header = Some(p);
            }
            if in_data && is_unsupported_cell_family(k) {
                if local {
                    let row_header = header.ok_or(super::Short)?;
                    let count = get(row_header, 13)? as usize;
                    let first = match self.action {
                        Action::Move(to) => self.at.min(to),
                        Action::Insert | Action::Delete => self.at,
                    };
                    // Only the row header identifies the possible columns of
                    // an opaque cell. Never infer a column from its payload.
                    if deleted_row || count == 0 || count > 16 {
                        return Err(self.reserved_row(get(row_header, 0)?));
                    }
                    for n in 0..count {
                        let (a, b) = (get(row_header, 17 + n * 8)?, get(row_header, 21 + n * 8)?);
                        if a > b || b >= litchi_sheet::COLUMNS || !self.rows && b >= first {
                            return Err(self.reserved_row(get(row_header, 0)?));
                        }
                        include(row, a);
                        include(row, b);
                    }
                }
                prefix = None;
                out.extend_from_slice(&data[r.offset()..end]);
                continue;
            }
            if in_data && matches!(k, kind::TABLE | kind::ARR_FMLA) {
                let axis = if self.rows { 0 } else { 8 };
                if local && self.removed(get(p, axis)?) && self.removed(get(p, axis + 4)?) {
                    content_changed = true;
                    continue;
                }
                if k == kind::TABLE {
                    out.extend_from_slice(&data[r.offset()..end]);
                    if local {
                        let start = out.len() - p.len();
                        self.move_table(&mut out[start..])
                            .map_err(|error| self.obstacle(error, k, p, part, effects.sheet))?;
                        content_changed |= &out[start..] != p;
                    }
                    continue;
                }
            }
            // A scenario can supply values to the same input cells. Move
            // BrtSlc coordinates but keep the values and formats unchanged.
            if context == Stream::Sheet
                && ((k == kind::BEGIN_SCEN_MAN && p.len() == 8 && get(p, 4)? == u32::MAX)
                    || k.get() == 504)
            {
                out.extend_from_slice(&data[r.offset()..end]);
                if local && k.get() == 504 {
                    let start = out.len() - p.len();
                    let axis = if self.rows { 0 } else { 4 };
                    if self.removed(get(p, axis)?) {
                        return Err(refused(
                            "change the scenario input before deleting its cell",
                        ));
                    }
                    self.address(&mut out[start..], axis)?;
                    content_changed |= &out[start..] != p;
                }
                continue;
            }
            match role(context, k) {
                Role::Unknown | Role::Unsupported => return Err(unhandled(part, k)),
                Role::Metadata if k.get() == 3072 && (!alternate || p.len() != 16) => {
                    return Err(unhandled(part, k));
                },
                Role::Metadata | Role::Address => {},
            }
            match k {
                kind::AC_BEGIN => alternate = true,
                kind::AC_END => alternate = false,
                kind::BEGIN_SHEET_DATA => in_data = true,
                kind::END_SHEET_DATA => in_data = false,
                kind::BEGIN_RW_BRK | kind::BEGIN_COL_BRK => row_break = k == kind::BEGIN_RW_BRK,
                kind::H_LINK => {
                    if let Some(target) = self.moved_target(p)? {
                        let reason =
                            format!("cannot shift the target of the internal link {target:?}");
                        return Err(super::blocked(part, &reason));
                    }
                },
                kind::SPARKLINE
                    if !matches!(get(p, 0)?, 2 | 6) || get(p, 4)? != 1 || get(p, 12)? != 1 =>
                {
                    return Err(refused("cannot shift this sparkline destination"));
                },
                kind::BEGIN_SPARKLINE_GROUP if !matches!(get(p, 0)?, 0 | 4) => {
                    return Err(refused("cannot shift this sparkline group"));
                },
                _ => {},
            }
            if local && self.action != Action::Insert {
                match k {
                    kind::CELL_META | kind::VALUE_META if in_data => {
                        return Err(refused("cannot detach cell metadata"));
                    },
                    kind::BEGIN_COL_INFOS if !self.rows => {
                        columns = Some((out.len(), out.len() + end - r.offset()))
                    },
                    kind::END_COL_INFOS if !self.rows => {
                        if let Some((begin, after)) = columns.take()
                            && after == out.len()
                        {
                            out.truncate(begin);
                            continue;
                        }
                    },
                    kind::COL_INFO if !self.rows => {
                        if self.removed(get(p, 0)?) && self.removed(get(p, 4)?) {
                            content_changed = true;
                            continue;
                        }
                    },
                    kind::AC_BEGIN if in_data => prefix = Some(out.len()),
                    kind::AC_END | kind::RW_DESCENT => {},
                    kind::ROW_HDR => {
                        deleted_row = self.rows && self.removed(get(p, 0)?);
                        if deleted_row {
                            content_changed = true;
                            if let Some(from) = prefix.take() {
                                out.truncate(from);
                            }
                            continue;
                        }
                        prefix = None;
                    },
                    k if is_cell_kind(k) => {
                        // A block between cells does not start the next row.
                        prefix = None;
                        if deleted_row || !self.rows && self.removed(get(p, 0)?) {
                            content_changed = true;
                            effects.strings |= k == kind::CELL_ISST;
                            continue;
                        }
                    },
                    kind::BEGIN_SHEET_DATA | kind::SHR_FMLA | kind::ARR_FMLA => prefix = None,
                    _ if in_data => {
                        return Err(refused("cannot detach an opaque record from a row"));
                    },
                    _ => prefix = None,
                }
            }
            if local && !self.rows && k == kind::ROW_HDR {
                row = get(p, 0)?;
                let mut cols = Vec::new();
                let mut reserved = false;
                let mut moved = false;
                for next in Records::new(&data[end..], self.limits) {
                    let cell = next?;
                    if matches!(cell.kind(), kind::ROW_HDR | kind::END_SHEET_DATA) {
                        break;
                    }
                    if is_unsupported_cell_family(cell.kind()) {
                        reserved = true;
                    }
                    if is_cell_kind(cell.kind()) {
                        let col = get(cell.payload(), 0)?;
                        if !self.removed(col) {
                            let shifted = self.point(col)?;
                            moved |= col != shifted;
                            cols.push(shifted);
                        } else {
                            moved = true;
                        }
                    }
                }
                if reserved {
                    if moved {
                        return Err(self.reserved_row(row));
                    }
                    out.extend_from_slice(&data[r.offset()..end]);
                    continue;
                }
                let suffix = (get(p, 13)? as usize).saturating_mul(8).saturating_add(17);
                let mut header = p[..13].to_vec();
                spans(&mut header, &cols)?;
                header.extend_from_slice(p.get(suffix..).ok_or_else(outside)?);
                if header != p {
                    Encoder::new(&mut out, self.limits).write_record(k, &header)?;
                    continue;
                }
            }
            out.extend_from_slice(&data[r.offset()..end]);
            let offset = out.len() - p.len();
            let bytes = &mut out[offset..];
            let still = !local
                || (matches!(k, kind::SHR_FMLA | kind::ARR_FMLA) && {
                    let first = get(p, if self.rows { 0 } else { 8 })?;
                    self.point(first).ok() == Some(first)
                })
                || is_cell_kind(k)
                    && if self.rows {
                        row_stays
                    } else {
                        let column = get(p, 0)?;
                        self.point(column)? == column
                    };
            let affected = self
                .formulas(k, bytes, local, still, effects)
                .map_err(|error| self.obstacle(error, k, p, part, effects.sheet))?;
            if local {
                if let Err(error) = self.adjust(k, bytes, row_break) {
                    return Err(self.obstacle(error, k, p, part, effects.sheet));
                }
                if !matches!(k, kind::SEL | kind::BEGIN_WS_VIEW) {
                    content_changed |= bytes != p;
                }
                match k {
                    kind::WS_DIM => dimension = Some(offset..offset + p.len()),
                    kind::ROW_HDR => {
                        row = get(bytes, 0)?;
                        row_stays = row == get(p, 0)?;
                    },
                    k if is_cell_kind(k) => include(row, get(bytes, 0)?),
                    kind::SHR_FMLA | kind::ARR_FMLA => include(get(bytes, 4)?, get(bytes, 12)?),
                    _ => {},
                }
            } else if k == kind::ROW_HDR {
                row = get(bytes, 0)?;
            }
            if effects.shows_text && is_cell_kind(k) && (affected.text || affected.group) {
                effects.rewrote(row, get(bytes, 0)?);
            }
            match k {
                kind::NAME => effects.found.push(affected),
                kind::SHR_FMLA | kind::ARR_FMLA if affected.changed => {
                    effects.insert(row, anchor);
                },
                _ if affected.group => anchor = get(bytes, 0)?,
                k if affected.changed && is_cell_kind(k) => {
                    effects.insert(row, get(bytes, 0)?);
                },
                _ => {},
            }
        }
        if let Some(span) = dimension {
            if !content_changed {
                // A selection change alone must not make an empty move succeed.
                out.clear();
                out.extend_from_slice(data);
                return Ok(out);
            }
            for (row, line) in (self.at..).zip(lines) {
                if line.cells != 0 {
                    include(row, 0);
                    include(row, line.cells - 1);
                }
            }
            if extent[0] == litchi_sheet::ROWS {
                extent = [0; 4];
            }
            for (i, n) in extent.into_iter().enumerate() {
                put(&mut out[span.clone()], 4 * i, n)?;
            }
        }
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::package::formula::Context;
    use crate::raw::Limits;

    #[test]
    fn view_at_boundary_keeps_insertions_visible_and_extensions_keep_their_bytes() {
        let limits = Limits::DEFAULT;
        let mut source = Vec::new();
        let mut view = [0; 30];
        put(&mut view, 6, 3).unwrap();
        put(&mut view, 10, 3).unwrap();
        let mut writer = Encoder::new(&mut source, limits);
        writer.write_record(kind::BEGIN_WS_VIEW, &view).unwrap();
        writer.write_record(kind::FRT_BEGIN, &[0; 4]).unwrap();
        writer
            .write_record(kind::BEGIN_SPARKLINE_GROUPS, &[])
            .unwrap();
        writer.write_record(kind::FRT_END, &[]).unwrap();
        let context = Context::default();
        for rows in [true, false] {
            let shift = Shift {
                action: Action::Insert,
                at: 3,
                count: 1,
                blank: false,
                rows,
                sheet: 0,
                limits,
                context: &context,
            };
            assert_eq!(
                shift
                    .rewrite(
                        &source,
                        true,
                        &mut Effects::default(),
                        &[],
                        Stream::Sheet,
                        "sheet.bin"
                    )
                    .unwrap(),
                source
            );
            let delete = Shift {
                action: Action::Delete,
                at: 1,
                ..shift
            };
            let updated = delete
                .rewrite(
                    &source,
                    true,
                    &mut Effects::default(),
                    &[],
                    Stream::Sheet,
                    "sheet.bin",
                )
                .unwrap();
            let view = Records::new(&updated, limits).next().unwrap().unwrap();
            assert_eq!(get(view.payload(), if rows { 6 } else { 10 }).unwrap(), 2);
            let mut opaque = Vec::new();
            let mut writer = Encoder::new(&mut opaque, limits);
            writer.write_record(kind::BEGIN_SHEET_DATA, &[]).unwrap();
            writer.write_record(kind::ROW_HDR, &[0; 17]).unwrap();
            writer.write_record(Kind::new(7000).unwrap(), &[1]).unwrap();
            assert!(
                delete
                    .rewrite(
                        &opaque,
                        true,
                        &mut Effects::default(),
                        &[],
                        Stream::Sheet,
                        "sheet.bin"
                    )
                    .is_err()
            );
            let mut bad = Vec::new();
            Encoder::new(&mut bad, limits)
                .write_record(Kind::new(7000).unwrap(), &[0; 4])
                .unwrap();
            assert!(
                shift
                    .rewrite(
                        &bad,
                        true,
                        &mut Effects::default(),
                        &[],
                        Stream::Sheet,
                        "sheet.bin"
                    )
                    .is_err()
            );
        }
    }
}
