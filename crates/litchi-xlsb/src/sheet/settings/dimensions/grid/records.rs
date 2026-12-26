//! Shift addresses in worksheet records while preserving the original framing.

use super::policy::{Role, Stream, role};
use super::{Action, Line};
use super::{Encoder, Records, Result, Shift, get, is_cell_kind, kind, outside, put, refused};
use crate::cell_values::worksheet::append_spans;
use crate::raw::Kind;

#[cold]
fn unhandled(part: &str, k: Kind) -> super::Error {
    super::blocked(part, &format!("cannot shift BIFF12 record {}", k.get()))
}

impl Shift<'_> {
    #[cold]
    fn obstacle(&self, error: super::Error, k: Kind, p: &[u8], part: &str) -> super::Error {
        let super::Error::Refused(reason) = error else {
            return error;
        };
        let sheet = self
            .context
            .worksheet_names
            .get(self.sheet)
            .map_or("", String::as_str);
        let what = match k {
            kind::BEGIN_LIST => "a table ",
            kind::BEGIN_A_FILTER => "an auto-filter",
            kind::SHR_FMLA => "a shared formula",
            kind::ARR_FMLA => "an array formula",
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

    pub(super) fn rewrite(
        &self,
        data: &[u8],
        local: bool,
        strings: &mut i64,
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
                kind::H_LINK
                    if crate::hyperlinks::Hyperlink::parse(p, self.limits)?
                        .location
                        .is_some() =>
                {
                    return Err(refused("cannot shift internal hyperlink targets"));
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
                        if deleted_row || !self.rows && self.removed(get(p, 0)?) {
                            content_changed = true;
                            *strings += i64::from(k == kind::CELL_ISST);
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
                let mut cols = std::collections::BTreeSet::new();
                for next in Records::new(&data[end..], self.limits) {
                    let cell = next?;
                    if matches!(cell.kind(), kind::ROW_HDR | kind::END_SHEET_DATA) {
                        break;
                    }
                    if is_cell_kind(cell.kind()) {
                        let col = get(cell.payload(), 0)?;
                        if !self.removed(col) {
                            cols.insert(self.point(col)?);
                        }
                    }
                }
                let suffix = (get(p, 13)? as usize).saturating_mul(8).saturating_add(17);
                let mut header = p[..13].to_vec();
                append_spans(&mut header, Some(&cols))?;
                header.extend_from_slice(p.get(suffix..).ok_or_else(outside)?);
                if header != p {
                    Encoder::new(&mut out, self.limits).write_record(k, &header)?;
                    continue;
                }
            }
            out.extend_from_slice(&data[r.offset()..end]);
            let offset = out.len() - p.len();
            let bytes = &mut out[offset..];
            self.formulas(k, bytes, local)
                .map_err(|error| self.obstacle(error, k, p, part))?;
            if local {
                if let Err(error) = self.adjust(k, bytes, row_break) {
                    return Err(self.obstacle(error, k, p, part));
                }
                if !matches!(k, kind::SEL | kind::BEGIN_WS_VIEW) {
                    content_changed |= bytes != p;
                }
                match k {
                    kind::WS_DIM => dimension = Some(offset..out.len()),
                    kind::ROW_HDR => row = get(bytes, 0)?,
                    k if is_cell_kind(k) => include(row, get(bytes, 0)?),
                    kind::SHR_FMLA | kind::ARR_FMLA => include(get(bytes, 4)?, get(bytes, 12)?),
                    _ => {},
                }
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

// A whole-column aggregate and a transitive dependent can have identical
// tokens before and after a deletion. Without a complete dependency graph,
// mark every worksheet formula pending, preserving its expression and flags.
pub(super) fn invalidate(
    data: &mut Vec<u8>,
    limits: crate::raw::Limits,
    mode: crate::calc::Mode,
) -> Result<()> {
    let mut out = Vec::new();
    let mut from = 0;
    let mut records = Records::new(data, limits);
    while let Some(r) = records.next() {
        let r = r?;
        let p = r.payload();
        let flags = match r.kind() {
            kind::FMLA_STRING => 12usize.saturating_add((get(p, 8)? as usize).saturating_mul(2)),
            kind::FMLA_NUM => 16,
            kind::FMLA_BOOL | kind::FMLA_ERROR => 9,
            _ => continue,
        };
        if mode == crate::calc::Mode::Manual {
            return Err(refused(
                "switch to automatic calculation before shifting formulas",
            ));
        }
        let tail = p
            .get(flags..)
            .filter(|s| s.len() >= 2)
            .ok_or_else(outside)?;
        out.extend_from_slice(&data[from..r.offset()]);
        // BrtFmlaError carries #GETTING_DATA and GrbitFmla.fAlwaysCalc.
        Encoder::new(&mut out, limits).write_header(kind::FMLA_ERROR, 9 + tail.len())?;
        out.extend_from_slice(&p[..8]);
        out.extend_from_slice(&[0x2b, tail[0] | 2]);
        out.extend_from_slice(&tail[1..]);
        from = records.offset();
    }
    if from != 0 {
        out.extend_from_slice(&data[from..]);
        *data = out;
    }
    Ok(())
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
                rows,
                sheet: 0,
                limits,
                context: &context,
            };
            assert_eq!(
                shift
                    .rewrite(&source, true, &mut 0, &[], Stream::Sheet, "sheet.bin")
                    .unwrap(),
                source
            );
            let delete = Shift {
                action: Action::Delete,
                at: 1,
                ..shift
            };
            let updated = delete
                .rewrite(&source, true, &mut 0, &[], Stream::Sheet, "sheet.bin")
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
                    .rewrite(&opaque, true, &mut 0, &[], Stream::Sheet, "sheet.bin")
                    .is_err()
            );
            let mut bad = Vec::new();
            Encoder::new(&mut bad, limits)
                .write_record(Kind::new(7000).unwrap(), &[0; 4])
                .unwrap();
            assert!(
                shift
                    .rewrite(&bad, true, &mut 0, &[], Stream::Sheet, "sheet.bin")
                    .is_err()
            );
        }
    }
}
