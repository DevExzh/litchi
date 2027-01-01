//! Edit whole lines in BIFF12 streams without serializing the cell values.

mod effect;
mod formulas;
mod parameters;
mod policy;
use policy::Stream;
mod records;
mod reorder;
mod results;
use results::Effects;
pub use results::{FormulaResult, OutdatedResult, ResultCell};

use super::{
    Edit, Encoder, Error, Limits, Records, Result, column_slot, emit, height, kind, read_u32_le_at,
    row_slot, width,
};
use crate::binary_index::is_cell_kind;
use crate::package::formula::Context;
use crate::part_edit::{LinkPolicy, exclusively_owned};
use litchi_core::edit::RefusalKind;
use litchi_sheet::{COLUMNS, ROWS};

/// One new row or column.
#[derive(Debug, Default, Clone, Copy)]
pub struct Line {
    /// Row height in twips or column width in 256ths of a character.
    pub size: Option<u16>,
    /// Hide this line.
    pub hidden: bool,
    /// For rows, the number of explicit blank cells starting in column A.
    pub cells: u32,
}

#[cold]
fn refused(reason: &'static str) -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "edit worksheet grid",
        reason,
    )
}

#[cold]
fn blocked(part: &str, reason: &str) -> Error {
    Error::GridDependency {
        reason: format!("{reason} in {part}").into_boxed_str(),
        placement: false,
    }
}

#[cold]
fn split() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "edit worksheet grid",
        "the edit would split a referenced range",
    )
}

fn outside() -> Error {
    refused("the edit would move content outside the worksheet")
}

/// A record ends before one of its coordinates.
#[derive(Debug)]
struct Short;

impl From<Short> for Error {
    #[cold]
    fn from(_: Short) -> Self {
        Self::InvalidFormat("short worksheet coordinate")
    }
}

// A worksheet edit reads and writes coordinates in dozens of places. One
// copy of the bounds checks and a small error keep the record loop small.
#[inline(never)]
fn get(data: &[u8], at: usize) -> std::result::Result<u32, Short> {
    read_u32_le_at(data, at).map_err(|_error| Short)
}

#[inline(never)]
fn put(data: &mut [u8], at: usize, value: u32) -> Result<()> {
    data.get_mut(at..at + 4)
        .ok_or(Short)?
        .copy_from_slice(&value.to_le_bytes());
    Ok(())
}

/// Append the spans of the cells in these columns to a row header.
#[inline(never)]
fn spans(header: &mut Vec<u8>, columns: &[u32]) -> Result<()> {
    let mut set = std::collections::BTreeSet::new();
    for &column in columns {
        set.insert(column);
    }
    crate::cell_values::worksheet::append_spans(header, Some(&set))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Action {
    Insert,
    Delete,
    Move(u32),
}

struct Shift<'a> {
    rows: bool,
    at: u32,
    count: u32,
    sheet: usize,
    limits: Limits,
    context: &'a Context,
    action: Action,
    /// Whether the lines to delete have no content.
    blank: bool,
}

impl Edit {
    /// Insert consecutive blank rows or columns before zero-based position `at`.
    ///
    /// # Errors
    /// Refuses out-of-grid content or dependencies that cannot move together.
    pub fn insert_lines(
        &mut self,
        sheet: usize,
        rows: bool,
        at: u32,
        lines: &[Line],
    ) -> Result<()> {
        let count = u32::try_from(lines.len()).map_err(|_error| outside())?;
        self.shift(sheet, rows, at, count, Action::Insert, lines)
            .map(|_| ())
    }

    /// Delete a consecutive interval at a zero-based position.
    ///
    /// # Errors
    /// Refuses a dependency that cannot be shifted or removed safely.
    pub fn delete_lines(&mut self, sheet: usize, rows: bool, at: u32, count: u32) -> Result<bool> {
        self.shift(sheet, rows, at, count, Action::Delete, &[])
    }

    /// Move one row or column to its zero-based final position on the same sheet.
    ///
    /// # Errors
    /// Refuses a move that would split a range or separate dependent records.
    pub fn move_line(&mut self, sheet: usize, rows: bool, at: u32, to: u32) -> Result<bool> {
        if to >= if rows { ROWS } else { COLUMNS } {
            return Err(outside());
        }
        self.shift(sheet, rows, at, 1, Action::Move(to), &[])
    }

    fn shift(
        &mut self,
        sheet: usize,
        rows: bool,
        at: u32,
        count: u32,
        action: Action,
        lines: &[Line],
    ) -> Result<bool> {
        let book = self.staged.workbook()?;
        let mut shift = Shift {
            rows,
            action,
            at,
            count,
            sheet,
            limits: self.staged.raw_limits(),
            context: &book.formula_context,
            blank: false,
        };
        if !self.outdated.is_empty() {
            return Err(refused("store the outdated formula results first"));
        }
        if count == 0
            || count > shift.limit().saturating_sub(at)
            || lines.iter().any(|line| {
                line.cells > if rows { COLUMNS } else { 0 }
                    || !rows && line.size.is_some_and(|v| v > 255 * 256)
            })
        {
            return Err(outside());
        }
        // A run of blank cells can exceed the part or history ceiling even
        // though each row fits individually. Check the lower bound up front.
        let bytes = lines.iter().fold(0usize, |n, line| {
            n.saturating_add(19 + 10 * line.cells as usize)
        });
        if bytes > crate::cell_values::Limits::DEFAULT.source_bytes()
            || self
                .options
                .max_snapshot_bytes_value()
                .is_some_and(|n| bytes > n)
        {
            return Err(refused(
                "inserted lines exceed the worksheet or history limit",
            ));
        }
        let mut candidate = self.clone();
        let uri = self.staged.worksheet(sheet)?;
        let data = self.staged.blob(&uri)?;
        // BrtShrFmla starts with AB 03. An insertion or move on a sheet
        // without that record needs no preliminary record walk.
        if action == Action::Delete || memchr::memmem::find(data, &[0xab, 3]).is_some() {
            let (blank, expand) = shift.groups(data)?;
            shift.blank = blank;
            if !expand.is_empty() {
                let cells = crate::cell_values::workbook::read_with_limits_and_leniency(
                    self.staged.opc(),
                    &uri,
                    book.semantic_limits().cell_values_value(),
                    book.leniency(),
                )?;
                candidate
                    .staged
                    .replace_worksheet(&uri, cells.into_draft().expand_shared(&expand)?)?;
            }
        }
        let changed = shift.apply(&mut candidate, lines)?;
        if changed {
            *self = candidate;
        }
        Ok(changed)
    }
}

/// Content types whose parts refer to cells and cannot be shifted yet.
static LINKED: [&str; 8] = [
    "chart",
    "pivot",
    "revisionLog",
    "slicer",
    "macrosheet",
    "dialogsheet",
    "tableSingleCells",
    "controlproperties",
];

impl Shift<'_> {
    fn limit(&self) -> u32 {
        if self.rows { ROWS } else { COLUMNS }
    }

    fn removed(&self, n: u32) -> bool {
        self.action == Action::Delete && (self.at..self.at + self.count).contains(&n)
    }

    // Check the requested band before a formula on any sheet can mask
    // the range that the caller must include.
    fn groups(&self, data: &[u8]) -> Result<(bool, Vec<usize>)> {
        let mut row = 0;
        let mut blank = self.action == Action::Delete;
        let mut expand = Vec::new();
        for record in Records::new(data, self.limits) {
            let r = record?;
            match r.kind() {
                kind::ROW_HDR => row = get(r.payload(), 0)?,
                kind::CELL_BLANK => {},
                k if is_cell_kind(k)
                    && self.removed(if self.rows { row } else { get(r.payload(), 0)? }) =>
                {
                    blank = false;
                },
                k @ (kind::ARR_FMLA | kind::TABLE | kind::SHR_FMLA) => {
                    let area = crate::formula::Range::parse_binary(r.payload(), self.limits)?;
                    let (a, b) = if self.rows {
                        (area.row_first, area.row_last)
                    } else {
                        (area.col_first, area.col_last)
                    };
                    let overlaps = match self.action {
                        Action::Delete => a < self.at + self.count && b >= self.at,
                        Action::Insert => a < self.at && b >= self.at,
                        Action::Move(to) => {
                            a != b && ((a..=b).contains(&self.at) || (a..=b).contains(&to))
                        },
                    };
                    // Expand only if members need different translations.
                    // A changed result alone can keep its shared formula.
                    if k == kind::SHR_FMLA
                        && (overlaps
                            || self
                                .formulas(
                                    k,
                                    &mut r.payload().to_vec(),
                                    true,
                                    self.point(a).ok() == Some(a),
                                    &Effects::default(),
                                )
                                .is_err())
                    {
                        expand.push(r.offset());
                    }
                    if self.action == Action::Delete
                        && overlaps
                        && k != kind::SHR_FMLA
                        && !(self.removed(a) && self.removed(b))
                    {
                        return Err(crate::cell_values::worksheet::partial_result_group(
                            area,
                            k == kind::TABLE,
                        ));
                    }
                },
                _ => {},
            }
        }
        Ok((blank, expand))
    }

    #[inline(never)]
    fn interval(&self, a: u32, b: u32) -> Result<Option<(u32, u32)>> {
        if let Action::Move(to) = self.action {
            let (lo, hi) = (self.at.min(to), self.at.max(to));
            if b < lo || hi < a || (a <= lo && b >= hi) {
                return Ok(Some((a, b)));
            }
            if a == b && a == self.at {
                return Ok(Some((to, to)));
            }
            if a < lo || b > hi || (a..=b).contains(&self.at) {
                return Err(split());
            }
            return Ok(Some(if to > self.at {
                (a - 1, b - 1)
            } else {
                (a + 1, b + 1)
            }));
        }
        Ok(litchi_sheet::grid::interval(
            (a, b),
            self.at,
            self.count,
            self.action == Action::Insert,
            &[],
        ))
    }

    fn sheet_name(&self) -> &str {
        let name = self.context.worksheet_names.get(self.sheet);
        name.map_or("", String::as_str)
    }

    /// Whether an area given by its first and last row and column gets another
    /// address.
    fn moves(&self, (top, left, bottom, right): (u32, u32, u32, u32)) -> bool {
        let (a, b) = if self.rows {
            (top, bottom)
        } else {
            (left, right)
        };
        let whole = a == 0 && b == self.limit() - 1;
        !whole && self.interval(a, b).ok().flatten() != Some((a, b))
    }

    #[inline(never)]
    fn point(&self, n: u32) -> Result<u32> {
        self.interval(n, n)?
            .map(|p| p.0)
            .filter(|&p| p < self.limit())
            .ok_or_else(outside)
    }

    fn apply(&self, edit: &mut Edit, lines: &[Line]) -> Result<bool> {
        let staged = &mut edit.staged;
        let owner = staged.worksheet(self.sheet)?;
        let main = staged.opc().main_document_part()?.partname().clone();
        // Name the pivot table, because its parts say little to a user.
        let book = staged.workbook()?;
        for (i, name) in self.context.worksheet_names.iter().enumerate() {
            if let Ok(mut reports) = book.iter_pivot_reports(i, Default::default())
                && let Some(report) = reports.next()
            {
                let table = report.map_or_else(|_| String::new(), |r| r.table.name);
                return Err(blocked(
                    name,
                    &format!("cannot shift the source or layout of pivot table {table:?}"),
                ));
            }
        }
        let mut queries = Vec::new();
        let mut tables = Vec::new();
        for rel in staged.opc().get_part(&owner)?.rels().iter() {
            match rel.reltype().rsplit('/').next().unwrap_or_default() {
                "printerSettings" | "hyperlink" | "xlBinaryIndex" => {},
                "queryTable" if !rel.is_external() => {
                    let uri = rel.target_partname()?;
                    let part = staged.opc().get_part(&uri)?;
                    let ordinal = self
                        .query_output(part.content_type(), part.blob())?
                        .ok_or_else(|| {
                            blocked(uri.as_str(), "use Excel to move the query output")
                        })?;
                    queries.push(ordinal);
                },
                "table" => {
                    let table = rel.target_partname()?;
                    if staged.opc().get_part(&table)?.content_type()
                        != "application/vnd.ms-excel.table"
                    {
                        return Err(refused("unrecognized table part"));
                    }
                    tables.push(table);
                },
                _ => {
                    return Err(blocked(
                        rel.target_partname()?.as_str(),
                        "cannot shift a linked worksheet object",
                    ));
                },
            }
        }
        let mut connections = None;
        let mut parts = Vec::new();
        let sheet = self.sheet_name();
        let moves = |area| self.moves(area);
        for part in staged.opc().iter_parts() {
            let uri = part.partname();
            let content = part.content_type();
            if litchi_spreadsheet_drawing::grid::is_drawing(content, uri.as_str()) {
                litchi_spreadsheet_drawing::grid::drawing(staged.blob(uri)?, false, sheet, &moves)
                    .map_err(|reason| blocked(uri.as_str(), reason))?;
            }
            if let Some(link) =
                litchi_spreadsheet_drawing::grid::moved_link(part.rels(), sheet, &moves)
            {
                return Err(blocked(
                    uri.as_str(),
                    &format!("cannot shift the target of the internal link {link:?}"),
                ));
            }
            if content == crate::volatile_dependencies::CONTENT_TYPE {
                return Err(refused("cannot shift volatile dependency references"));
            }
            let worksheet = content == "application/vnd.ms-excel.worksheet";
            if worksheet || uri == &main || content == "application/vnd.ms-excel.table" {
                let local =
                    uri.is_equivalent_to(&owner) || tables.iter().any(|t| t.is_equivalent_to(uri));
                parts.push((uri.clone(), worksheet, local));
            } else if content == crate::package::connections::package::CONNECTIONS_CONTENT_TYPE {
                connections = Some(uri.clone());
            } else if LINKED.iter().any(|k| content.contains(k)) {
                return Err(blocked(
                    uri.as_str(),
                    "cannot shift references in a chart, pivot, revision or linked object",
                ));
            }
        }
        if !parts.iter().any(|(_, ws, local)| *ws && *local) {
            return Err(refused("unrecognized worksheet part"));
        }
        let mut changed = false;
        if let Some(uri) = connections
            && let Some(output) = self.parameters(staged.blob(&uri)?)?
        {
            changed = staged.replace_blob(&uri, output)?;
        }
        let mut effects = Effects::default();
        for uri in &tables {
            for record in Records::new(staged.blob(uri)?, self.limits) {
                let r = record?;
                if r.kind() == kind::BEGIN_LIST {
                    let p = r.payload();
                    let first = get(p, if self.rows { 0 } else { 8 })?;
                    if self.point(first).ok() != Some(first) {
                        effects.tables.push(get(p, 20)?);
                    }
                    break;
                }
            }
        }
        // The names come first, because the cells can depend on them.
        if let Some(book) = parts.iter().position(|(uri, ..)| uri == &main) {
            parts.swap(0, book);
        }
        let mut sheets = Vec::new();
        for i in 0..self.context.worksheet_names.len() {
            if let Ok(uri) = staged.worksheet(i) {
                sheets.push((uri, i));
            }
        }
        let mut tables = Vec::new();
        for (uri, ws, local) in parts {
            if ws {
                effects.sheet = sheets
                    .iter()
                    .find(|(s, _)| s.is_equivalent_to(&uri))
                    .ok_or_else(|| refused("unrecognized worksheet part"))?
                    .1;
            }
            let data = staged.blob(&uri)?;
            let stream = if ws {
                Stream::Sheet
            } else if uri == main {
                Stream::Book
            } else {
                Stream::Table
            };
            let mut out = if stream == Stream::Book {
                let out = self.names(data, &mut effects, uri.as_str())?;
                for &index in &queries {
                    if effects
                        .names
                        .get(index)
                        .is_none_or(|name| name.area != Some(true) || name.changed)
                    {
                        return Err(refused(
                            "keep part of the query output or remove the query in Excel",
                        ));
                    }
                }
                out
            } else {
                self.rewrite(data, local, &mut effects, lines, stream, uri.as_str())?
            };
            if ws && local {
                match self.action {
                    Action::Insert => out = self.insert(&out, lines)?,
                    Action::Delete => {
                        super::outline_max(
                            &mut out,
                            self.limits,
                            if self.rows {
                                kind::ROW_HDR
                            } else {
                                kind::COL_INFO
                            },
                        )?;
                    },
                    Action::Move(to) => self.reorder(&mut out, to)?,
                }
            }
            changed |= out != data;
            if out != data {
                if !exclusively_owned(staged.opc(), [&uri], LinkPolicy::Exclusive)? {
                    return Err(refused("cannot shift a shared workbook part"));
                }
                if (ws || matches!(stream, Stream::Table)) && !edit.copied.contains(&uri) {
                    edit.copied.push(uri.clone());
                }
                if ws {
                    staged.replace_worksheet(&uri, out)?;
                } else {
                    staged.replace_blob(&uri, out)?;
                }
            }
            if matches!(stream, Stream::Table) {
                tables.push(uri);
            }
        }
        if changed {
            if effects.strings {
                let book = staged.workbook()?;
                staged.recount_strings(&book)?;
            }
            if effects.any() {
                self.spread(edit, &sheets, &tables, &main, &mut effects)?;
                edit.outdated = self.outdated(effects);
            }
            let mut calc = edit.staged.workbook()?.calc().clone();
            calc.set_opt(crate::calc::Opts::FULL_ON_LOAD, true)?;
            edit.set_workbook_settings(None, Some(&calc))?;
            edit.remove_calculation_chain()?;
        }
        Ok(changed)
    }

    fn insert(&self, data: &[u8], lines: &[Line]) -> Result<Vec<u8>> {
        let slot = if self.rows {
            row_slot(data, self.limits, self.at)?
        } else {
            column_slot(data, self.limits, self.at)?
                .ok_or_else(|| refused("cannot insert into overlapping columns"))?
        };
        let mut out = Vec::with_capacity(data.len());
        out.extend_from_slice(&data[..slot.span.start]);
        let mut writer = Encoder::new(&mut out, self.limits);
        if slot.wrap {
            writer.write_record(kind::BEGIN_COL_INFOS, &[])?;
        }
        let mut end = slot.span.start;
        let split = if !self.rows && !slot.payload.is_empty() {
            let col: [u8; 18] = slot
                .payload
                .try_into()
                .map_err(|_error| refused("unexpected column layout"))?;
            let first = get(&col, 0)?;
            if first < self.at {
                emit(&mut writer, col, first, self.at - 1)?;
            }
            end = slot.span.end;
            Some(col)
        } else {
            None
        };
        for (i, line) in (self.at..).zip(lines) {
            if self.rows {
                let mut header = [0; 17];
                put(&mut header, 0, i)?;
                height(&mut header, line.size, slot.default)?;
                if line.hidden {
                    header[11] |= 16;
                }
                let mut bytes = header[..13].to_vec();
                spans(&mut bytes, &(0..line.cells).collect::<Vec<_>>())?;
                writer.write_record(kind::ROW_HDR, &bytes)?;
                for n in 0..line.cells {
                    let mut cell = [0; 8];
                    put(&mut cell, 0, n)?;
                    writer.write_record(kind::CELL_BLANK, &cell)?;
                }
            } else {
                let mut col = [0; 18];
                width(&mut col, line.size, slot.default, true);
                col[16] |= u8::from(line.hidden);
                emit(&mut writer, col, i, i)?;
            }
        }
        if let Some(col) = split
            && self.at + self.count < COLUMNS
        {
            emit(&mut writer, col, self.at + self.count, get(&col, 4)?)?;
        }
        if slot.wrap {
            writer.write_record(kind::END_COL_INFOS, &[])?;
        }
        out.extend_from_slice(&data[end..]);
        Ok(out)
    }
}
