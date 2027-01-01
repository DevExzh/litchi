//! Find the formulas whose stored results an edit of whole lines can change.
//!
//! A formula that still reads the same cells in the same order keeps its
//! result. The others, and everything that reads them, need a new one.
#![allow(
    clippy::wildcard_enum_match_arm,
    reason = "only the tokens that name cells matter here; the shift refuses unknown ones"
)]

mod values;
mod what_if;

use super::effect::{ANCHOR, Name, OFFSET, future, is_own_name};
use super::{Action, Edit, Encoder, Error, Records, Result, Shift, get, kind, outside, refused};
use crate::cell_values::CellError;
use crate::cell_values::scalar_sst::is_unsupported_cell_family;
use crate::formula::{BinaryOperator, Parser, TableColumns, TableRowType, Token, ptg_types};
use crate::package::formula::SupportingLink;
use crate::sheet::settings::table::references::formulas;
use litchi_opc::PackURI;
use std::collections::BTreeSet;
use std::ops::Range;

/// A formula cell: zero-based tab, row and column.
pub type ResultCell = (usize, u32, u32);

/// A formula whose stored result an edit of whole lines made outdated.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct OutdatedResult {
    /// The cell of the formula.
    pub cell: ResultCell,
    /// The same cell before the edit.
    pub former: ResultCell,
    /// The formula was already marked to be recalculated when the workbook
    /// opens, so its stored result says nothing.
    pub is_marked: bool,
}

/// The result to store with a formula.
#[derive(Debug, Clone, PartialEq)]
pub enum FormulaResult {
    /// A finite number.
    Number(f64),
    /// A logical value.
    Boolean(bool),
    /// An error value.
    Error(CellError),
    /// Text.
    Text(String),
}

/// What an edit changes besides the addresses in its parts.
#[derive(Default)]
pub(super) struct Effects {
    /// Whether a shared string lost a cell.
    pub(super) strings: bool,
    /// Tab whose stream is read.
    pub(super) sheet: usize,
    pub(super) names: Vec<Name>,
    /// The names as read by the current pass over the workbook part.
    pub(super) found: Vec<Name>,
    /// Tables of the edited sheet that change their place.
    pub(super) tables: Vec<u32>,
    /// Whether a formula can show the text of others, and the formulas whose
    /// text the edit changed.
    pub(super) shows_text: bool,
    texts: BTreeSet<u64>,
    /// Formulas that need a new result, see [`pack`].
    cells: BTreeSet<u64>,
    /// Formulas that are recalculated when the workbook opens.
    marked: BTreeSet<u64>,
}

impl Shift<'_> {
    /// Where a cell was before the edit.
    fn former(&self, (sheet, mut row, mut column): ResultCell) -> ResultCell {
        let line = if self.rows { &mut row } else { &mut column };
        let n = *line;
        if sheet == self.sheet {
            *line = match self.action {
                Action::Insert if n >= self.at => n.saturating_sub(self.count),
                Action::Delete if n >= self.at => n + self.count,
                Action::Move(to) if n == to => self.at,
                Action::Move(to) if (self.at..to).contains(&n) => n + 1,
                Action::Move(to) if n > to && n <= self.at => n - 1,
                _ => n,
            };
        }
        (sheet, row, column)
    }

    /// The noted formulas by tab, row and column.
    pub(super) fn outdated(&self, effects: Effects) -> Vec<OutdatedResult> {
        let mut cells: Vec<_> = (effects.cells.iter())
            .map(|&packed| {
                let cell = unpack(packed);
                OutdatedResult {
                    cell,
                    former: self.former(cell),
                    is_marked: effects.marked.contains(&packed),
                }
            })
            .collect();
        cells.sort_unstable_by_key(|v| v.cell);
        cells
    }

    /// Add every formula that reads a cell or name with a new result.
    pub(super) fn spread(
        &self,
        edit: &mut Edit,
        sheets: &[(PackURI, usize)],
        tables: &[PackURI],
        book: &PackURI,
        effects: &mut Effects,
    ) -> Result<()> {
        let mut graph = Graph::default();
        for uri in tables {
            for record in Records::new(edit.staged.blob(uri)?, self.limits) {
                let r = record?;
                if r.kind() != kind::BEGIN_LIST {
                    continue;
                }
                let p = r.payload();
                let id = get(p, 20)?;
                if let Some(t) = self.context.tables.iter().find(|t| t.table_id() == id) {
                    graph.tables.push((
                        id,
                        t.sheet_index(),
                        [get(p, 0)?, get(p, 4)?, get(p, 8)?, get(p, 12)?],
                    ));
                }
                break;
            }
        }
        self.collect(edit.staged.blob(book)?, usize::MAX, &mut graph, effects)?;
        for (uri, sheet) in sheets {
            self.collect(edit.staged.blob(uri)?, *sheet, &mut graph, effects)?;
        }
        graph.spread(effects);
        let mut pending = Effects::default();
        for node in &graph.nodes {
            if node.dirty
                && let Target::Block((s, r, c)) = node.target
            {
                pending.cells.insert(pack(s, r, c));
            }
        }
        if !pending.cells.is_empty() {
            edit.discard_blocks(pending, effects)?;
        }
        if graph.opaque && !effects.cells.is_empty() {
            // The values of reserved cell records are unknown here, so a
            // calculation would read them as empty cells. Leave every
            // affected formula to Excel.
            edit.outdated = self.outdated(Effects {
                cells: std::mem::take(&mut effects.cells),
                ..Effects::default()
            });
            edit.write_results(None)?;
        }
        Ok(())
    }

    fn collect(
        &self,
        data: &[u8],
        sheet: usize,
        graph: &mut Graph,
        effects: &mut Effects,
    ) -> Result<()> {
        /// Bit fAlwaysCalc of GrbitFmla, [MS-XLSB] 2.5.97.3.
        const ALWAYS_CALC: u8 = 2;
        let mut row = 0;
        let mut names = 0;
        let mut column = 0;
        let mut shared = std::collections::HashMap::new();
        for record in Records::new(data, self.limits) {
            let r = record?;
            let (k, p) = (r.kind(), r.payload());
            let mut home = sheet;
            let target = match k {
                kind::ROW_HDR => {
                    row = get(p, 0)?;
                    continue;
                },
                kind::TABLE => {
                    let table = graph.what_if(sheet, p, self.limits)?;
                    let (r, c) = table.outputs.top_left();
                    graph.reads_areas(Target::Block((sheet, r, c)), table.inputs);
                    continue;
                },
                kind::NAME => {
                    home = get(p, 5)? as usize;
                    names += 1;
                    Target::Name(names - 1)
                },
                // The preceding formula owns the definition, even if a
                // shared range has a hole at its top left.
                kind::SHR_FMLA => Target::Cell((sheet, row, column)),
                kind::ARR_FMLA => Target::Block((sheet, row, column)),
                kind::FMLA_NUM | kind::FMLA_STRING | kind::FMLA_BOOL | kind::FMLA_ERROR => {
                    column = get(p, 0)?;
                    let flags = flags_at(k, p)?.and_then(|at| p.get(at));
                    if flags.is_some_and(|flags| flags & ALWAYS_CALC != 0) {
                        effects.marked.insert(pack(sheet, row, column));
                    }
                    Target::Cell((sheet, row, column))
                },
                k => {
                    graph.opaque |= is_unsupported_cell_family(k);
                    continue;
                },
            };
            let (areas, used) = (graph.areas.len(), graph.names.len());
            if matches!(target, Target::Block(_)) {
                // Include the anchor so a changed definition alone also
                // invalidates the group, even with no remaining inputs.
                graph.areas.push((sheet, sheet, [row, row, column, column]));
            }
            let (mut all, mut text) = (false, false);
            for [tokens, extra] in formulas(k, p, self.limits)? {
                let (mut body, mut extra) = (&p[tokens], &p[extra]);
                if body.is_empty() {
                    continue;
                }
                // Resolve offsets at actual members. Treating a relative
                // template as reading every cell erases unrelated caches.
                if k == kind::SHR_FMLA {
                    shared.insert((row, column), (body, extra));
                } else if body[0] == ptg_types::PTG_EXP {
                    let (r, c) = (get(body, 1)?, get(extra, 0)?);
                    if effects.cells.contains(&pack(sheet, r, c)) {
                        effects.cells.insert(pack(sheet, row, column));
                        continue;
                    }
                    let Some(&definition) = shared.get(&(r, c)) else {
                        continue;
                    };
                    (body, extra) = definition;
                }
                let parsed =
                    Parser::with_base_cell_and_extra(body, extra, row, column, self.limits)
                        .parse_spanned()?;
                for (i, (token, _)) in parsed.iter().enumerate() {
                    all |= Self::stretches(&parsed[..=i])
                        || match self.named_sheet(&parsed[..=i]) {
                            Some(Some(sheet)) => {
                                let all = [0, litchi_sheet::ROWS - 1, 0, litchi_sheet::COLUMNS - 1];
                                graph.areas.push((sheet, sheet, all));
                                false
                            },
                            Some(None) => true,
                            None => Self::reads(self.context, token, home, row, k, graph),
                        };
                    text |= future(self.context, token) == Some("FORMULATEXT");
                }
            }
            if all || graph.areas.len() > areas || graph.names.len() > used {
                graph.nodes.push(Node {
                    target,
                    areas: areas..graph.areas.len(),
                    names: used..graph.names.len(),
                    all,
                    text,
                    visible: false,
                    dirty: false,
                });
            }
        }
        Ok(())
    }

    /// Record what a token reads. Returns true if that is not known.
    fn reads(
        context: &crate::package::formula::Context,
        token: &Token,
        home: usize,
        row: u32,
        k: crate::raw::Kind,
        graph: &mut Graph,
    ) -> bool {
        let (sheet, area, relative) = match *token {
            Token::CellRef {
                row,
                col,
                row_relative,
                col_relative,
            } => (None, [row, row, col, col], row_relative || col_relative),
            Token::AreaRef {
                row_first,
                row_last,
                col_first,
                col_last,
                row_first_relative,
                row_last_relative,
                col_first_relative,
                col_last_relative,
            } => (
                None,
                [row_first, row_last, col_first, col_last],
                row_first_relative || row_last_relative || col_first_relative || col_last_relative,
            ),
            Token::CellRef3d {
                sheet_index,
                row,
                col,
                row_relative,
                col_relative,
            } => (
                Some(sheet_index),
                [row, row, col, col],
                row_relative || col_relative,
            ),
            Token::AreaRef3d {
                sheet_index,
                row_first,
                row_last,
                col_first,
                col_last,
                row_first_relative,
                row_last_relative,
                col_first_relative,
                col_last_relative,
            } => (
                Some(sheet_index),
                [row_first, row_last, col_first, col_last],
                row_first_relative || row_last_relative || col_first_relative || col_last_relative,
            ),
            Token::Name(_) => {
                if future(context, token) == Some(ANCHOR) {
                    return true;
                }
                return token.name_ordinal().map(|n| graph.names.push(n)).is_none();
            },
            Token::ExternalName { sheet_index, .. } => {
                return is_own_name(context, sheet_index);
            },
            Token::TableReference(ref t) => {
                if t.external.is_some() || t.invalid {
                    return false;
                }
                let Some(&(_, sheet, mut area)) = t
                    .list_index
                    .and_then(|id| graph.tables.iter().find(|v| v.0 == id))
                else {
                    return true;
                };
                if t.row_type == Some(TableRowType::Current) && k != kind::NAME {
                    area[..2].fill(row);
                }
                let first = area[2];
                match t.columns {
                    Some(TableColumns::One(n)) => area[2..].fill(first + u32::from(n)),
                    Some(TableColumns::Range { first: a, last: b }) => {
                        area[2] = first + u32::from(a);
                        area[3] = first + u32::from(b);
                    },
                    _ => {},
                }
                graph.areas.push((sheet, sheet, area));
                return false;
            },
            Token::BinaryOp(BinaryOperator::Range)
            | Token::Function { index: OFFSET, .. }
            | Token::Unknown(_)
            | Token::PivotName(_) => return true,
            _ => return false,
        };
        // An offset from the cell that uses the name.
        if relative && k == kind::NAME {
            return true;
        }
        let (a, b) = match sheet {
            None => (home, home),
            Some(index) => {
                let Some(xti) = context.external_sheets.get(usize::from(index)) else {
                    return true;
                };
                match context.supporting_links.get(xti.external_link as usize) {
                    Some(SupportingLink::SameSheet) => (home, home),
                    Some(SupportingLink::SelfWorkbook) => {
                        let (Ok(a), Ok(b)) = (
                            usize::try_from(xti.first_sheet),
                            usize::try_from(xti.last_sheet),
                        ) else {
                            // A reference to a deleted tab is an error value.
                            return false;
                        };
                        (a.min(b), a.max(b))
                    },
                    Some(SupportingLink::ExternalWorkbook(_)) => return false,
                    _ => return true,
                }
            },
        };
        graph.areas.push((a, b, area));
        false
    }
}

enum Target {
    Cell(ResultCell),
    Block(ResultCell),
    Name(usize),
}

struct Node {
    target: Target,
    areas: Range<usize>,
    names: Range<usize>,
    /// It may read any cell.
    all: bool,
    /// It shows the text of a formula it names.
    text: bool,
    visible: bool,
    dirty: bool,
}

/// Every formula with what it reads: first and last tab with rows and columns.
#[derive(Default)]
struct Graph {
    // A name with one fixed area can be an endpoint or an OFFSET base.
    bounds: Vec<Option<(usize, usize, [u32; 4])>>,
    // Name, table, date or visibility changes need not edit a stored cell.
    other_inputs: bool,
    // A worksheet has cell records whose values are not decoded.
    opaque: bool,
    // Keep visibility separate from value changes. SUM and SUBTOTAL
    // may read the same name but only one observes hidden rows.
    hidden_names: Vec<bool>,
    nodes: Vec<Node>,
    areas: Vec<(usize, usize, [u32; 4])>,
    names: Vec<usize>,
    tables: Vec<(u32, usize, [u32; 4])>,
}

impl Graph {
    fn reads_areas(&mut self, target: Target, areas: Range<usize>) {
        self.nodes.push(Node {
            target,
            areas,
            names: 0..0,
            all: false,
            text: false,
            visible: false,
            dirty: false,
        });
    }

    /// Formulas mostly read cells above or below them, so passes in both
    /// directions soon reach the end of a chain.
    fn spread(&mut self, effects: &mut Effects) {
        const PASSES: usize = 64;
        let cells = &mut effects.cells;
        let texts = &effects.texts;
        for pass in 0..=PASSES {
            let mut changed = false;
            let count = self.nodes.len();
            for i in 0..count {
                let node = &mut self.nodes[if pass % 2 == 0 { i } else { count - 1 - i }];
                if node.dirty {
                    continue;
                }
                let hidden = !self.hidden_names.is_empty()
                    && (node.visible || matches!(node.target, Target::Name(_)))
                    && self.names[node.names.clone()]
                        .iter()
                        .any(|&n| self.hidden_names.get(n).copied().unwrap_or(true));
                if hidden
                    && let Target::Name(n) = node.target
                    && let Some(mark) = self.hidden_names.get_mut(n)
                    && !*mark
                {
                    *mark = true;
                    changed = true;
                }
                node.dirty = node.visible && hidden || pass == PASSES
                    || node.all && (self.other_inputs || !cells.is_empty())
                    || self.names[node.names.clone()]
                        .iter()
                        .any(|&n| effects.names.get(n).is_none_or(|n| n.changed))
                    || self.areas[node.areas.clone()]
                        .iter()
                        .any(|&(a, b, area)| {
                            meets(cells, a, b, area) || node.text && meets(texts, a, b, area)
                        })
                    // A name can stand for any formula.
                    || node.text && !texts.is_empty() && node.names.len() > 1;
                if !node.dirty {
                    continue;
                }
                changed = true;
                match node.target {
                    Target::Name(n) => {
                        if let Some(name) = effects.names.get_mut(n) {
                            name.changed = true;
                        }
                    },
                    Target::Cell((s, r, c)) => {
                        cells.insert(pack(s, r, c));
                    },
                    Target::Block(_) => {},
                }
            }
            if !changed {
                break;
            }
        }
    }
}

fn meets(
    cells: &BTreeSet<u64>,
    first: usize,
    last: usize,
    [top, bottom, left, right]: [u32; 4],
) -> bool {
    let mut from = pack(first, top, left);
    while let Some(&cell) = cells.range(from..).next() {
        let (s, r, c) = unpack(cell);
        if s > last {
            return false;
        }
        from = if c < left {
            pack(s, top, left)
        } else if c > right {
            pack(s + 1, top, left)
        } else if r < top {
            pack(s, top, c)
        } else if r > bottom {
            pack(s, top, c + 1)
        } else {
            return true;
        };
    }
    false
}

/// A cell as one number, ordered by tab, column and row, because an area has
/// few columns but many rows.
fn pack(sheet: usize, row: u32, column: u32) -> u64 {
    ((sheet as u64) << 34) + (u64::from(column) << 20) + u64::from(row)
}

fn unpack(cell: u64) -> ResultCell {
    (
        (cell >> 34) as usize,
        cell as u32 & 0xf_ffff,
        (cell >> 20) as u32 & 0x3fff,
    )
}

impl Effects {
    /// Note a formula that needs a new result.
    pub(super) fn insert(&mut self, row: u32, column: u32) {
        self.cells.insert(pack(self.sheet, row, column));
    }

    /// Note a formula with a new text.
    pub(super) fn rewrote(&mut self, row: u32, column: u32) {
        self.texts.insert(pack(self.sheet, row, column));
    }

    /// Whether other formulas can depend on what changed.
    pub(super) fn any(&self) -> bool {
        !self.cells.is_empty() || !self.texts.is_empty() || self.names.iter().any(|n| n.changed)
    }
}

/// The offset of the flags in a record of a formula cell, `None` for others.
fn flags_at(k: crate::raw::Kind, p: &[u8]) -> Result<Option<usize>> {
    Ok(match k {
        kind::FMLA_STRING => Some(12usize.saturating_add((get(p, 8)? as usize).saturating_mul(2))),
        kind::FMLA_NUM => Some(16),
        kind::FMLA_BOOL | kind::FMLA_ERROR => Some(9),
        _ => None,
    })
}

#[cold]
fn result_error(names: &[String], (sheet, row, column): ResultCell, differs: bool) -> Error {
    let sheet = names.get(sheet).map_or("", String::as_str);
    let cell =
        litchi_sheet::Cell::at(row, column).map_or_else(|_| String::new(), |c| c.to_string());
    let why = if differs {
        "whose stored result differs from the one calculated here; refresh the stored results first if they are out of date"
    } else {
        "which cannot be calculated here"
    };
    Error::GridDependency {
        reason: format!("the edit changes the result of the formula in {sheet}!{cell}, {why}")
            .into_boxed_str(),
        placement: false,
    }
}

impl Edit {
    /// Formulas whose stored results the edit of whole lines made outdated.
    ///
    /// Give each a new result with [`Self::store_results`] before committing.
    #[must_use]
    pub fn outdated_results(&self) -> &[OutdatedResult] {
        &self.outdated
    }

    /// The refusal for one of [`Self::outdated_results`] that cannot be
    /// calculated, or whose result before the edit `differs` from the stored one.
    #[must_use]
    pub fn result_error(&self, outdated: OutdatedResult, differs: bool) -> Error {
        match self.staged.workbook() {
            Ok(book) => result_error(
                &book.formula_context.worksheet_names,
                outdated.former,
                differs,
            ),
            Err(error) => error,
        }
    }

    /// The edited package with its outdated results, to calculate them.
    ///
    /// # Errors
    /// Returns an error if the edited workbook is not valid.
    pub fn preview(&self) -> Result<crate::Package> {
        Ok(self.staged.clone().commit()?.0)
    }

    /// Store one result for each of [`Self::outdated_results`], in that order.
    ///
    /// # Errors
    /// Names the first formula without a result and changes nothing.
    pub fn store_results(&mut self, results: &[Option<FormulaResult>]) -> Result<()> {
        if results.len() != self.outdated.len() {
            return Err(refused("one result is needed for each outdated formula"));
        }
        self.write_results(Some(results))
    }

    // BIFF12 has no absent result field. An empty string and fAlwaysCalc
    // request a fresh result, as for a newly authored formula.
    fn write_results(&mut self, values: Option<&[Option<FormulaResult>]>) -> Result<()> {
        let mut results = self
            .outdated
            .iter()
            .enumerate()
            .map(|(i, v)| (v, values.and_then(|r| r[i].as_ref())))
            .peekable();
        let mut parts = Vec::new();
        while let Some(sheet) = results.peek().map(|(v, _)| v.cell.0) {
            let uri = self.staged.worksheet(sheet)?;
            let data = self.staged.blob(&uri)?;
            let limits = self.staged.raw_limits();
            let mut out = Vec::with_capacity(data.len());
            let (mut from, mut row) = (0, 0);
            let mut records = Records::new(data, limits);
            while let Some(record) = records.next() {
                let r = record?;
                let p = r.payload();
                if r.kind() == kind::ROW_HDR {
                    row = get(p, 0)?;
                }
                if !crate::binary_index::is_cell_kind(r.kind()) {
                    continue;
                }
                let cell = (sheet, row, get(p, 0)?);
                let Some((outdated, result)) = results.next_if(|(v, _)| v.cell == cell) else {
                    continue;
                };
                let header = p.get(..8).ok_or_else(outside)?;
                let Some(flags) = flags_at(r.kind(), p)? else {
                    // BrtTable outputs have no GrbitFmla. Preserve their
                    // cell headers, including formatting, until Excel recalculates.
                    out.extend_from_slice(&data[from..r.offset()]);
                    Encoder::new(&mut out, limits).write_record(kind::CELL_BLANK, header)?;
                    from = records.offset();
                    continue;
                };
                let mut value = header.to_vec();
                let k = match result {
                    Some(FormulaResult::Number(n)) if n.is_finite() => {
                        // Neither a negative zero nor a subnormal number is stored.
                        let n = if n.is_normal() { *n } else { 0.0 };
                        value.extend_from_slice(&n.to_le_bytes());
                        kind::FMLA_NUM
                    },
                    Some(FormulaResult::Boolean(v)) => {
                        value.push(u8::from(*v));
                        kind::FMLA_BOOL
                    },
                    Some(FormulaResult::Error(e)) => {
                        value.push(e.code());
                        kind::FMLA_ERROR
                    },
                    Some(FormulaResult::Text(text))
                        if text.encode_utf16().count()
                            <= crate::cell_values::worksheet::MAX_CELL_STRING_UNITS =>
                    {
                        value
                            .extend_from_slice(&(text.encode_utf16().count() as u32).to_le_bytes());
                        value.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
                        kind::FMLA_STRING
                    },
                    None if values.is_none() => {
                        value.extend_from_slice(&0u32.to_le_bytes());
                        kind::FMLA_STRING
                    },
                    _ => return Err(self.result_error(*outdated, false)),
                };
                value.extend_from_slice(p.get(flags..).ok_or_else(outside)?);
                if values.is_none() {
                    value[12] |= 2;
                }
                out.extend_from_slice(&data[from..r.offset()]);
                Encoder::new(&mut out, limits).write_record(k, &value)?;
                from = records.offset();
            }
            if results.peek().is_some_and(|(v, _)| v.cell.0 == sheet) {
                return Err(refused("a formula with an outdated result is missing"));
            }
            out.extend_from_slice(&data[from..]);
            parts.push((uri, out));
        }
        for (uri, out) in parts {
            self.staged.replace_worksheet(&uri, out)?;
        }
        self.outdated.clear();
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn areas_meet_only_the_cells_inside_them() {
        let (row, column) = (litchi_sheet::ROWS - 1, litchi_sheet::COLUMNS - 1);
        let mut effects = Effects::default();
        effects.insert(row, column);
        effects.insert(4, 7);
        effects.sheet = 2;
        effects.insert(3, 0);
        let all = [0, row, 0, column];
        for (first, last, area, want) in [
            (0, 0, [row, row, column, column], true),
            (0, 0, [0, row - 1, 8, column], false),
            (0, 0, [4, 4, 0, 7], true),
            (0, 0, [5, row, 0, column - 1], false),
            (0, 1, [3, 3, 0, 0], false),
            (0, 2, [3, 3, 0, 0], true),
            (1, 1, all, false),
            (3, 9, all, false),
        ] {
            assert_eq!(
                meets(&effects.cells, first, last, area),
                want,
                "{first} {last} {area:?}"
            );
        }
        let cells: BTreeSet<_> = effects.cells.into_iter().map(unpack).collect();
        assert_eq!(
            Vec::from_iter(cells),
            [(0, 4, 7), (0, row, column), (2, 3, 0)]
        );
    }
}
