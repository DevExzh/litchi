//! Find the formulas whose stored results an edit of whole lines can change.
//!
//! A formula that still reads the same cells in the same order keeps its
//! result. The others, and everything that reads them, need a new one.
#![allow(
    clippy::wildcard_enum_match_arm,
    reason = "only the tokens that name cells matter here; the shift refuses unknown ones"
)]

use super::formulas::{Place, Use};
use super::{Action, Edit, Encoder, Error, Records, Result, Shift, get, kind, outside, refused};
use crate::cell_values::CellError;
use crate::formula::{BinaryOperator, Parser, TableColumns, TableRowType, Token, ptg_types};
use crate::package::formula::SupportingLink;
use crate::sheet::settings::table::references::formulas;
use litchi_opc::PackURI;
use std::collections::BTreeSet;
use std::ops::Range;

/// A formula cell: zero-based tab, row and column.
pub type ResultCell = (usize, u32, u32);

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

/// The effect of an edit on one formula or defined name.
#[derive(Clone, Copy, Default)]
pub(super) struct Name {
    /// It can have another meaning or result.
    pub(super) changed: bool,
    /// Whether the area it names, if any, is on the edited sheet.
    pub(super) area: Option<bool>,
}

/// What an edit changes besides the addresses in its parts.
#[derive(Default)]
pub(super) struct Effects {
    /// Shared strings that lost a cell.
    pub(super) strings: i64,
    /// Tab whose stream is read.
    pub(super) sheet: usize,
    pub(super) names: Vec<Name>,
    /// Formulas that need a new result, see [`pack`].
    cells: BTreeSet<u64>,
}

// Functions of [MS-XLS] 2.5.198.17, which [MS-XLSB] shares. The first group
// skips blank cells and ignores the order of its arguments. The second also
// pairs the cells of several areas, which must keep the same shape.
const AGGREGATES: [u16; 13] = [0, 4, 5, 6, 7, 12, 46, 169, 183, 227, 325, 326, 344];
const PAIRED: [u16; 5] = [228, 345, 482, 483, 484];
const SUMIF: u16 = 345;
const AVERAGEIF: u16 = 483;
const HLOOKUP: u16 = 101;
const VLOOKUP: u16 = 102;
/// ROW, COLUMN, OFFSET, CELL: the address itself matters.
const POSITION: [u16; 4] = [8, 9, 78, 125];
const OFFSET: u16 = 78;
const INDIRECT: u16 = 148;
/// A function named by its first operand.
const NAMED: u16 = 255;

impl Shift<'_> {
    /// Whether this edit alone, without its effect on other cells, can change
    /// what a formula returns.
    pub(super) fn affects(
        &self,
        tokens: &[(Token, Range<usize>)],
        uses: &[Use],
        names: &[Name],
        at_edit: Option<bool>,
    ) -> bool {
        let moved = uses.iter().any(|u| u.applies);
        tokens
            .iter()
            .zip(uses)
            .enumerate()
            .any(|(i, ((token, _), use_))| {
                match token {
                    Token::Function {
                        is_command: true, ..
                    } => true,
                    Token::Function {
                        index: INDIRECT, ..
                    } => true,
                    Token::Function { index, .. } if POSITION.contains(index) => {
                        moved || at_edit != Some(false)
                    },
                    Token::Function { index: NAMED, .. } => {
                        moved
                            && tokens.iter().any(|(t, _)| {
                                t.name_ordinal()
                                    .and_then(|n| self.context.defined_names.get(n))
                                    .is_some_and(|n| {
                                        n.to_ascii_uppercase().ends_with("FORMULATEXT")
                                    })
                            })
                    },
                    // The cells between two moving ends are not in any token.
                    Token::BinaryOp(BinaryOperator::Range | BinaryOperator::Intersection) => moved,
                    Token::ExternalName { sheet_index, .. } => self.is_own_name(*sheet_index),
                    Token::Name(_) => {
                        use_.picks
                            && token
                                .name_ordinal()
                                .and_then(|n| names.get(n)?.area)
                                .is_some_and(|area| at_edit != Some(area))
                    },
                    _ => match use_.place {
                        Place::Gone => true,
                        Place::Resized => !self.ignores_blanks(&tokens[i..], tokens, uses, i),
                        // One cell of the area is picked by the formula's own line.
                        Place::Kept => use_.picks && at_edit != Some(use_.applies),
                    },
                }
            })
    }

    fn is_own_name(&self, index: u16) -> bool {
        self.context
            .external_sheets
            .get(usize::from(index))
            .and_then(|x| self.context.supporting_links.get(x.external_link as usize))
            .is_none_or(|link| {
                matches!(
                    link,
                    SupportingLink::SelfWorkbook | SupportingLink::SameSheet
                )
            })
    }

    /// Whether the function that takes the area at `at` returns the same after
    /// blank lines came or went, or lines changed places, inside the area.
    fn ignores_blanks(
        &self,
        rest: &[(Token, Range<usize>)],
        tokens: &[(Token, Range<usize>)],
        uses: &[Use],
        at: usize,
    ) -> bool {
        let moves = matches!(self.action, Action::Move(_));
        if self.action == Action::Delete && !self.blank {
            return false;
        }
        let skipped = |t: &Token| matches!(t, Token::Attribute(_) | Token::Parenthesis);
        let operand = |t: &Token| {
            matches!(
                t,
                Token::Number(_)
                    | Token::String(_)
                    | Token::Bool(_)
                    | Token::Int(_)
                    | Token::MissingArg
                    | Token::CellRef { .. }
                    | Token::AreaRef { .. }
                    | Token::CellRef3d { .. }
                    | Token::AreaRef3d { .. }
            )
        };
        let mut own = 0;
        let Some((end, index, count)) = rest
            .iter()
            .enumerate()
            .find_map(|(n, (t, _))| {
                if operand(t) {
                    own += 1;
                    return None;
                }
                match t {
                    t if skipped(t) => None,
                    Token::Function {
                        index, arg_count, ..
                    } => Some(Some((at + n, *index, usize::from(*arg_count)))),
                    _ => Some(None),
                }
            })
            .flatten()
        else {
            return false;
        };
        if own > count {
            return false;
        }
        if AGGREGATES.contains(&index) {
            return true;
        }
        let args: Vec<_> = tokens[..end]
            .iter()
            .zip(uses)
            .rev()
            .filter(|((t, _), _)| !skipped(t))
            .take(count)
            .collect();
        if args.len() < count || !args.iter().all(|((t, _), _)| operand(t)) {
            return false;
        }
        if index == if self.rows { VLOOKUP } else { HLOOKUP } {
            // Only the searched line grows; the picked one keeps its number.
            return !moves;
        }
        let mut areas = args
            .iter()
            .filter(|((t, _), _)| matches!(t, Token::AreaRef { .. } | Token::AreaRef3d { .. }))
            .map(|(_, u)| u);
        PAIRED.contains(&index)
            && (count < 3 || !matches!(index, SUMIF | AVERAGEIF) || areas.clone().count() == 2)
            && areas.all(|u| u.place == Place::Resized && u.lines == uses[at].lines)
    }

    #[cold]
    pub(super) fn unknown_result(&self, (sheet, row, column): ResultCell) -> Error {
        unknown_result(self.context.worksheet_names.get(sheet), row, column)
    }

    /// Add every formula that reads a cell or name with a new result.
    pub(super) fn spread(
        &self,
        edit: &Edit,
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
        self.collect(edit.staged.blob(book)?, usize::MAX, &mut graph)?;
        for (uri, sheet) in sheets {
            self.collect(edit.staged.blob(uri)?, *sheet, &mut graph)?;
        }
        graph.spread(effects);
        for node in &graph.nodes {
            if let Target::Group(cell) = node.target
                && node.dirty
            {
                return Err(self.unknown_result(cell));
            }
        }
        Ok(())
    }

    fn collect(&self, data: &[u8], sheet: usize, graph: &mut Graph) -> Result<()> {
        let mut row = 0;
        let mut names = 0;
        for record in Records::new(data, self.limits) {
            let r = record?;
            let (k, p) = (r.kind(), r.payload());
            let mut home = sheet;
            let target = match k {
                kind::ROW_HDR => {
                    row = get(p, 0)?;
                    continue;
                },
                kind::NAME => {
                    home = get(p, 5)? as usize;
                    names += 1;
                    Target::Name(names - 1)
                },
                kind::SHR_FMLA | kind::ARR_FMLA => Target::Group((sheet, get(p, 0)?, get(p, 8)?)),
                kind::FMLA_NUM | kind::FMLA_STRING | kind::FMLA_BOOL | kind::FMLA_ERROR => {
                    Target::Cell((sheet, row, get(p, 0)?))
                },
                _ => continue,
            };
            let (areas, used) = (graph.areas.len(), graph.names.len());
            let mut all = false;
            for [tokens, extra] in formulas(k, p, self.limits)? {
                let body = &p[tokens];
                if body.is_empty() || body[0] == ptg_types::PTG_EXP {
                    continue;
                }
                for (token, _) in
                    Parser::with_base_cell_and_extra(body, &p[extra], 0, 0, self.limits)
                        .parse_spanned()?
                {
                    all |= self.reads(&token, home, row, k, graph);
                }
            }
            if all || graph.areas.len() > areas || graph.names.len() > used {
                graph.nodes.push(Node {
                    target,
                    areas: areas..graph.areas.len(),
                    names: used..graph.names.len(),
                    all,
                    dirty: false,
                });
            }
        }
        Ok(())
    }

    /// Record what a token reads. Returns true if that is not known.
    fn reads(
        &self,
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
                return token.name_ordinal().map(|n| graph.names.push(n)).is_none();
            },
            Token::ExternalName { sheet_index, .. } => return self.is_own_name(sheet_index),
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
            | Token::Function {
                index: OFFSET | INDIRECT,
                ..
            }
            | Token::Unknown(_)
            | Token::PivotName(_) => return true,
            _ => return false,
        };
        // An offset from the cell that uses the name or belongs to the group.
        if relative && matches!(k, kind::NAME | kind::SHR_FMLA) {
            return true;
        }
        let (a, b) = match sheet {
            None => (home, home),
            Some(index) => {
                let Some(xti) = self.context.external_sheets.get(usize::from(index)) else {
                    return true;
                };
                match self
                    .context
                    .supporting_links
                    .get(xti.external_link as usize)
                {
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
    Group(ResultCell),
    Name(usize),
}

struct Node {
    target: Target,
    areas: Range<usize>,
    names: Range<usize>,
    /// It may read any cell.
    all: bool,
    dirty: bool,
}

/// Every formula with what it reads: first and last tab with rows and columns.
#[derive(Default)]
struct Graph {
    nodes: Vec<Node>,
    areas: Vec<(usize, usize, [u32; 4])>,
    names: Vec<usize>,
    tables: Vec<(u32, usize, [u32; 4])>,
}

impl Graph {
    /// Formulas mostly read cells above or below them, so passes in both
    /// directions soon reach the end of a chain.
    fn spread(&mut self, effects: &mut Effects) {
        const PASSES: usize = 64;
        let cells = &mut effects.cells;
        for pass in 0..=PASSES {
            let mut changed = false;
            let count = self.nodes.len();
            for i in 0..count {
                let node = &mut self.nodes[if pass % 2 == 0 { i } else { count - 1 - i }];
                if node.dirty {
                    continue;
                }
                node.dirty = pass == PASSES
                    || node.all && !cells.is_empty()
                    || self.names[node.names.clone()]
                        .iter()
                        .any(|&n| effects.names.get(n).is_none_or(|n| n.changed))
                    || self.areas[node.areas.clone()]
                        .iter()
                        .any(|&(a, b, area)| meets(cells, a, b, area));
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
                    Target::Group(_) => {},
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

    /// Whether other formulas can depend on what changed.
    pub(super) fn any(&self) -> bool {
        !self.cells.is_empty() || self.names.iter().any(|n| n.changed)
    }

    /// The noted formulas by tab, row and column.
    pub(super) fn into_cells(self) -> Vec<ResultCell> {
        let mut cells: Vec<u64> = self
            .cells
            .into_iter()
            .map(|cell| {
                let (sheet, row, column) = unpack(cell);
                ((sheet as u64) << 34) + (u64::from(row) << 14) + u64::from(column)
            })
            .collect();
        cells.sort_unstable();
        cells
            .into_iter()
            .map(|n| {
                (
                    (n >> 34) as usize,
                    (n >> 14) as u32 & 0xf_ffff,
                    n as u32 & 0x3fff,
                )
            })
            .collect()
    }
}

#[cold]
fn unknown_result(sheet: Option<&String>, row: u32, column: u32) -> Error {
    let sheet = sheet.map_or("", String::as_str);
    let cell =
        litchi_sheet::Cell::at(row, column).map_or_else(|_| String::new(), |c| c.to_string());
    Error::GridDependency {
        reason: format!(
            "the edit changes the result of the formula in {sheet}!{cell}, which cannot be calculated here"
        )
        .into_boxed_str(),
        placement: false,
    }
}

impl Edit {
    /// Formulas whose stored results the edit of whole lines made outdated.
    ///
    /// Give each a new result with [`Self::store_results`] before committing.
    #[must_use]
    pub fn outdated_results(&self) -> &[ResultCell] {
        &self.outdated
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
        let mut results = self.outdated.iter().zip(results).peekable();
        let mut parts = Vec::new();
        while let Some(&(&(sheet, ..), _)) = results.peek() {
            let uri = self.staged.worksheet(sheet)?;
            let data = self.staged.blob(&uri)?;
            let limits = self.staged.raw_limits();
            let mut out = Vec::with_capacity(data.len());
            let (mut from, mut row) = (0, 0);
            let mut records = Records::new(data, limits);
            while let Some(record) = records.next() {
                let r = record?;
                let p = r.payload();
                let flags = match r.kind() {
                    kind::ROW_HDR => {
                        row = get(p, 0)?;
                        continue;
                    },
                    kind::FMLA_STRING => {
                        12usize.saturating_add((get(p, 8)? as usize).saturating_mul(2))
                    },
                    kind::FMLA_NUM => 16,
                    kind::FMLA_BOOL | kind::FMLA_ERROR => 9,
                    _ => continue,
                };
                let cell = (sheet, row, get(p, 0)?);
                let Some((_, result)) = results.next_if(|(c, _)| **c == cell) else {
                    continue;
                };
                let mut value = p.get(..8).ok_or_else(outside)?.to_vec();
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
                    _ => {
                        let book = self.staged.workbook()?;
                        return Err(unknown_result(
                            book.formula_context.worksheet_names.get(sheet),
                            cell.1,
                            cell.2,
                        ));
                    },
                };
                value.extend_from_slice(p.get(flags..).ok_or_else(outside)?);
                out.extend_from_slice(&data[from..r.offset()]);
                Encoder::new(&mut out, limits).write_record(k, &value)?;
                from = records.offset();
            }
            if results.peek().is_some_and(|(cell, _)| cell.0 == sheet) {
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
        assert_eq!(
            effects.into_cells(),
            [(0, 4, 7), (0, row, column), (2, 3, 0)]
        );
    }
}
