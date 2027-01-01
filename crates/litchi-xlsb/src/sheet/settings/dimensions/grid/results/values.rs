//! Collect typed formula inputs before publishing a workbook change.
//! Names in BIFF12 carry a bound ordinal. Group participants borrow the
//! actual shared or array expression rather than their PtgExp pointer.

use super::{
    BinaryOperator, Edit, Effects, Graph, Name, Node, OutdatedResult, Parser, Records, Result,
    Shift, Target, Token, formulas, future, kind, pack,
};
use crate::cell_values::worksheet::{Change, Commit};
use crate::formula::TableRowType;
use litchi_core::sheet::WorkbookTrait;
use std::collections::BTreeSet;

#[derive(Default)]
struct Inputs<'a> {
    hidden: &'a [(usize, u32)],
    dates: bool,
    tabs: bool,
    tables: &'a [u32],
    links: &'a [u16],
}

impl crate::Workbook {
    pub(crate) fn invalidate_readers(&mut self, index: usize, commit: &Commit) -> Result<()> {
        let outdated = self.changed_readers(index, commit.patch().changes(), Some(commit))?;
        self.discard_results(outdated)
    }

    pub(in crate::sheet::settings) fn cell_readers(
        &self,
        index: usize,
        changes: &[Change],
    ) -> Result<Vec<OutdatedResult>> {
        self.changed_readers(index, changes, None)
    }

    fn changed_readers(
        &self,
        index: usize,
        changes: &[Change],
        commit: Option<&Commit>,
    ) -> Result<Vec<OutdatedResult>> {
        let mut effects = Effects::default();
        let mut authored = BTreeSet::new();
        let sheet = self.catalog_position_for_worksheet(index)?;
        let mut replaced = Vec::new();
        // Array edits replace a definition following the anchor. All
        // member pointers may still be identical to the source bytes.
        if let Some(commit) = commit {
            for area in commit.arrays.values() {
                for row in area.row_first..=area.row_last {
                    for col in area.col_first..=area.col_last {
                        let key = pack(sheet, row, col);
                        effects.cells.insert(key);
                        effects.texts.insert(key);
                        authored.insert(key);
                        let cell = (sheet, row, col);
                        replaced.push(OutdatedResult {
                            cell,
                            former: cell,
                            is_marked: true,
                        });
                    }
                }
            }
        }
        for change in changes {
            let (old, new) = (change.before(), change.after());
            if new.is_some_and(|c| c.formula().is_some())
                && commit.is_some_and(|c| c.expanded.contains(&change.reference()))
            {
                continue;
            }
            if old.and_then(|c| c.formula()) == new.and_then(|c| c.formula())
                && (new.is_some_and(|c| c.formula().is_some())
                    || old.map(|c| c.value()) == new.map(|c| c.value()))
            {
                continue;
            }
            let at = change.reference();
            let key = pack(sheet, at.row(), at.column());
            effects.cells.insert(key);
            if new.is_some_and(|c| c.formula().is_some()) {
                authored.insert(key);
            }
            if new.and_then(|c| c.formula()) != old.and_then(|c| c.formula()) {
                effects.texts.insert(key);
            }
        }
        if effects.cells.is_empty() {
            return Ok(Vec::new());
        }
        if authored.is_empty()
            && self.worksheet_count() > 1
            && self.only_remote_arithmetic(index)?
        {
            return Ok(Vec::new());
        }
        let mut results = self.readers(effects, &Inputs::default(), &authored)?;
        if !replaced.is_empty() {
            // The BIFF12 writer consumes results in worksheet record order.
            results.extend(replaced);
            results.sort_unstable_by_key(|r| r.cell);
        }
        Ok(results)
    }

    // If the edited sheet contains no formulas and every other sheet
    // reads only itself, there is no first reader to start a chain.
    fn only_remote_arithmetic(&self, edited: usize) -> Result<bool> {
        let limits = self.raw_limits_value();
        for i in std::iter::once(edited).chain((0..self.worksheet_count()).filter(|&i| i != edited))
        {
            let part = self.package.get_part(&self.worksheet_uri(i)?)?;
            if !independent(Records::new(part.blob(), limits), i == edited)? {
                return Ok(false);
            }
        }
        Ok(true)
    }

    // Ordinals belong to the final catalog. A name may itself be an
    // argument of another name before it reaches a worksheet formula.
    pub(crate) fn invalidate_catalog(
        &mut self,
        tabs: bool,
        definitions: &[(Option<usize>, &str)],
        links: &[u16],
    ) -> Result<()> {
        let mut effects = Effects::default();
        effects
            .names
            .resize(self.defined_names().len(), Name::default());
        for &(scope, spelling) in definitions {
            let scope = litchi_sheet::names::NameScope::from_sheet(scope);
            if let Some(binding) = self
                .formula_context
                .name_bindings
                .lookup(spelling, scope, false)
                && let Some(name) = effects.names.get_mut(binding.ordinal)
            {
                name.changed = true;
            }
        }
        let inputs = Inputs {
            tabs,
            links,
            ..Inputs::default()
        };
        let results = self.readers(effects, &inputs, &BTreeSet::new())?;
        self.discard_results(results)
    }

    fn discard_results(&mut self, outdated: Vec<OutdatedResult>) -> Result<()> {
        if outdated.is_empty() {
            return Ok(());
        }
        let package = crate::Package::from_workbook(self);
        let mut edit = package.edit_worksheet_settings_with_options(Default::default())?;
        edit.discard(outdated, self)?;
        *self = edit.commit()?.into_package().materialize_workbook()?;
        Ok(())
    }

    fn readers(
        &self,
        mut effects: Effects,
        inputs: &Inputs<'_>,
        authored: &BTreeSet<u64>,
    ) -> Result<Vec<OutdatedResult>> {
        let mut graph = Graph {
            other_inputs: true,
            ..Graph::default()
        };
        for &(index, ref table) in self.structured_tables() {
            let r = table.range;
            graph.tables.push((
                table.id,
                self.catalog_position_for_worksheet(index)?,
                [r.first_row, r.last_row, r.first_column, r.last_column],
            ));
        }
        let limits = self.raw_limits_value();
        effects
            .names
            .resize(self.defined_names().len(), Name::default());
        if !effects.names.is_empty() {
            graph.bounds.resize(effects.names.len(), None);
            if !inputs.hidden.is_empty() {
                graph.hidden_names.resize(effects.names.len(), false);
            }
            let mut n = 0;
            for item in Records::new(self.package.main_document_part()?.blob(), limits) {
                let rec = item?;
                if rec.kind() != kind::NAME {
                    continue;
                }
                let p = rec.payload();
                let home = super::get(p, 5)? as usize;
                for [tokens, extra] in formulas(kind::NAME, p, limits)? {
                    let mut parser =
                        Parser::with_base_cell_and_extra(&p[tokens], &p[extra], 0, 0, limits);
                    inputs.record(&mut graph, self, Target::Name(n), home, &mut parser);
                }
                n += 1;
            }
        }
        for i in 0..self.worksheet_count() {
            let part = self.package.get_part(&self.worksheet_uri(i)?)?;
            let sheet = self.catalog_position_for_worksheet(i)?;
            let mut row = 0;
            let mut grouped = None;
            let mut tables = Vec::<super::what_if::Table>::new();
            // Validation may already have dropped a worksheet larger than
            // the cache budget. Read operands in place, materializing only
            // for shared or array pointers that need a group definition.
            for item in Records::new(part.blob(), limits) {
                let record = item?;
                let p = record.payload();
                if record.kind() == kind::ROW_HDR {
                    row = super::get(p, 0)?;
                    tables.retain(|t| t.outputs.row_last >= row);
                    continue;
                }
                let Some(flags) = super::flags_at(record.kind(), p)? else {
                    if record.kind() == kind::TABLE {
                        let table = graph.what_if(sheet, p, limits)?;
                        let i = tables
                            .partition_point(|t| t.outputs.col_first < table.outputs.col_first);
                        tables.insert(i, table);
                    } else if !tables.is_empty() && crate::binary_index::is_cell_kind(record.kind())
                    {
                        let col = super::get(p, 0)?;
                        let i = tables.partition_point(|t| t.outputs.col_last < col);
                        if let Some(table) = tables.get(i)
                            && table.outputs.contains(row, col)
                        {
                            graph
                                .reads_areas(Target::Cell((sheet, row, col)), table.inputs.clone());
                        }
                    }
                    continue;
                };
                let col = super::get(p, 0)?;
                if authored.contains(&pack(sheet, row, col)) {
                    continue;
                }
                let mut cursor = crate::raw::Cursor::new(p, "cell formula", limits);
                cursor.skip(flags + 2)?;
                let length = cursor.read_u32()? as usize;
                let body = cursor.read_bytes(length)?;
                if let Some((r, c)) = arithmetic(body) {
                    let start = graph.areas.len();
                    graph.areas.push((sheet, sheet, [r, r, c, c]));
                    graph.reads_areas(Target::Cell((sheet, row, col)), start..start + 1);
                    continue;
                }
                let length = cursor.read_u32()? as usize;
                let extra = cursor.read_bytes(length)?;
                let (body, extra) = if body.first() == Some(&crate::formula::ptg_types::PTG_EXP) {
                    // Follow actual PtgExp members only. A shared rectangle
                    // may include ordinary cells or another formula group.
                    let r = super::get(body, 1)?;
                    let c = super::get(extra, 0)?;
                    if effects.cells.contains(&pack(sheet, r, c)) {
                        let start = graph.areas.len();
                        graph.areas.push((sheet, sheet, [r, r, c, c]));
                        graph.reads_areas(Target::Cell((sheet, row, col)), start..start + 1);
                        continue;
                    }
                    let ws = match &grouped {
                        Some(ws) => ws,
                        None => grouped.insert(self.cached_worksheet(i)?),
                    };
                    let cell = ws.get_cell(row, col);
                    (
                        cell.and_then(|c| c.formula_definition_bytes())
                            .unwrap_or(body),
                        cell.and_then(|c| c.formula_definition_extra_bytes())
                            .unwrap_or(extra),
                    )
                } else {
                    (body, extra)
                };
                let mut parser = Parser::with_base_cell_and_extra(body, extra, row, col, limits);
                inputs.record(
                    &mut graph,
                    self,
                    Target::Cell((sheet, row, col)),
                    sheet,
                    &mut parser,
                );
            }
        }
        graph.spread(&mut effects);
        let mut outdated = Vec::new();
        for node in graph.nodes {
            if node.dirty
                && let Target::Cell(cell) = node.target
            {
                outdated.push(OutdatedResult {
                    cell,
                    former: cell,
                    is_marked: true,
                });
            }
        }
        Ok(outdated)
    }
}

impl Inputs<'_> {
    fn record(
        &self,
        graph: &mut Graph,
        book: &crate::Workbook,
        target: Target,
        home: usize,
        parser: &mut Parser<'_>,
    ) {
        let context = &book.formula_context;
        let (row, k) = match target {
            Target::Cell((_, r, _)) => (r, kind::FMLA_NUM),
            _ => (0, kind::NAME),
        };
        let (areas, used) = (graph.areas.len(), graph.names.len());
        let mut all = false;
        let mut visible = false;
        let mut text = false;
        let Ok(tokens) = parser.parse_spanned() else {
            graph.nodes.push(Node {
                target,
                areas: areas..areas,
                names: used..used,
                all: true,
                text: false,
                visible: false,
                dirty: false,
            });
            return;
        };
        let mut last_area = None;
        for (i, (token, _)) in tokens.iter().enumerate() {
            if let Token::CellRef3d { sheet_index, .. }
            | Token::AreaRef3d { sheet_index, .. }
            | Token::TableReference(crate::formula::TableReference {
                sheet_index,
                invalid: true,
                ..
            })
            | Token::ReferenceError {
                sheet_index: Some(sheet_index),
                ..
            } = token
            {
                all |= self.links.binary_search(sheet_index).is_ok();
            }
            if let Some(function) = future(context, token) {
                all |= self.tabs && matches!(function, "SHEET" | "SHEETS" | "FORMULATEXT");
                text |= matches!(function, "FORMULATEXT" | "ISFORMULA");
                visible |= function == "AGGREGATE";
                all |= matches!(function, "RANDARRAY" | "ANCHORARRAY");
                continue;
            }
            if matches!(token, Token::BinaryOp(BinaryOperator::Range))
                && let [.., (a, _), (b, _)] = &tokens[..i]
                && let Some((first, last, lo)) = graph.bound(a)
                && let Some((x, y, hi)) = graph.bound(b)
                && (first, last) == (x, y)
            {
                graph.areas.push((
                    first,
                    last,
                    [
                        lo[0].min(hi[0]),
                        lo[1].max(hi[1]),
                        lo[2].min(hi[2]),
                        lo[3].max(hi[3]),
                    ],
                ));
                continue;
            }
            if let Token::Function {
                index, arg_count, ..
            } = *token
            {
                if index == super::OFFSET {
                    all |= !offset(graph, &tokens[..i], arg_count, last_area);
                    continue;
                }
                if index == 148
                    && arg_count == 1
                    && let Some((Token::String(literal), _)) = tokens[..i].last()
                    && !self.tabs
                    && let Some((sheet, area)) = address(book, home, literal)
                {
                    graph.areas.push((sheet, sheet, area));
                    continue;
                }
                visible |= index == 344;
                all |= matches!(index, 63 | 74 | 125 | 148 | 221 | 244 | 464)
                    || self.dates && litchi_sheet::formula::results::date_sensitive(index)
                    || Shift::stretches(&tokens[..=i])
                        && !stretch(&tokens[..i], &mut graph.areas[areas..]);
                continue;
            }
            // A workbook-qualified name reads its indexed declaration.
            // A tab edit may also have redirected it to a different name.
            if !self.tabs
                && let Token::ExternalName {
                    sheet_index,
                    name_index,
                } = *token
                && context.workbook_name_xti(sheet_index)
                && let Some(ordinal) = Token::Name(name_index).name_ordinal()
                && let Some(binding) = context.name_bindings.indexed(ordinal)
                && !binding.kind.is_procedure()
            {
                graph.names.push(ordinal);
                continue;
            }
            let start = graph.areas.len();
            all |= matches!(token, Token::ExternalName { .. })
                || Shift::reads(context, token, home, row, k, graph);
            // Deleted and external sheet references contribute no local area.
            // Keep the operand position with the area it actually supplied.
            if graph.areas.len() > start {
                last_area = Some((i, start));
            }
            if let Token::TableReference(t) = token
                && let Some(id) = t.list_index
            {
                all |= self.tables.contains(&id);
                if let Some((_, _, area)) = graph.areas.get_mut(start)
                    && let Some((_, table)) =
                        book.structured_tables().iter().find(|(_, t)| t.id == id)
                {
                    let top = table.header_row_count;
                    let bottom = table.totals_row_count;
                    match t.row_type {
                        Some(TableRowType::Data | TableRowType::DataAlternate) => {
                            area[0] += top;
                            area[1] = area[1].saturating_sub(bottom);
                        },
                        Some(TableRowType::Headers) => area[1] = area[0],
                        Some(TableRowType::Totals) => area[0] = area[1],
                        Some(TableRowType::DataAndHeaders) => {
                            area[1] = area[1].saturating_sub(bottom)
                        },
                        Some(TableRowType::DataAndTotals) => area[0] += top,
                        _ => {},
                    }
                }
            }
        }
        if !all
            && let Target::Name(index) = target
            && tokens.len() == 1
            && let [area] = &graph.areas[areas..]
            && let Some(slot) = graph.bounds.get_mut(index)
        {
            *slot = Some(*area);
        }
        if !self.hidden.is_empty() && (visible || matches!(target, Target::Name(_))) {
            let hidden = graph.areas[areas..].iter().any(|&(a, b, r)| {
                self.hidden
                    .iter()
                    .any(|&(s, row)| (a..=b).contains(&s) && (r[0]..=r[1]).contains(&row))
            });
            all |= visible && hidden;
            if hidden
                && let Target::Name(n) = target
                && let Some(mark) = graph.hidden_names.get_mut(n)
            {
                *mark = true;
            }
        }

        if all || text || areas != graph.areas.len() || used != graph.names.len() {
            graph.nodes.push(Node {
                target,
                areas: areas..graph.areas.len(),
                names: used..graph.names.len(),
                all,
                text,
                visible,
                dirty: false,
            });
        }
    }
}
impl Edit {
    // Leave changed formula groups, what-if tables and their readers
    // for Excel. Other formulas still go through the grid calculation.
    pub(super) fn discard_blocks(&mut self, pending: Effects, effects: &mut Effects) -> Result<()> {
        let preview = self.preview()?;
        self.outdated =
            preview
                .workbook()?
                .readers(pending, &Inputs::default(), &BTreeSet::new())?;
        for result in &self.outdated {
            let (s, r, c) = result.cell;
            effects.cells.remove(&pack(s, r, c));
        }
        self.write_results(None)
    }

    pub(in crate::sheet::settings) fn invalidate_inputs(&mut self) -> Result<()> {
        if self.hidden.is_empty() && !self.date_changed && self.changed_tables.is_empty() {
            return Ok(());
        }
        let candidate = self.preview()?;
        let book = candidate.workbook()?;
        self.hidden.sort_unstable();
        let inputs = Inputs {
            dates: self.date_changed,
            tabs: false,
            hidden: &self.hidden,
            tables: &self.changed_tables,
            links: &[],
        };
        let affected = book.readers(Effects::default(), &inputs, &BTreeSet::new())?;
        if !affected.is_empty() {
            self.discard(affected, book)?;
        }
        Ok(())
    }

    pub(in crate::sheet::settings) fn discard(
        &mut self,
        outdated: Vec<OutdatedResult>,
        book: &crate::Workbook,
    ) -> Result<()> {
        let calc = book
            .calc()
            .clone()
            .with_opt(crate::calc::Opts::FULL_ON_LOAD, true)?;
        self.outdated = outdated;
        self.write_results(None)?;
        self.set_workbook_settings(None, Some(&calc))?;
        Ok(())
    }
}

impl Graph {
    fn bound(&self, token: &Token) -> Option<(usize, usize, [u32; 4])> {
        *self.bounds.get(token.name_ordinal()?)?
    }
}

// An INDIRECT literal is the address itself, not a formula to render.
fn address(book: &crate::Workbook, home: usize, text: &str) -> Option<(usize, [u32; 4])> {
    let (sheet, target) = match text.rsplit_once('!') {
        Some((name, target)) => {
            let name = name
                .strip_prefix('\'')
                .and_then(|n| n.strip_suffix('\''))
                .unwrap_or(name);
            let tab = book
                .formula_context
                .worksheet_names
                .iter()
                .position(|s| s.eq_ignore_ascii_case(name))?;
            (tab, target)
        },
        None if home < book.formula_context.worksheet_names.len() => (home, text),
        None => return None,
    };
    let r = litchi_sheet::Rect::from_a1(target).ok()?;
    Some((
        sheet,
        [
            r.start().row().get(),
            r.end().0 - 1,
            r.start().column().get(),
            r.end().1 - 1,
        ],
    ))
}

// SUMIF and AVERAGEIF can give only the first cell of the result area.
// A compound operand still needs the conservative fallback.
fn stretch(
    prior: &[(Token, std::ops::Range<usize>)],
    areas: &mut [(usize, usize, [u32; 4])],
) -> bool {
    let [(_, _, source), (_, _, target)] = areas else {
        return false;
    };
    let [
        (_, _),
        (Token::String(_) | Token::Int(_) | Token::Number(_), _),
        (_, _),
    ] = prior
    else {
        return false;
    };
    [target[1], target[3]] = litchi_core::sheet::shift::result_end(
        [target[0], target[2]],
        [
            source[1].saturating_sub(source[0]),
            source[3].saturating_sub(source[2]),
        ],
    );
    target[1] < litchi_sheet::ROWS && target[3] < litchi_sheet::COLUMNS
}

// The reference and all literal arguments of an OFFSET call occur
// consecutively in the token stream. Other expressions remain dynamic.
fn offset(
    graph: &mut Graph,
    prior: &[(Token, std::ops::Range<usize>)],
    count: u8,
    last_area: Option<(usize, usize)>,
) -> bool {
    if !(3..=5).contains(&count) {
        return false;
    }
    let Some(start) = prior.len().checked_sub(usize::from(count)) else {
        return false;
    };
    let base = &prior[start].0;
    let slot = if let Some(area) = graph.bound(base) {
        let slot = graph.areas.len();
        graph.areas.push(area);
        slot
    } else if let Some((operand, slot)) = last_area
        && operand == start
        && matches!(
            base,
            Token::CellRef { .. }
                | Token::AreaRef { .. }
                | Token::CellRef3d { .. }
                | Token::AreaRef3d { .. }
        )
    {
        slot
    } else {
        // A deleted or external base reads no local cell, so literal
        // distances cannot make it depend on one.
        return matches!(
            base,
            Token::CellRef3d { .. } | Token::AreaRef3d { .. } | Token::ReferenceError { .. }
        ) && prior[start + 1..]
            .iter()
            .all(|(t, _)| matches!(t, Token::Int(_) | Token::Number(_) | Token::MissingArg));
    };
    let area = &mut graph.areas[slot].2;
    let mut args = [0, 0, area[1] - area[0] + 1, area[3] - area[2] + 1];
    for ((token, _), value) in prior[start + 1..].iter().zip(&mut args) {
        match token {
            Token::Int(n) => *value = u32::from(*n),
            Token::Number(n)
                if n.fract() == 0.0 && *n >= 0.0 && *n <= f64::from(litchi_sheet::ROWS) =>
            {
                #[expect(
                    clippy::cast_sign_loss,
                    reason = "the guard requires a nonnegative integer within the row limit"
                )]
                let literal = *n as u32;
                *value = literal;
            },
            Token::MissingArg => {},
            _ => return false,
        }
    }
    let [dr, dc, h, w] = args;
    let (Ok(dr), Ok(dc)) = (i32::try_from(dr), i32::try_from(dc)) else {
        return false;
    };
    let Some(range) =
        litchi_sheet::formula::results::displaced([area[0], area[2]], [dr, dc], [h, w])
    else {
        return false;
    };
    *area = [
        range.start().row().get(),
        range.end().0 - 1,
        range.start().column().get(),
        range.end().1 - 1,
    ];
    true
}

// A parser-validated local PtgRef followed solely by arithmetic on
// literals needs no token, span or control-flow allocations.
fn arithmetic(bytes: &[u8]) -> Option<(u32, u32)> {
    use crate::formula::ptg_types as ptg;
    let [tag, a, b, c, d, lo, hi, rest @ ..] = bytes else {
        return None;
    };
    let mut rest = rest;
    if tag & 0x1f != ptg::PTG_REF & 0x1f || *tag < 0x20 || *tag >= 0x80 {
        return None;
    }
    while let Some((&op, tail)) = rest.split_first() {
        rest = match op {
            ptg::PTG_INT => tail.get(2..)?,
            ptg::PTG_NUM => tail.get(8..)?,
            ptg::PTG_ADD..=ptg::PTG_NE | ptg::PTG_UPLUS..=ptg::PTG_PAREN => tail,
            _ => return None,
        };
    }
    Some((
        u32::from_le_bytes([*a, *b, *c, *d]),
        u32::from(u16::from_le_bytes([*lo, *hi]) & 0x3fff),
    ))
}

fn independent(records: Records<'_>, edited: bool) -> Result<bool> {
    for item in records {
        let record = item?;
        // A what-if table has ordinary value records even if its heading
        // formula was removed by this very edit.
        if record.kind() == kind::TABLE {
            return Ok(false);
        }
        let p = record.payload();
        if let Some(flags) = super::flags_at(record.kind(), p)?
            && (edited || !p.get(flags..).is_some_and(local_arithmetic))
        {
            return Ok(false);
        }
    }
    Ok(true)
}

// Flags, token length, tokens and an empty ancillary stream. Group
// pointers, names and cross-sheet operands need the ordinary parser.
fn local_arithmetic(payload: &[u8]) -> bool {
    use crate::formula::ptg_types as ptg;
    let [_, _, n, 0, 0, 0, body @ .., 0, 0, 0, 0] = payload else {
        return false;
    };
    if body.len() != usize::from(*n) {
        return false;
    }
    if let [.., ptg::PTG_ADD..=ptg::PTG_NE] = body
        && body.len() == 15
    {
        return [&body[..7], &body[7..14]]
            .iter()
            .all(|operand| arithmetic(operand).is_some_and(|(row, _)| row < 1_048_576));
    }
    arithmetic(body).is_some()
}

#[cfg(test)]
mod tests {
    use super::local_arithmetic;
    use crate::formula::ptg_types as ptg;

    #[test]
    fn table_records_need_binding_even_without_a_formula_cell() {
        use crate::raw::{Encoder, Limits, Records, kind};
        let limits = Limits::default();
        let mut bytes = Vec::new();
        Encoder::new(&mut bytes, limits)
            .write_record(kind::TABLE, &[0; 33])
            .unwrap();
        assert!(!super::independent(Records::new(&bytes, limits), true).unwrap());
    }

    #[test]
    fn both_operands_must_be_local_references() {
        let mut formula = [0; 25];
        formula[2] = 15;
        formula[6] = ptg::PTG_REF;
        formula[13] = ptg::PTG_REF;
        formula[20] = ptg::PTG_MUL;
        assert!(local_arithmetic(&formula));
        for i in [6, 13] {
            formula[i] = ptg::PTG_REF_3D;
            assert!(!local_arithmetic(&formula));
            formula[i] = ptg::PTG_REF;
        }
        formula[20] = ptg::PTG_FUNC;
        assert!(!local_arithmetic(&formula));
    }
}
