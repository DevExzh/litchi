//! Track dependencies at their original coordinates while the splice planner
//! reads the tags. A repeated run and a matrix each have a single owner.

mod bindings;
mod changes;
pub(crate) use bindings::definitions;
pub(crate) use changes::{Input, independent, refresh, stable_tabs};

use super::{Action, Change, Grid, Result, Splice, TABLE, put, sf};
use crate::codec::formula::pieces::pieces;
use litchi_core::sheet::shift::{Sensitivity, sensitivity};
use std::collections::{BTreeMap, HashMap};

#[derive(Clone, Copy, Default)]
struct Area {
    sheet: usize,
    lo: [u32; 2],
    hi: [u32; 2],
}

impl Area {
    fn overlaps(self, b: Self) -> bool {
        self.sheet == b.sheet && (0..2).all(|i| self.lo[i] <= b.hi[i] && b.lo[i] <= self.hi[i])
    }
}

#[derive(Clone, Copy)]
enum Scan {
    Splice,
    Inputs(Area),
    Sheets,
}

struct Formula<'a> {
    span: usize,
    edit: usize,
    at: Area,
    matrix: bool,
    text: std::borrow::Cow<'a, str>,
    named: bool,
    repeated: bool,
}

// LOOKUP can read past its result vector. SUMIF and AVERAGEIF always
// use the shape of their first range starting at the third range's origin.
#[derive(Default)]
struct Lookup {
    conditional: bool,
    argument: usize,
    search: Option<[u32; 2]>,
    result: Option<[u32; 2]>,
}

type Block = (usize, [u32; 2], [u32; 2]);

// A range occupies at most four blocks at its own scale. A notification
// checks only occupied blocks, even for a million repeated rows.
#[derive(Default)]
struct Readers {
    scales: Vec<[u32; 2]>,
    blocks: BTreeMap<Block, Vec<(Area, usize)>>,
}

impl Readers {
    fn add(&mut self, area: Area, index: usize) {
        let scale = [0, 1].map(|i| (area.hi[i] - area.lo[i] + 1).next_power_of_two());
        if !self.scales.contains(&scale) {
            self.scales.push(scale);
        }
        for r in area.lo[0] / scale[0]..=area.hi[0] / scale[0] {
            for c in area.lo[1] / scale[1]..=area.hi[1] / scale[1] {
                self.blocks
                    .entry((area.sheet, scale, [r, c]))
                    .or_default()
                    .push((area, index));
            }
        }
    }

    fn visit(&mut self, at: Area, pending: &mut Vec<usize>) {
        for &scale in &self.scales {
            let key = |p: [u32; 2]| (at.sheet, scale, [p[0] / scale[0], p[1] / scale[1]]);
            for (_, block) in self.blocks.range_mut(key(at.lo)..=key(at.hi)) {
                block.retain(|&(a, i)| {
                    let hit = a.overlaps(at);
                    if hit {
                        pending.push(i);
                    }
                    !hit
                });
            }
        }
    }
}

#[derive(Default)]
pub(super) struct Results<'a> {
    sheets: HashMap<String, usize>,
    names: HashMap<(usize, String), usize>,
    formulas: Vec<Formula<'a>>,
    matrix_end: u32,
    members: Readers,
    here: Area,
    nested_end: usize,
    next_row: u32,
    next_column: u32,
    target: usize,
    moved: bool,
    dirty: Vec<usize>,
    inserted_data: bool,
    writes: Vec<(Area, bool, usize)>,
    supplied: HashMap<(usize, [u32; 2]), usize>,
    aliases: bool,
    tabs: Option<changes::Tabs>,
    removed: Vec<(u32, u32)>,
}

impl Results<'_> {
    /// A repeated formula may stand for different relative references.
    pub(super) fn single_cell(&self, index: usize) -> bool {
        self.formulas
            .last()
            .is_some_and(|f| f.span == index && !f.named && !f.repeated && !f.matrix)
    }

    pub(super) fn database(
        &mut self,
        span: usize,
        edit: usize,
        name: &str,
        owner: &str,
        (r, c, y, x): sf::Rect,
    ) {
        // Database names are workbook-wide. A target has fixed coordinates
        // even when Calc writes it without dollar signs.
        let slot = self.formulas.len();
        let std::collections::hash_map::Entry::Vacant(entry) =
            self.names.entry((0, name.to_lowercase()))
        else {
            return;
        };
        entry.insert(slot);
        self.formulas.push(Formula {
            span,
            edit,
            at: Area::default(),
            matrix: false,
            text: format!(
                "[{}.${}${}:.${}${}]",
                sf::quoted_sheet(owner),
                sf::column_letters(c),
                r + 1,
                sf::column_letters(x),
                y + 1
            )
            .into(),
            named: true,
            repeated: false,
        });
    }

    fn definition(&mut self, name: &str, local: usize, span: usize, edit: usize, text: String) {
        self.names
            .insert((local, name.to_lowercase()), self.formulas.len());
        self.formulas.push(Formula {
            span,
            edit,
            at: Area {
                sheet: local,
                ..Area::default()
            },
            matrix: false,
            text: text.into(),
            named: true,
            repeated: false,
        });
    }

    pub(super) fn collect(
        &mut self,
        grid: &Grid<'_>,
        index: usize,
        attrs: &[(String, String)],
        change: Change<'_>,
        edit: usize,
        deleted: bool,
    ) {
        let s = &grid.spans[index];
        let attr = |key: &str| {
            attrs
                .iter()
                .find(|(k, _)| k == key)
                .map(|(_, v)| v.as_str())
        };
        let last = |n: u32, key| {
            n.saturating_add(
                attr(key)
                    .and_then(|v| v.parse::<u32>().ok())
                    .unwrap_or(1)
                    .saturating_sub(1),
            )
        };
        if s.start < self.nested_end || s.namespace.as_deref() != Some(TABLE) {
            return;
        }
        match s.local.as_str() {
            "table" if s.parent != grid.spans[grid.table].parent => self.nested_end = s.end,
            "table" => {
                self.here = Area {
                    sheet: index,
                    ..Area::default()
                };
                self.next_row = 0;
                self.matrix_end = 0;
                if index == grid.table {
                    self.target = index;
                }
                if let Some(name) = attr("table:name") {
                    self.sheets.insert(name.to_lowercase(), index);
                }
            },
            "table-row" => {
                self.here.lo[0] = self.next_row;
                self.here.hi[0] = last(self.next_row, "table:number-rows-repeated");
                self.next_row = self.here.hi[0].saturating_add(1);
                self.next_column = 0;
            },
            "table-cell" | "covered-table-cell" => {
                self.here.lo[1] = self.next_column;
                self.here.hi[1] = last(self.next_column, "table:number-columns-repeated");
                self.next_column = self.here.hi[1].saturating_add(1);
                let f = attr("table:formula");
                if f.is_none() && s.end == s.tag_end && attr("office:value-type").is_none() {
                    return;
                }
                // Only cells following a matrix anchor can be its members.
                // Keep their physical runs, not a dense grid of cell values.
                if f.is_none() && self.here.lo[0] < self.matrix_end {
                    self.members.add(self.here, index);
                }
                if let Change::Line {
                    rows,
                    action: Action::Remove(n),
                } = change
                {
                    let d = usize::from(!rows);
                    if self.here.sheet == self.target
                        && (self.here.lo[d]..=self.here.hi[d]).contains(&n)
                    {
                        self.removed
                            .push((self.here.lo[1 - d], self.here.hi[1 - d]));
                    }
                }
                self.moved |= self.touched(self.here, change);
                if let Some(text) = f.filter(|_| !deleted) {
                    let mut at = self.here;
                    at.hi[0] = last(at.hi[0], "table:number-matrix-rows-spanned");
                    at.hi[1] = last(at.hi[1], "table:number-matrix-columns-spanned");
                    if at.hi != self.here.hi {
                        self.matrix_end = self.matrix_end.max(at.hi[0].saturating_add(1));
                    }
                    self.formulas.push(Formula {
                        span: index,
                        edit,
                        at,
                        matrix: at.hi != self.here.hi,
                        text: text.to_owned().into(),
                        named: false,
                        repeated: self.here.lo != self.here.hi,
                    });
                }
            },
            "named-expression" | "named-range" => {
                let Some(name) = attr("table:name") else {
                    return;
                };
                let local = s
                    .parent
                    .and_then(|p| grid.spans[p].parent)
                    .filter(|&p| sf::is_element(&grid.spans[p], TABLE, "table"))
                    .unwrap_or(0);
                let text = attr("table:expression").map_or_else(
                    || format!("[{}]", attr("table:cell-range-address").unwrap_or("")),
                    str::to_owned,
                );
                self.definition(name, local, index, edit, text);
            },
            _ => {},
        }
    }

    fn touched(&self, at: Area, change: Change<'_>) -> bool {
        if at.sheet != self.target {
            return false;
        }
        let d = usize::from(change.rows() == Some(false));
        let (a, b) = (at.lo[d], at.hi[d]);
        match change {
            Change::Line {
                action: Action::Move { from, to },
                ..
            } => from != to && a <= from.max(to) && b >= from.min(to),
            _ => change.range(a, b) != Some((a, b)),
        }
    }
}

// The pieces iterator separates an error's name from its punctuation.
// Consume the complete literal so neither the word nor the intersection
// operator in a spelling such as #DIV/0! becomes an input.
fn error_tail(tail: &str) -> Option<usize> {
    static ERRORS: [&str; 7] = ["N/A", "NAME?", "VALUE!", "DIV/0!", "REF!", "NUM!", "NULL!"];
    for &error in &ERRORS {
        if let Some((prefix, rest)) = tail.split_at_checked(error.len())
            && prefix.eq_ignore_ascii_case(error)
            && (error != "N/A" || crate::codec::formula::pieces::word(rest) == 0)
        {
            return Some(error.len());
        }
    }
    None
}

fn body(text: &str) -> &str {
    text.split_once(":=")
        .map_or_else(|| text.trim_start_matches('='), |(_, s)| s)
        .trim()
}

impl Results<'_> {
    fn name(&self, sheet: usize, token: &str) -> Option<usize> {
        if self.names.is_empty() || token.starts_with('[') {
            return None;
        }
        let mut key = (sheet, token.trim_start_matches('$').to_lowercase());
        self.names
            .get(&key)
            .or_else(|| {
                key.0 = 0;
                self.names.get(&key)
            })
            .or_else(|| {
                // An explicit sheet qualifier selects that sheet's local
                // definition, independently of the calling sheet.
                let (sheet, name) = key.1.rsplit_once('.')?;
                let unquoted;
                let sheet = if let Some(s) = sheet.strip_prefix('\'') {
                    unquoted = s.strip_suffix('\'')?.replace("''", "'");
                    &unquoted
                } else {
                    sheet
                };
                self.names.get(&(
                    *self.sheets.get(sheet)?,
                    name.trim_start_matches('$').to_owned(),
                ))
            })
            .copied()
    }

    fn area(&self, sheet: usize, token: &str) -> Option<(Area, usize)> {
        let raw = token
            .strip_prefix('[')
            .and_then(|t| t.strip_suffix(']'))
            .unwrap_or(token);
        let (name, (r, c, y, x)) = if let Some(rect) = super::references::local_rect(raw) {
            (None, rect)
        } else {
            #[cfg(test)]
            OWNED_ADDRESSES.set(OWNED_ADDRESSES.get() + 1);
            sf::parse_address(raw).or_else(|| super::references::whole_axis(raw))?
        };
        let sheet = match name {
            Some(n) => *self.sheets.get(&n.to_lowercase())?,
            None => sheet,
        };
        let last = if let Some((_, tail)) = raw.rsplit_once(':')
            && !tail.starts_with('.')
            && let Some(name) = tail
                .rsplit_once('.')
                .and_then(|(name, _)| super::references::owner(name))
        {
            *self.sheets.get(&name.to_lowercase())?
        } else {
            sheet
        };
        Some((
            Area {
                sheet,
                lo: [r, c],
                hi: [y, x],
            },
            last,
        ))
    }

    fn scan(
        &self,
        scan: Scan,
        change: Change<'_>,
        inputs: &mut Vec<(Area, usize)>,
        links: &mut HashMap<usize, Vec<usize>>,
        pending: &mut Vec<usize>,
        dynamic: &mut Vec<usize>,
    ) -> Readers {
        use Sensitivity::*;
        let mut expressions = Readers::default();
        let rows = change.rows() == Some(true);
        let d = usize::from(!rows);
        let mut stack = Vec::new();
        let offset = |a: Area| {
            let n = a.lo[d];
            if a.sheet == self.target {
                change
                    .range(n, n)
                    .map_or(0, |(p, _)| i64::from(p) - i64::from(n))
            } else {
                0
            }
        };
        for (index, f) in self.formulas.iter().enumerate() {
            let named = f.named;
            let moved = self.touched(f.at, change);
            let text = body(&f.text);
            let mut rest = text;
            let mut literal = 0usize;
            let mut call = General;
            let mut formula_text = false;
            let mut lookup = None::<Lookup>;
            let mut direct = false;
            stack.clear();
            let mut tokens = pieces(text);
            while let Some(p) = tokens.next() {
                let mut token = p.text;
                if token.starts_with('\'')
                    && rest[token.len()..].starts_with('.')
                    && let Some(suffix) = tokens.next()
                {
                    token = &rest[..token.len() + suffix.text.len()];
                }
                rest = &rest[token.len()..];
                if literal != 0 {
                    literal = literal.saturating_sub(token.len());
                    continue;
                }
                if token.trim().is_empty() || p.in_array {
                    continue;
                }
                match token {
                    "#" => {
                        let Some(len) = error_tail(rest) else {
                            pending.push(index);
                            break;
                        };
                        literal = len;
                        direct = false;
                        continue;
                    },
                    "(" => {
                        stack.push((call, formula_text, lookup.take()));
                        formula_text = false;
                        call = General;
                        direct = true;
                        continue;
                    },
                    ")" => {
                        if let Some((_, _, Some(lookup))) = stack.pop()
                            && lookup.argument >= 2
                            && (lookup.search.is_none() || lookup.search != lookup.result)
                        {
                            dynamic.push(index);
                        }
                        direct = false;
                        continue;
                    },
                    ";" | "," => {
                        if let Some((_, _, Some(lookup))) = stack.last_mut() {
                            lookup.argument += 1;
                        }
                        direct = true;
                        continue;
                    },
                    // Both operands bound the cells in an intersection. A
                    // structural change can also change the overlap itself.
                    "!" if change.rows().is_none() && {
                        let right = rest.trim_start();
                        right.starts_with('[')
                            || self
                                .name(
                                    f.at.sheet,
                                    &right[..crate::codec::formula::pieces::word(right)],
                                )
                                .is_some()
                    } =>
                    {
                        direct = false;
                        continue;
                    },
                    ":" | "!" => {
                        pending.push(index);
                        continue;
                    },
                    _ => {},
                }
                if rest.trim_start().starts_with('(')
                    && (token.starts_with(char::is_alphabetic) || token.starts_with('_'))
                {
                    let function = token.to_ascii_uppercase();
                    let short_name = function.rsplit('.').next();
                    lookup = match short_name {
                        Some("LOOKUP") => Some(Lookup::default()),
                        Some("SUMIF" | "AVERAGEIF") => Some(Lookup {
                            conditional: true,
                            ..Lookup::default()
                        }),
                        _ => None,
                    };
                    formula_text = matches!(function.as_str(), "FORMULA" | "FORMULATEXT");
                    call = sensitivity(&function, rows);
                    if matches!(scan, Scan::Sheets)
                        && (matches!(short_name, Some("SHEET" | "SHEETS"))
                            || matches!(call, Cell | Indirect)
                            || formula_text)
                    {
                        pending.push(index);
                        return expressions;
                    }
                    if change.rows().is_none() {
                        // A single literal A1 address is an ordinary input.
                        // Concatenation, a name or a mode flag can change
                        // the address and must take the dynamic path.
                        if call == Indirect
                            && matches!(scan, Scan::Splice)
                            && !named
                            && let Some((raw, tail)) = rest.trim_start()[1..]
                                .trim_start()
                                .strip_prefix('"')
                                .and_then(|s| s.split_once('"'))
                            && tail.trim_start().starts_with(')')
                            && self.name(f.at.sheet, raw).is_none()
                            && let Some((area, last)) = self.area(f.at.sheet, raw)
                            && area.sheet == last
                            && self
                                .tabs
                                .as_ref()
                                .is_none_or(|tabs| !tabs.renamed && tabs.added != Some(area.sheet))
                        {
                            inputs.push((area, index));
                            call = General;
                        }
                        if matches!(short_name, Some("SHEET" | "SHEETS")) {
                            call = OtherAxis;
                            if self.ordinal_changed(
                                f.at.sheet,
                                named,
                                short_name == Some("SHEETS"),
                                rest,
                            ) {
                                pending.push(index);
                            }
                        }
                        if let Some(tabs) = &self.tabs
                            && (matches!(call, Cell | Indirect)
                                || formula_text && (tabs.renamed || tabs.added == Some(f.at.sheet)))
                        {
                            pending.push(index);
                        }
                    }
                    if matches!(call, Offset | Indirect) {
                        if self.moved {
                            pending.push(index);
                            break;
                        }
                        dynamic.push(index);
                    }
                    if (moved || named)
                        && (call == Cell
                            || call == Position
                                && rest.trim_start()[1..].trim_start().starts_with(')'))
                    {
                        pending.push(index);
                    }
                    continue;
                }
                let arg = direct && rest.trim_start().starts_with([')', ',', ';']);
                direct = false;
                // Double quotes delimit text. Single quotes can denote a
                // column or row label, whose binding depends on the grid.
                if !(token.starts_with(['[', '$', '_', '\''])
                    || token.starts_with(char::is_alphabetic))
                    || token.eq_ignore_ascii_case("TRUE")
                    || token.eq_ignore_ascii_case("FALSE")
                {
                    continue;
                }
                let mut addr = token;
                if let Some(n) = self.name(f.at.sheet, token) {
                    let definition = body(&self.formulas[n].text);
                    if definition.eq_ignore_ascii_case("ROW()")
                        || definition.eq_ignore_ascii_case("COLUMN()")
                    {
                        if (named || moved)
                            && definition.eq_ignore_ascii_case(if rows {
                                "ROW()"
                            } else {
                                "COLUMN()"
                            })
                        {
                            pending.push(index);
                        }
                        continue;
                    }
                    if definition.starts_with('[')
                        && definition.ends_with(']')
                        && !definition[1..].contains('[')
                    {
                        addr = definition;
                    } else {
                        links.entry(n).or_default().push(index);
                        continue;
                    }
                } else if (!matches!(scan, Scan::Splice)
                    || self
                        .tabs
                        .as_ref()
                        .is_some_and(|tabs| tabs.count && tabs.added.is_none()))
                    && !token.starts_with('[')
                {
                    // Even a cell-shaped word can be an unknown database name.
                    pending.push(index);
                    break;
                }
                if matches!(addr, "[#REF!]" | "[.#REF!]") {
                    continue;
                }
                // The quoted IRI and its following # select another file,
                // even when that file has a sheet with a local name.
                if let Some(source) = addr.strip_prefix('[').map(str::trim_start)
                    && source.starts_with('\'')
                    && let Some(end) = crate::codec::formula::pieces::enclosed(source)
                    && source[end..].trim_start().starts_with('#')
                {
                    if arg
                        && let Some((_, _, lookup)) = stack.last_mut()
                        && lookup.as_ref().is_some_and(|l| l.argument == 2)
                    {
                        // A projected result stays in its external workbook.
                        *lookup = None;
                    }
                    continue;
                }
                // Calc preserves imported add-in calls as [n]!function(...).
                // The local arguments still participate in the scan.
                if rest.starts_with('!')
                    && addr
                        .strip_prefix('[')
                        .and_then(|s| s.strip_suffix(']'))
                        .is_some_and(|s| s.parse::<u32>().is_ok())
                {
                    literal = 1;
                    continue;
                }
                // A relative name denotes a displacement from its base cell.
                // Its operand can point at a different cell at every call site.
                // Repeated formulas likewise have only one shared cache.
                if (named || addr != token || f.repeated) && super::references::relative(addr) {
                    dynamic.push(index);
                }
                let Some((mut area, last)) = self.area(f.at.sheet, addr) else {
                    // An unresolved operand may read any shifted cell.
                    pending.push(index);
                    break;
                };
                if arg
                    && area.sheet == last
                    && let Some((_, _, Some(lookup))) = stack.last_mut()
                {
                    let shape = [0, 1].map(|i| area.hi[i] - area.lo[i]);
                    if lookup.argument == usize::from(!lookup.conditional) {
                        lookup.search = Some(shape);
                    } else if lookup.argument == 2 {
                        lookup.result = Some(shape);
                        if lookup.conditional
                            && change.rows().is_none()
                            && let Some(size) = lookup.search
                        {
                            area.hi = [0, 1].map(|d| area.lo[d] + size[d]);
                            lookup.result = Some(size);
                        }
                    }
                }
                // During the preliminary check a single possible reader
                // suffices. Leave the reverse index to the splice planner.
                if !matches!(scan, Scan::Splice) {
                    if area.sheet != last
                        || matches!(scan, Scan::Inputs(bounds) if area.overlaps(bounds))
                    {
                        pending.push(index);
                        return expressions;
                    }
                    continue;
                }
                // Only a direct range argument can inherit its function's
                // range semantics. Operators can force scalar intersection
                // first, even inside SUM, ROWS, or a call on the other axis.
                let kind = if arg {
                    stack.last().map_or(General, |frame| frame.0)
                } else {
                    General
                };
                if stack.iter().any(|frame| frame.1) {
                    expressions.add(area, index);
                    if arg && !self.writes.is_empty() && stack.last().is_some_and(|frame| frame.1) {
                        continue;
                    }
                }
                let position = stack.iter().any(|frame| matches!(frame.0, Position | Cell));
                let (lo, hi) = (area.lo[d], area.hi[d]);
                let pair = change.range(lo, hi);
                // Removing the only line in a database deletes its name.
                // Even a reader of the opposite dimension loses its input.
                if area.sheet == self.target && pair.is_none() {
                    pending.push(index);
                    continue;
                }
                if kind == OtherAxis {
                    continue;
                }
                if area.sheet != last {
                    if self
                        .tabs
                        .as_ref()
                        .is_some_and(|t| t.planes(area.sheet, last))
                    {
                        pending.push(index);
                    }
                    let planes = area.sheet.min(last)..=area.sheet.max(last);
                    for &sheet in self.sheets.values().filter(|s| planes.contains(s)) {
                        let part = Area { sheet, ..area };
                        if self.touched(part, change) {
                            pending.push(index);
                        }
                        inputs.push((part, index));
                    }
                    continue;
                }
                let translated = self.touched(area, change);
                let resized = translated && pair.is_none_or(|(a, b)| b - a != hi - lo);
                let reorder = translated
                    && lo != hi
                    && matches!(change,Change::Line{action:Action::Move{from,to},..} if (lo..=hi).contains(&from)||(lo..=hi).contains(&to));
                let aggregate = kind == Aggregate;
                // A deletion can take data with it. Keep SUM and similar
                // direct aggregates when the removed part was blank.
                let lost = aggregate
                    && resized
                    && self
                        .removed
                        .get(
                            self.removed
                                .partition_point(|&(_, end)| end < area.lo[1 - d]),
                        )
                        .is_some_and(|&(start, _)| start <= area.hi[1 - d]);
                if change.rows().is_some()
                    && ((translated && position)
                        || (resized || reorder)
                            && (!aggregate || self.inserted_data || lost || reorder && resized)
                        || (lo != hi
                            && !f.matrix
                            && !matches!(kind, Aggregate | Position | Length)
                            && (offset(area) != offset(f.at)
                                || named
                                || (moved && f.at.lo[d] != f.at.hi[d]))))
                {
                    pending.push(index);
                }
                if !matches!(kind, Position | Length) {
                    inputs.push((area, index));
                }
            }
        }
        expressions
    }

    pub(super) fn finish(
        mut self,
        grid: &Grid<'_>,
        change: Change<'_>,
        edits: &mut Vec<Splice>,
        added: &[crate::Row],
    ) -> Result<()> {
        if self.formulas.is_empty() {
            return Ok(());
        }
        self.inserted_data = added.iter().any(|row| !row.cells.is_empty());
        // INDIRECT can resolve a name that grew below the last stored row.
        self.moved |= self.inserted_data
            || self.names.values().any(|&i| {
                let name = &self.formulas[i];
                edits
                    .get(name.edit)
                    .is_some_and(|(r, _)| r.start == grid.spans[name.span].start)
            });
        let mut inputs = Vec::new();
        let mut links = HashMap::new();
        let mut pending = self
            .tabs
            .as_mut()
            .map_or_else(Vec::new, |tabs| std::mem::take(&mut tabs.circular));
        pending.append(&mut self.dirty);
        let mut dynamic = Vec::new();
        let mut expressions = self.scan(
            Scan::Splice,
            change,
            &mut inputs,
            &mut links,
            &mut pending,
            &mut dynamic,
        );
        // FORMULA reads the expression even when its value stays the same.
        if !expressions.scales.is_empty() {
            for f in &self.formulas {
                let span = &grid.spans[f.span];
                if span.local == "table-cell"
                    && edits
                        .get(f.edit)
                        .is_some_and(|(r, _)| r.start == span.start)
                {
                    expressions.visit(f.at, &mut pending);
                }
            }
        }
        if self.moved {
            pending.append(&mut dynamic);
        }
        if pending.is_empty() && self.writes.is_empty() {
            return Ok(());
        }
        let mut readers = Readers::default();
        for (area, index) in inputs {
            readers.add(area, index);
        }
        // Visit the newest input first. Once a result is reached, every
        // remaining cause is older, so each reader still needs one visit.
        let mut order = self.writes.last().map_or(0, |w| w.2);
        let mut followers = Vec::new();
        let mut seen = vec![false; self.formulas.len()];
        loop {
            let Some(i) = pending.pop() else {
                let Some((area, formula, position)) = self.writes.pop() else {
                    break;
                };
                order = position;
                readers.visit(area, &mut pending);
                if formula {
                    expressions.visit(area, &mut pending);
                }
                continue;
            };
            if std::mem::replace(&mut seen[i], true) {
                continue;
            }
            let f = &self.formulas[i];
            if let Some(next) = links.remove(&i) {
                pending.extend(next);
            }
            if grid.spans[f.span].local != "table-cell"
                || self
                    .supplied
                    .get(&(f.at.sheet, f.at.lo))
                    .is_some_and(|&at| at >= order)
            {
                continue;
            }
            pending.append(&mut dynamic);
            readers.visit(f.at, &mut pending);
            if f.matrix {
                self.members.visit(f.at, &mut followers);
            }
            grid.clear_result(f.span, Some(f.edit), edits, self.aliases)?;
        }
        followers.sort_unstable();
        followers.dedup();
        for span in followers {
            grid.clear_result(span, None, edits, self.aliases)?;
        }
        Ok(())
    }
}

impl Grid<'_> {
    fn clear_result(
        &self,
        index: usize,
        edit: Option<usize>,
        edits: &mut Vec<Splice>,
        aliases: bool,
    ) -> Result<()> {
        let s = &self.spans[index];
        let original = &self.xml[s.start..s.tag_end];
        let changed = edit
            .and_then(|i| edits.get_mut(i))
            .filter(|e| e.0.start == s.start);
        let tag = changed
            .as_ref()
            .and_then(|e| std::str::from_utf8(&e.1).ok())
            .unwrap_or(original);
        let (name, mut attrs, empty) = sf::tag_parts(tag)?;
        let old_len = attrs.len();
        let mut resolved = if aliases {
            crate::advanced::resolved_attributes(self.xml, self.spans, index)?
        } else {
            Vec::new()
        }
        .into_iter();
        attrs.retain(|(key, _)| {
            if key == "xmlns" || key.starts_with("xmlns:") {
                return true;
            }
            let attr = resolved.next();
            let (office, calc, local) = if let Some(a) = &attr {
                (
                    a.namespace.as_deref() == Some(sf::OFFICE),
                    a.namespace.as_deref() == Some(sf::CALCEXT),
                    a.local.as_str(),
                )
            } else {
                (
                    key.starts_with("office:"),
                    key.starts_with("calcext:"),
                    key.rsplit(':').next().unwrap_or(""),
                )
            };
            !((office || calc) && local == "value-type"
                || office
                    && matches!(
                        local,
                        "value"
                            | "string-value"
                            | "date-value"
                            | "time-value"
                            | "boolean-value"
                            | "currency"
                    ))
        });
        if old_len != attrs.len() {
            // A replacement start tag must be compact even if the input
            // used additional spaces around its attributes.
            let new = sf::render_tag(&name, &attrs, empty);
            if let Some(e) = changed {
                e.1 = new.into_bytes();
            } else {
                put(edits, s.start..s.tag_end, new);
            }
        }
        for p in self.spans[index + 1..]
            .iter()
            .take_while(|p| p.start < s.end)
            .filter(|p| p.parent == Some(index) && sf::is_element(p, sf::TEXT, "p"))
        {
            put(edits, p.start..p.end, String::new());
        }
        Ok(())
    }
}

#[cfg(test)]
thread_local! {
    static OWNED_ADDRESSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[test]
fn local_dependencies_avoid_owned_address_parts() {
    let results = Results::default();
    OWNED_ADDRESSES.set(0);
    for (reference, lo, hi) in [
        ("[.A1]", [0, 0], [0, 0]),
        ("[.$A1:.C$4]", [0, 0], [3, 2]),
        ("[.B$8:.$A2]", [1, 0], [7, 1]),
    ] {
        let bounds = results
            .area(5, reference)
            .map(|(area, last)| (area.sheet, area.lo, area.hi, last));
        assert_eq!(bounds, Some((5, lo, hi, 5)), "{reference}");
    }
    assert_eq!(OWNED_ADDRESSES.get(), 0);
}
