//! Track the inputs of each cached result at its original address. Pure
//! translations use the same row rebuild as whole-row moves, keeping the
//! FormulaValue, options and any String companions intact.

mod table;

use super::*;
use crate::formula::{ShiftFormula, resolve_shared_reference};
use std::collections::{HashMap, HashSet};

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum Source {
    Cell(usize, u16, u16),
    Text(usize, u16, u16),
    Presence(usize, u16, u16),
    GroupText(usize, u16, u16),
    AnyText,
    Indirect,
    Offsets(usize),
    Name(u32),
    Address(u32),
    Shape(u32),
    // The boolean selects callers that moved (true) or stayed put (false).
    Caller(u32, bool),
    Intersection(u32, bool),
    Group(usize, u16, u16),
    Table(usize, u16, u16),
}

impl Source {
    // One comparison per link. A BoundSheet offset occupies 32 bits,
    // leaving 24 bits for a BIFF8 cell and a byte for the source kind.
    fn key(self) -> u64 {
        let cell = |sheet: usize, row: u16, col: u16| {
            ((sheet as u64) << 24) | (u64::from(row) << 8) | u64::from(col)
        };
        match self {
            Self::Cell(s, r, c) => cell(s, r, c),
            Self::Text(s, r, c) => (7 << 56) | cell(s, r, c),
            Self::Presence(s, r, c) => (8 << 56) | cell(s, r, c),
            Self::GroupText(s, r, c) => (9 << 56) | cell(s, r, c),
            Self::AnyText => 10 << 56,
            Self::Indirect => 12 << 56,
            Self::Offsets(sheet) => (13 << 56) | sheet as u64,
            Self::Table(s, r, c) => (11 << 56) | cell(s, r, c),
            Self::Group(s, r, c) => (1 << 56) | cell(s, r, c),
            Self::Name(n) => (2 << 56) | u64::from(n),
            Self::Address(n) => (3 << 56) | u64::from(n),
            Self::Shape(n) => (4 << 56) | u64::from(n),
            Self::Caller(n, moved) => (5 << 56) | (u64::from(moved) << 32) | u64::from(n),
            Self::Intersection(n, moved) => (6 << 56) | (u64::from(moved) << 32) | u64::from(n),
        }
    }
}

#[derive(Clone, Copy)]
enum Usage {
    Text(bool),
    Position,
    Coordinates,
    Visible,
    Aggregate,
    Cell,
    Area,
    Implicit,
    Returned,
}

// Shared formulas and relative names use offsets from each caller.
// An unqualified reference uses the caller's sheet as well.
struct Template(Option<usize>, [u16; 4], Usage);

#[derive(Default)]
pub(super) struct Results {
    pub(super) track_text: bool,
    pub(super) date_changed: bool,
    pub(super) visibility: Vec<(usize, u16)>,
    pub(super) renamed: Vec<usize>,
    pub(super) tab_order: Vec<usize>,
    pub(super) changed_spans: Vec<bool>,
    pub(super) count_changed: bool,
    sheet: usize,
    whole_lines: bool,
    array: bool,
    target: usize,
    positions: Vec<usize>,
    name: u32,
    owner: Option<Source>,
    cells: Vec<(usize, Source)>,
    written: HashSet<u64>,
    substitutions: table::Substitutions,
    pending: Vec<Source>,
    dynamic: Vec<Source>,
    offsets: HashMap<usize, Vec<Source>>,
    name_changed: bool,
    renamed_name: Option<u32>,
    pub(super) cells_moved: bool,
    links: Vec<(Source, Source)>,
    ranges: Vec<(usize, Area, Source)>,
    templates: HashMap<Source, Vec<Template>>,
    group_names: HashMap<Source, Vec<Source>>,
    participants: Vec<(Source, Source)>,
    positional_groups: HashSet<Source>,
}

impl Results {
    pub(super) fn new(bounds: &[BoundSheet], tab: usize) -> Self {
        Self {
            target: bounds[tab].position as usize,
            positions: bounds.iter().map(|bound| bound.position as usize).collect(),
            ..Self::default()
        }
    }

    pub(super) fn for_axis(bounds: &[BoundSheet], tab: usize) -> Self {
        Self {
            whole_lines: true,
            ..Self::new(bounds, tab)
        }
    }

    pub(super) fn for_writes(bounds: &[BoundSheet], renamed: Vec<usize>) -> Self {
        Self {
            target: usize::MAX,
            name_changed: !renamed.is_empty(),
            renamed,
            ..Self::for_axis(bounds, 0)
        }
    }

    pub(super) fn write(&mut self, tab: usize, cell: Reference, formula: bool, presence: bool) {
        let (s, r, c) = (self.positions[tab], cell.row(), u16::from(cell.column()));
        let source = Source::Cell(s, r, c);
        self.written.insert(source.key());
        self.pending.push(source);
        if formula {
            self.pending.push(Source::Text(s, r, c));
        }
        if presence {
            self.pending.push(Source::Presence(s, r, c));
        }
    }

    pub(super) fn restore(&mut self, sheet: usize, row: u16, col: u8) {
        self.pending.push(Source::Cell(sheet, row, col.into()));
    }

    pub(super) fn change_name(&mut self, definition: Option<u32>, renamed: Option<u32>) {
        // INDIRECT can resolve a new spelling even without a PtgName.
        self.name_changed = true;
        self.renamed_name = renamed;
        if let Some(index) = definition {
            self.pending.push(Source::Name(index));
        }
    }

    pub(super) fn unknown(&mut self) {
        if let Some(owner) = self.owner {
            self.dynamic.push(owner);
        }
    }

    pub(super) fn begin(
        &mut self,
        index: usize,
        record: &RawRecord,
        p: &[u8],
        band: Band,
    ) -> Result<()> {
        self.array = record.kind == ARRAY;
        match record.kind {
            0x0809 => {
                self.sheet = record.start;
            },
            FORMULA => {
                let cell = Source::Cell(
                    self.sheet,
                    binary::read_u16_le_at(p, 0)?,
                    binary::read_u16_le_at(p, 2)?,
                );
                if p.get(22) == Some(&2) {
                    self.table_member(cell, formula_tokens(p)?);
                }
                if self.written.is_empty() || !self.written.contains(&cell.key()) {
                    self.cells.push((index, cell));
                }
                self.owner = Some(cell);
            },
            TABLE => {
                self.table(index, p, band)?;
                self.owner = None;
            },
            LBL => {
                self.name += 1;
                self.owner = Some(Source::Name(self.name));
                if !self.tab_order.is_empty()
                    && let Some(tab) = binary::read_u16_le_at(p, 8)?.checked_sub(1)
                    && self.tab_order.get(usize::from(tab)) == Some(&usize::MAX)
                {
                    self.pending.push(Source::Name(self.name));
                    self.name_changed = true;
                }
                if (!self.tab_order.is_empty() || !self.renamed.is_empty())
                    && let Some(name) = crate::sheet_features::edit::defined_name(p)
                    && (name.eq_ignore_ascii_case("_xlfn.SHEET")
                        || self.count_changed && name.eq_ignore_ascii_case("_xlfn.SHEETS"))
                {
                    self.pending.push(Source::Name(self.name));
                }
            },
            // The group record immediately follows its anchor Formula.
            ARRAY | SHARED_FORMULA => {
                if let Some(Source::Cell(sheet, r, c)) = self.owner {
                    self.owner = Some(Source::Group(sheet, r, c));
                }
            },
            _ => self.owner = None,
        }
        Ok(())
    }

    pub(super) fn anchor(&mut self, row: u16, col: u16) {
        if let Some(owner) = self.owner {
            self.participants
                .push((Source::Group(self.sheet, row, col), owner));
        }
    }

    fn changed_text(&mut self, owner: Source) {
        if !self.track_text {
            return;
        }
        match owner {
            Source::Cell(s, r, c) => self.pending.push(Source::Text(s, r, c)),
            Source::Group(s, r, c) => self.pending.push(Source::GroupText(s, r, c)),
            _ => {},
        }
    }

    pub(super) fn scan(
        &mut self,
        tokens: &[u8],
        xti: &ExternSheets,
        band: Band,
    ) -> Option<ShiftFormula> {
        // Workbook certification admits relative offsets only in templates.
        let ordinary = self.whole_lines
            && (matches!(self.owner, Some(Source::Cell(..)))
                || self.target != usize::MAX && matches!(self.owner, Some(Source::Name(_))));
        let local_name = |index: Option<u16>| {
            index.is_none_or(|i| {
                xti.entries
                    .get(usize::from(i))
                    .is_some_and(|e| Some(e.0) == xti.self_book)
            })
        };
        let formula = ShiftFormula::scan(
            tokens,
            band.vertical,
            (!ordinary).then_some((0, 0)),
            &|index, n| local_name(index) && xti.average_if_names.binary_search(&n).is_ok(),
            &|index, n| {
                if !local_name(index) {
                    return None;
                }
                xti.observers
                    .binary_search_by_key(&n, |v| v.0)
                    .ok()
                    .map(|i| xti.observers[i].1)
            },
        )?;
        let Some(owner) = self.owner else {
            return Some(formula);
        };
        if self.date_changed && formula.date_sensitive {
            self.pending.push(owner);
        }
        if formula.computed_text {
            self.links.push((Source::AnyText, owner));
        }
        let moved = self.moved(owner, band);
        if formula.dynamic {
            self.dynamic.push(owner);
        }
        let mut origin = formula.origin;
        for (base, span) in &formula.offset_bases {
            if let Some(at) = *span
                && !self.array
            {
                if let Source::Name(n) = owner
                    && formula.returned(at)
                {
                    self.pending.push(Source::Intersection(n, true));
                } else {
                    origin |= formula.implicit(at) || formula.returned(at);
                }
            }
            let sheet = match base {
                None => Some(self.sheet),
                Some(i) => xti
                    .entries
                    .get(usize::from(*i))
                    .and_then(|&(book, first, last)| {
                        if Some(book) == xti.self_book && first >= 0 && first == last {
                            self.positions.get(first as usize).copied()
                        } else {
                            None
                        }
                    }),
            };
            if let Some(sheet) = sheet {
                self.offsets.entry(sheet).or_default().push(owner);
            } else {
                self.dynamic.push(owner);
            }
        }
        if origin {
            if let Source::Name(n) = owner {
                self.pending.push(Source::Caller(n, true));
            } else if moved {
                self.pending.push(owner);
            } else if self.whole_lines && !self.array && matches!(owner, Source::Group(..)) {
                // A line inserted inside a shared group can move only a
                // suffix of the cells evaluating ROW() or COLUMN().
                self.positional_groups.insert(owner);
            }
        }
        // A name can pass on a range without using its shape, or read the
        // position of the cell evaluating it. Resolve both at the caller.
        let shape = match owner {
            Source::Name(n) if formula.alias => Source::Shape(n),
            _ => owner,
        };
        let named = matches!(owner, Source::Name(_));
        let value_class = |at: usize| {
            tokens[at] & 0x60 == 0x40
                || formula.implicit(at)
                || (formula.returned(at) && (!named || tokens[at] & 0x60 == 0x60))
        };
        for &(at, index, n) in &formula.names {
            if !local_name(index) {
                continue;
            }
            if self.renamed_name == Some(n) {
                self.changed_text(owner);
            }
            let name = Source::Name(n);
            self.links.push((name, owner));
            if self.templates.contains_key(&name) {
                match owner {
                    Source::Cell(..) => self.participants.push((name, owner)),
                    Source::Group(..) if self.array => self.participants.push((name, owner)),
                    Source::Group(..) => self.group_names.entry(owner).or_default().push(name),
                    _ => {},
                }
            }
            if let Source::Name(m) = owner {
                self.links.push((Source::Address(n), Source::Address(m)));
                for caller in [false, true] {
                    let next = Source::Caller(m, caller);
                    self.links.push((Source::Caller(n, caller), next));
                    if formula.alias || (formula.returned(at) && !value_class(at)) {
                        self.links.push((
                            Source::Intersection(n, caller),
                            Source::Intersection(m, caller),
                        ));
                    } else if value_class(at) {
                        self.links.push((Source::Intersection(n, caller), next));
                    }
                }
            } else {
                self.links.push((Source::Caller(n, moved), owner));
                if !self.array && value_class(at) {
                    self.links.push((Source::Intersection(n, moved), owner));
                }
            }
            if formula.positional(at) {
                self.links.push((Source::Address(n), owner));
            }
            if !formula.aggregate(at) {
                self.links.push((Source::Shape(n), shape));
            }
        }
        let array = self.array;
        let writes = self.target == usize::MAX;
        let usage = |span, prefix: usize| {
            let at = match span {
                crate::formula::FormulaReferenceSpan::Cell { row, .. } => row,
                crate::formula::FormulaReferenceSpan::Area { first_row, .. } => first_row,
            };
            if writes && formula.visible.iter().any(|args| args.contains(&at)) {
                Usage::Visible
            } else if writes && formula.coordinates.contains(&(at - prefix)) {
                // ROW, COLUMN, ROWS and COLUMNS use only the coordinates
                // of a direct reference. No address changes in a value edit.
                Usage::Coordinates
            } else if let Some(&(_, presence)) = formula
                .text
                .iter()
                .find(|&&(start, _)| start + prefix == at)
            {
                Usage::Text(presence)
            } else if formula.positional(at) {
                Usage::Position
            } else if !array
                && value_class(at - prefix)
                && matches!(span, crate::formula::FormulaReferenceSpan::Area { .. })
            {
                Usage::Implicit
            } else if named
                && formula.returned(at - prefix)
                && matches!(span, crate::formula::FormulaReferenceSpan::Area { .. })
            {
                Usage::Returned
            } else if formula.aggregate(at) {
                Usage::Aggregate
            } else if matches!(span, crate::formula::FormulaReferenceSpan::Area { .. }) {
                Usage::Area
            } else {
                Usage::Cell
            }
        };
        for &span in &formula.same {
            if named && writes {
                self.templates.entry(owner).or_default().push(Template(
                    None,
                    dependencies::values(tokens, span),
                    usage(span, 1),
                ));
                continue;
            }
            self.input(
                band,
                owner,
                self.sheet,
                dependencies::values(tokens, span),
                usage(span, 1),
                shape,
            );
        }
        for reference in &formula.three {
            let Some(span) = reference.reference else {
                continue;
            };
            let i = reference.extern_sheet;
            if let Some(&(book, first, last)) = xti.entries.get(usize::from(i))
                && Some(book) == xti.self_book
                && first >= 0
                && last >= 0
                && (first.max(last) as usize) < self.positions.len()
            {
                // A reference spanning unedited sheets can still read
                // a result invalidated by the shift on another sheet.
                let values = dependencies::values(tokens, span);
                let how = usage(span, 3);
                if let Some(&changed) = self.changed_spans.get(usize::from(i)) {
                    let order =
                        &self.tab_order[first.min(last) as usize..=first.max(last) as usize];
                    // A reversal preserves a direct aggregate's inputs, but
                    // other consumers can observe their order.
                    if changed || (!matches!(how, Usage::Aggregate) && !order.is_sorted()) {
                        self.pending.push(owner);
                    }
                    if changed || order.first() > order.last() {
                        self.changed_text(owner);
                    }
                }
                if self.renamed.contains(&(first as usize))
                    || self.renamed.contains(&(last as usize))
                {
                    self.changed_text(owner);
                }
                for sheet in first.min(last)..=first.max(last) {
                    if named && writes && (values[2] | values[3]) & 0xc000 != 0 {
                        self.templates.entry(owner).or_default().push(Template(
                            Some(self.positions[sheet as usize]),
                            values,
                            how,
                        ));
                        continue;
                    }
                    self.input(
                        band,
                        owner,
                        self.positions[sheet as usize],
                        values,
                        how,
                        shape,
                    );
                }
            }
        }
        for &span in &formula.offsets {
            self.templates.entry(owner).or_default().push(Template(
                None,
                dependencies::values(tokens, span),
                usage(span, 1),
            ));
        }
        Some(formula)
    }

    fn moved(&self, owner: Source, band: Band) -> bool {
        matches!(owner, Source::Cell(sheet, r, c) | Source::Group(sheet, r, c)
            if sheet == self.target && band.whole(Area::cell(r, c)))
    }

    fn input(
        &mut self,
        band: Band,
        owner: Source,
        sheet: usize,
        values: [u16; 4],
        usage: Usage,
        shape: Source,
    ) {
        if matches!(usage, Usage::Coordinates) {
            return;
        }
        let [a, b, x, y] = values;
        let area = Area::new(a, x & 255, b, y & 255);
        if matches!(usage, Usage::Visible) {
            let first = self
                .visibility
                .partition_point(|&p| p < (sheet, area.first_row));
            if self
                .visibility
                .get(first)
                .is_some_and(|&p| p <= (sheet, area.last_row))
            {
                self.pending.push(owner);
            }
        }
        if let Usage::Text(presence) = usage {
            let key = if presence {
                Source::Presence(sheet, area.first_row, area.first_column)
            } else {
                Source::Text(sheet, area.first_row, area.first_column)
            };
            self.links.push((key, owner));
        }
        let [first, last, x, y] = band.axes(area);
        // A value-class area selects by the caller's row or column.
        // Translating both together preserves the selected cell. A name
        // can pass a reference on to either a scalar or an aggregate.
        if first != last {
            let translated = sheet == self.target && band.whole(area);
            if let Source::Name(n) = owner
                && (matches!(shape, Source::Shape(_)) || matches!(usage, Usage::Returned))
            {
                self.pending.push(Source::Intersection(n, !translated));
            } else if matches!(usage, Usage::Implicit) {
                if let Source::Name(n) = owner {
                    self.pending.push(Source::Caller(n, !translated));
                } else if self.moved(owner, band) != translated {
                    self.pending.push(owner);
                    return;
                }
            }
        }
        if sheet == self.target && band.touches(area) {
            if self.track_text && band.moved(area).ok().flatten() != Some(area) {
                self.changed_text(owner);
            }
            // A name can move or grow entirely beyond the stored cells.
            // INDIRECT may read it by spelling rather than a name token.
            if matches!(owner, Source::Name(_)) && band.moved(area).ok().flatten() != Some(area) {
                self.name_changed = true;
            }
            let [_, _, low, high] = band.axes(band.area);
            // A pinned PtgArea may collapse to one line. It is still an
            // area on the inverse shift, unlike a single PtgRef.
            let pinned = (first != last
                || self.whole_lines
                    && matches!(usage, Usage::Area | Usage::Implicit | Usage::Returned))
                && last == if band.vertical { u16::MAX } else { 255 };
            // A partial shift can reorder values, and deleting cells can
            // remove data. Whole-line deletions admit only empty lines.
            let resized = !band.whole(area) || pinned;
            let blanks_only = self.whole_lines || (band.insert && low <= x && y <= high);
            if matches!(usage, Usage::Position) || (resized && !blanks_only) {
                self.pending.push(owner);
                return;
            }
            if resized && !matches!(usage, Usage::Aggregate) {
                self.pending.push(shape);
            }
            if let Source::Name(n) = owner {
                self.pending.push(Source::Address(n));
            }
        }
        if !matches!(usage, Usage::Text(_)) {
            self.link(sheet, area, owner);
        }
    }

    fn link(&mut self, sheet: usize, area: Area, owner: Source) {
        if area.first_row == area.last_row && area.first_column == area.last_column {
            self.links.push((
                Source::Cell(sheet, area.first_row, area.first_column),
                owner,
            ));
        } else {
            self.ranges.push((sheet, area, owner));
        }
    }

    fn follow_groups(&mut self, band: Band) {
        let templates = std::mem::take(&mut self.templates);
        let group_names = std::mem::take(&mut self.group_names);
        for (anchor, member) in std::mem::take(&mut self.participants) {
            if matches!(anchor, Source::Group(..)) {
                self.links.push((anchor, member));
                if self.positional_groups.contains(&anchor) && self.moved(member, band) {
                    self.pending.push(member);
                }
                self.substitutions.member(anchor, member);
            }
            if self.track_text
                && let (Source::Group(s, r, c), Source::Cell(_, row, col)) = (anchor, member)
            {
                self.links
                    .push((Source::GroupText(s, r, c), Source::Text(s, row, col)));
            }
            let (Source::Cell(sheet, row, col) | Source::Group(sheet, row, col)) = member else {
                continue;
            };
            let names = group_names.get(&anchor).into_iter().flatten();
            let offsets = std::iter::once(&anchor)
                .chain(names)
                .filter_map(|key| templates.get(key))
                .flatten();
            for &Template(tab, [a, b, x, y], usage) in offsets {
                if let (Ok((r, c)), Ok((s, d))) = (
                    resolve_shared_reference(a, x, Some((row, col))),
                    resolve_shared_reference(b, y, Some((row, col))),
                ) {
                    self.input(
                        band,
                        member,
                        tab.unwrap_or(sheet),
                        [r, s, c, d],
                        usage,
                        member,
                    );
                }
            }
        }
    }

    pub(super) fn affected(mut self, band: Band) -> Vec<usize> {
        // A nested name can pass on a relative reference, including via
        // a forward reference. Its caller cannot be resolved in the Lbl.
        if self
            .templates
            .keys()
            .any(|key| matches!(key, Source::Name(_)))
        {
            for &(input, reader) in &self.links {
                if matches!(reader, Source::Name(_)) && self.templates.contains_key(&input) {
                    self.dynamic.push(reader);
                }
            }
        }
        if self.cells_moved || self.name_changed || !self.tab_order.is_empty() {
            self.pending.append(&mut self.dynamic);
        }
        if self.cells_moved
            && let Some(readers) = self.offsets.remove(&self.target)
        {
            self.pending.extend(readers);
        }
        // A name may have no readers of the affected kind. Avoid
        // indexing the whole workbook when there is no such reader.
        if self.visibility.is_empty()
            && self.positional_groups.is_empty()
            && self.pending.iter().all(|key| {
                matches!(
                    key,
                    Source::Address(_) | Source::Caller(..) | Source::Intersection(..)
                )
            })
        {
            let seeds: HashSet<_> = self.pending.iter().map(|s| s.key()).collect();
            if !self
                .templates
                .keys()
                .any(|k| matches!(k, Source::Group(sheet, ..) if *sheet == self.target))
                && (seeds.is_empty()
                    || !self.links.iter().any(|(k, _)| {
                        !matches!(k, Source::Cell(..) | Source::Group(..) | Source::Name(_))
                            && seeds.contains(&k.key())
                    }))
            {
                return Vec::new();
            }
        }
        self.follow_groups(band);
        if self.pending.is_empty() {
            return Vec::new();
        }
        // Group readers by key instead of allocating a vector for
        // every input, most of which are never reached by this edit.
        let mut links: Vec<_> = self
            .links
            .into_iter()
            .map(|(input, reader)| (input.key(), reader))
            .collect();
        links.sort_unstable_by_key(|&(input, _)| input);
        let mut ordinary = self.pending;
        let mut affected = HashSet::new();
        let mut ranges = Ranges::default();
        for (sheet, area, reader) in self.ranges {
            ranges.insert(sheet, area, reader);
        }
        let inputs = self.substitutions.separate(&mut ordinary);
        let mut seen = HashMap::new();
        let mut pending = Vec::new();
        // A model excludes at most two inputs. On the third distinct
        // cause, propagate the change unconditionally in the final pass.
        // This bounds the work even for chains of tables in a large batch.
        for input in inputs.into_iter().map(Some).chain([None]) {
            if let Some(input) = input {
                pending.push(input);
            } else {
                pending = std::mem::take(&mut ordinary);
            }
            let cause = input.map(Source::key);
            while let Some(key) = pending.pop() {
                let id = key.key();
                if let Some(origin) = cause {
                    let last = seen.entry(id).or_insert((0, 0));
                    if last.0 == origin || last.1 == 3 {
                        continue;
                    }
                    *last = (origin, last.1 + 1);
                    if last.1 == 3 {
                        ordinary.push(key);
                        continue;
                    }
                } else if !affected.insert(id) {
                    continue;
                }
                match key {
                    Source::Indirect => {
                        pending.extend_from_slice(&self.dynamic);
                        continue;
                    },
                    Source::Offsets(sheet) => {
                        pending.extend_from_slice(&self.offsets[&sheet]);
                        continue;
                    },
                    _ => {},
                }
                if matches!(key, Source::Text(..)) {
                    pending.push(Source::AnyText);
                }
                let first = links.partition_point(|&(input, _)| input < id);
                for &(input, reader) in &links[first..] {
                    if input != id {
                        break;
                    }
                    if !cause.is_some_and(|origin| self.substitutions.blocks(origin, id, reader)) {
                        pending.push(reader);
                    }
                }
                if let Source::Cell(sheet, row, col) = key {
                    // INDIRECT can read any cleared result. A direct OFFSET
                    // or implied range observes changes on its base sheet.
                    if !self.dynamic.is_empty() {
                        pending.push(Source::Indirect);
                    }
                    if self.offsets.contains_key(&sheet) {
                        pending.push(Source::Offsets(sheet));
                    }
                    ranges.visit(sheet, row, col, &mut pending, cause.is_some());
                }
            }
            ranges.resume(&seen);
        }
        self.cells
            .into_iter()
            .filter_map(|(i, cell)| {
                (affected.contains(&cell.key())
                    || !seen.is_empty() && seen.contains_key(&cell.key()))
                .then_some(i)
            })
            .collect()
    }

    pub(super) fn invalidate(
        self,
        band: Band,
        workbook: &mut [u8],
        records: &[RawRecord],
    ) -> Vec<usize> {
        let mut strings = Vec::new();
        for i in self.affected(band) {
            let rec = &records[i];
            clear_at(workbook, rec.start);
            if rec.kind == FORMULA && string_records(records, i).is_some() {
                strings.push(rec.start);
            }
        }
        strings
    }
}

// Both FormulaValue and the TABLE flags begin six bytes into the payload.
pub(super) fn clear_at(workbook: &mut [u8], start: usize) {
    let field = start + 10;
    if workbook[start..start + 2] == TABLE.to_le_bytes() {
        workbook[field] |= 1;
    } else {
        workbook[field..field + 8].copy_from_slice(&crate::records::PENDING_RESULT[..8]);
        workbook[field + 8] |= 1;
    }
}

pub(super) fn string_records(records: &[RawRecord], i: usize) -> Option<std::ops::Range<usize>> {
    let mut next = i + 1;
    if matches!(records.get(next)?.kind, ARRAY | TABLE | SHARED_FORMULA) {
        next += 1;
    }
    let string = records.get(next)?;
    if string.kind != STRING {
        return None;
    }
    while records
        .get(next + 1)
        .is_some_and(|rec| rec.kind == CONTINUE)
    {
        next += 1;
    }
    Some(string.start..records[next].end)
}

// Index an area in at most four blocks, each at least as wide and tall
// as the area. This avoids expanding whole columns or rescanning all the
// ranges for each link in a long chain of dependent formulas.
#[derive(Default)]
struct Ranges {
    sizes: Vec<(u32, u32)>,
    blocks: HashMap<u64, Vec<(Area, Source)>>,
    deferred: Vec<(u64, Area, Source)>,
}

impl Ranges {
    // The doubled centres need 17 row bits and 9 column bits.
    fn block(sheet: usize, row: u32, col: u32) -> u64 {
        ((sheet as u64) << 26) | (u64::from(row) << 9) | u64::from(col)
    }

    fn insert(&mut self, sheet: usize, area: Area, reader: Source) {
        let extent = |a: u16, b: u16| (u32::from(b - a) + 1).next_power_of_two();
        let h = extent(area.first_row, area.last_row);
        let w = extent(area.first_column, area.last_column);
        if !self.sizes.contains(&(h, w)) {
            self.sizes.push((h, w));
        }
        // A block's centre in doubled coordinates identifies its level too.
        for r in u32::from(area.first_row) / h..=u32::from(area.last_row) / h {
            for c in u32::from(area.first_column) / w..=u32::from(area.last_column) / w {
                self.blocks
                    .entry(Self::block(sheet, (2 * r + 1) * h, (2 * c + 1) * w))
                    .or_default()
                    .push((area, reader));
            }
        }
    }
    fn visit(
        &mut self,
        sheet: usize,
        row: u16,
        col: u16,
        pending: &mut Vec<Source>,
        conditional: bool,
    ) {
        let key = |v: u16, n: u32| (2 * (u32::from(v) / n) + 1) * n;
        for &(h, w) in &self.sizes {
            let block = Self::block(sheet, key(row, h), key(col, w));
            if let Some(entries) = self.blocks.get_mut(&block) {
                entries.retain(|&(a, reader)| {
                    let hit = a.overlaps(Area::cell(row, col));
                    if hit {
                        if conditional {
                            self.deferred.push((block, a, reader));
                        }
                        pending.push(reader);
                    }
                    !hit
                });
            }
        }
    }

    // A range only needs one hit per cause. Further inputs may still
    // affect a table that substituted the previous input.
    fn resume(&mut self, seen: &HashMap<u64, (u64, u8)>) {
        for (block, area, reader) in self.deferred.drain(..) {
            if !seen.get(&reader.key()).is_some_and(|&(_, n)| n == 3) {
                self.blocks.entry(block).or_default().push((area, reader));
            }
        }
    }
}
