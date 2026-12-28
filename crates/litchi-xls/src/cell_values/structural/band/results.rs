//! Track the inputs of each cached result at its original address. Pure
//! translations use the same row rebuild as whole-row moves, keeping the
//! FormulaValue, options and any String companions intact.

use super::*;
use crate::cell_values::{FormulaCache, encode_formula_cache};
use crate::formula::{ShiftFormula, resolve_shared_reference};
use crate::formula_metadata::visit_formula_names;
use std::collections::{HashMap, HashSet};
pub(super) fn empty() -> [u8; 8] {
    encode_formula_cache(&FormulaCache::Empty)
}

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum Source {
    Cell(usize, u16, u16),
    Name(u32),
    Address(u32),
    Group(usize, u16, u16),
}

#[derive(Default)]
pub(super) struct Results {
    sheet: usize,
    position_only: bool,
    positions: Vec<usize>,
    name: u32,
    owner: Option<Source>,
    cells: Vec<(usize, Source)>,
    pending: Vec<Source>,
    links: Vec<(Source, Source)>,
    ranges: Vec<(usize, Area, Source)>,
    templates: HashMap<Source, Vec<([u16; 4], bool)>>,
    participants: Vec<(Source, Source)>,
}

impl Results {
    pub(super) fn new(bounds: &[BoundSheet]) -> Self {
        Self {
            positions: bounds.iter().map(|bound| bound.position as usize).collect(),
            ..Self::default()
        }
    }

    pub(super) fn for_axis(bounds: &[BoundSheet]) -> Self {
        Self {
            position_only: true,
            ..Self::new(bounds)
        }
    }

    pub(super) fn begin(&mut self, index: usize, record: &RawRecord, p: &[u8]) -> Result<()> {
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
                self.cells.push((index, cell));
                self.owner = Some(cell);
            },
            LBL => {
                self.name += 1;
                self.owner = Some(Source::Name(self.name));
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

    pub(super) fn scan(
        &mut self,
        tokens: &[u8],
        kind: u16,
        xti: &ExternSheets,
        band: Band,
        tab: usize,
    ) -> Option<ShiftFormula> {
        let formula = ShiftFormula::scan(tokens, band.vertical)?;
        let Some(owner) = self.owner else {
            return Some(formula);
        };
        let local = self.sheet == self.positions[tab];
        if formula.origin
            && local
            && let Source::Cell(_, row, col) | Source::Group(_, row, col) = owner
            && band.whole(Area::cell(row, col))
        {
            self.pending.push(owner);
        }
        // A translated name still supplies the same value. Only a reader
        // of its address (possibly through another name) needs to recalculate.
        let internal = |index: Option<u16>| {
            index.is_none_or(|i| {
                xti.entries
                    .get(usize::from(i))
                    .is_some_and(|e| Some(e.0) == xti.self_book)
            })
        };
        let _ = visit_formula_names(tokens, kind, &mut |index, n| {
            if internal(index) {
                self.links.push((Source::Name(n), owner));
                if let Source::Name(m) = owner {
                    self.links.push((Source::Address(n), Source::Address(m)));
                }
            }
        });
        for range in &formula.addresses {
            let _ = visit_formula_names(&tokens[range.clone()], kind, &mut |index, n| {
                if internal(index) {
                    self.links.push((Source::Address(n), owner));
                }
            });
        }
        for &span in &formula.same {
            self.input(
                band,
                tab,
                owner,
                self.sheet,
                dependencies::values(tokens, span),
                formula.positional(span),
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
                && first == last
                && let Some(&pos) = self.positions.get(first as usize)
            {
                self.input(
                    band,
                    tab,
                    owner,
                    pos,
                    dependencies::values(tokens, span),
                    formula.positional(span),
                );
            }
        }
        for &span in &formula.offsets {
            self.templates.entry(owner).or_default().push((
                dependencies::values(tokens, span),
                local && formula.positional(span),
            ));
        }
        Some(formula)
    }

    fn input(
        &mut self,
        band: Band,
        tab: usize,
        owner: Source,
        sheet: usize,
        values: [u16; 4],
        positional: bool,
    ) {
        let [a, b, x, y] = values;
        let area = Area::new(a, x & 255, b, y & 255);
        if sheet == self.positions[tab] && band.touches(area) {
            let [first, last, _, _] = band.axes(area);
            // Translation keeps values in the same order, unless an
            // edge is pinned or the address itself is an input.
            let pinned = first != last && last == if band.vertical { u16::MAX } else { 255 };
            if (!self.position_only && (!band.whole(area) || pinned)) || positional {
                self.pending.push(owner);
                return;
            }
            if let Source::Name(n) = owner {
                self.pending.push(Source::Address(n));
            }
        }
        self.link(sheet, area, owner);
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
        for (anchor, member) in std::mem::take(&mut self.participants) {
            self.links.push((anchor, member));
            let Some(offsets) = templates.get(&anchor) else {
                continue;
            };
            let Source::Cell(sheet, row, col) = member else {
                continue;
            };
            for &([a, b, x, y], positional) in offsets {
                if let (Ok((r, c)), Ok((s, d))) = (
                    resolve_shared_reference(a, x, Some((row, col))),
                    resolve_shared_reference(b, y, Some((row, col))),
                ) {
                    let area = Area::new(r, c & 255, s, d & 255);
                    if positional && band.touches(area) {
                        self.pending.push(member);
                    } else {
                        self.link(sheet, area, member);
                    }
                }
            }
        }
    }

    pub(super) fn affected(mut self, band: Band) -> Vec<usize> {
        self.follow_groups(band);
        if self.pending.is_empty() {
            return Vec::new();
        }
        let mut readers: HashMap<Source, Vec<Source>> = HashMap::new();
        for (input, reader) in self.links {
            readers.entry(input).or_default().push(reader);
        }
        let mut pending = self.pending;
        let mut affected = HashSet::new();
        let mut ranges = Ranges::default();
        for (sheet, area, reader) in self.ranges {
            ranges.insert(sheet, area, reader);
        }
        // Follow chains in either storage order and stop at cycles.
        while let Some(key) = pending.pop() {
            if !affected.insert(key) {
                continue;
            }
            if let Some(next) = readers.remove(&key) {
                pending.extend(next);
            }
            if let Source::Cell(sheet, row, col) = key {
                ranges.visit(sheet, row, col, &mut pending);
            }
        }
        self.cells
            .into_iter()
            .filter_map(|(i, cell)| affected.contains(&cell).then_some(i))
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
            let p = &mut workbook[rec.start + 4..rec.end];
            p[6..14].copy_from_slice(&empty());
            p[14] |= 1;
            if string_records(records, i).is_some() {
                strings.push(rec.start);
            }
        }
        strings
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
    blocks: HashMap<(usize, u32, u32), Vec<(Area, Source)>>,
}

impl Ranges {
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
                    .entry((sheet, (2 * r + 1) * h, (2 * c + 1) * w))
                    .or_default()
                    .push((area, reader));
            }
        }
    }
    fn visit(&mut self, sheet: usize, row: u16, col: u16, pending: &mut Vec<Source>) {
        let key = |v: u16, n: u32| (2 * (u32::from(v) / n) + 1) * n;
        for &(h, w) in &self.sizes {
            if let Some(entries) = self.blocks.get_mut(&(sheet, key(row, h), key(col, w))) {
                entries.retain(|&(a, reader)| {
                    let hit = a.overlaps(Area::cell(row, col));
                    if hit {
                        pending.push(reader);
                    }
                    !hit
                });
            }
        }
    }
}
