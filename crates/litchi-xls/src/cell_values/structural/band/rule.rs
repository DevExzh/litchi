//! Excel shifts a rule as a formula evaluated at each surviving cell. The
//! first cell supplies its displayed formula: move the cells it names, then
//! encode the offsets from its new position. For example, inserting B3:B4
//! down changes B3>1 on A20:A24 to B5>1. If only some cells need a different
//! offset, Excel splits the rule. A single BIFF operand cannot express that.

use super::*;
use crate::formula::{
    FormulaReferenceSpan as Span, resolve_shared_reference, shared_formula_reference_spans,
};
use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Rules {
    // A CF12 can follow a CFEx referring back to a classic header by id.
    headers: HashMap<u16, Vec<Area>>,
    current: u16,
}

fn areas(p: &[u8]) -> Result<Vec<Area>> {
    let n = usize::from(binary::read_u16_le_at(p, 0)?);
    if n == 0 || p.len() != 2 + 8 * n {
        return Err(refused("invalid XLS rule range list"));
    }
    p[2..].chunks_exact(8).map(features::read).collect()
}

pub(super) enum Origin {
    Local,
    Shared,
    External { local: bool, input: bool },
}

impl Rules {
    pub(super) fn header(&mut self, kind: u16, p: &[u8]) -> Result<()> {
        if kind == rules::CFEX {
            self.current = binary::read_u16_le_at(p, 16)?;
        } else {
            let at = if kind == CONDFMT { 0 } else { 12 };
            self.current = binary::read_u16_le_at(p, at + 2)? >> 1;
            self.headers.insert(
                self.current,
                areas(
                    p.get(at + 12..)
                        .ok_or_else(|| refused("invalid conditional format"))?,
                )?,
            );
        }
        Ok(())
    }

    pub(super) fn patch(
        &self,
        band: Band,
        kind: u16,
        p: &mut [u8],
        local: bool,
        xti: &ExternSheets,
        tab: usize,
    ) -> Result<()> {
        let validation;
        let targets = if kind == DV {
            validation = areas(&p[crate::data_validation::operand_layout(p)?.1..])?;
            &validation
        } else {
            self.headers
                .get(&self.current)
                .ok_or_else(|| refused("conditional format has no range"))?
        };
        let split = || {
            refused(if kind == DV {
                "shift would split a data validation"
            } else {
                "shift would split a conditional format"
            })
        };
        for range in rules::rule_formula_ranges(kind, p)? {
            let tokens = &mut p[range];
            if tokens.is_empty() {
                continue;
            }
            let (ordinary, offsets, three) =
                shared_formula_reference_spans(tokens).ok_or_else(|| {
                    refused(if kind == DV {
                        "unreadable data validation formula"
                    } else {
                        "unreadable conditional format formula"
                    })
                })?;
            if local {
                for span in ordinary.into_iter().chain(offsets) {
                    band.relative_reference(tokens, span, targets, Origin::Local)
                        .map_err(|_| split())?;
                }
            }
            for reference in three {
                let input = matches!(
                    target_3d(xti, reference.extern_sheet, tab)?,
                    Target3d::Shifted
                );
                if (input || local)
                    && let Some(span) = reference.reference
                {
                    band.relative_reference(
                        tokens,
                        span,
                        targets,
                        Origin::External { local, input },
                    )
                    .map_err(|_| split())?;
                }
            }
        }
        Ok(())
    }
}

impl Band {
    pub(super) fn relative_reference(
        self,
        tokens: &mut [u8],
        span: Span,
        targets: &[Area],
        origin: Origin,
    ) -> Result<()> {
        let (local, input, external) = match origin {
            Origin::External { local, input } => (local, input, true),
            Origin::Local | Origin::Shared => (true, true, false),
        };
        let [a, b, x, y] = dependencies::values(tokens, span);
        let mut encoded = None;
        let invalid = || refused("inconsistent rule offsets");
        let mut rows = Vec::new();
        let mut cols = Vec::new();
        for &area in targets {
            // Offsets are affine between the shift boundaries. Test both
            // ends of each interval, including wrapping and pinned edges,
            // instead of walking every cell in a whole column.
            let origins = if targets.len() == 1 && matches!(origin, Origin::Local) {
                self.rule_origins(area, a, x, matches!(span, Span::Cell { .. }))?
            } else {
                area
            };
            self.samples(&mut rows, origins, true, [a, b], x, y);
            self.samples(&mut cols, origins, false, [x & 255, y & 255], x, y);
            for &row in &rows {
                for &col in &cols {
                    let point = Area::cell(row, col);
                    let Some(to) = (if local {
                        self.moved(point)?
                    } else {
                        Some(point)
                    }) else {
                        continue;
                    };
                    let resolve = |r, c| {
                        resolve_shared_reference(r, c, Some((row, col))).map_err(|_| invalid())
                    };
                    let (first, left) = resolve(a, x)?;
                    let (last, right) = resolve(b, y)?;
                    let source = Area::new(first, left & 255, last, right & 255);
                    // A shared template can only follow intact inputs.
                    // Disjoint references, including areas, need no move.
                    if matches!(origin, Origin::Shared)
                        && self.touches(source)
                        && !self.whole(source)
                    {
                        return Err(invalid());
                    }
                    let target = if input {
                        self.moved(source)?
                    } else {
                        Some(source)
                    };
                    let next = target.map(|dest| {
                        let [u, v, w, z] =
                            dependencies::ordered(dest, first > last, left & 255 > right & 255);
                        let rebase =
                            |n: u16, base, mask| if mask { n.wrapping_sub(base) } else { n };
                        [
                            rebase(u, to.first_row, x & 0x8000 != 0),
                            rebase(v, to.first_row, y & 0x8000 != 0),
                            rebase(w, to.first_column, x & 0x4000 != 0) & 255,
                            rebase(z, to.first_column, y & 0x4000 != 0) & 255,
                        ]
                    });
                    if encoded.replace(next).is_some_and(|old| old != next) {
                        return Err(invalid());
                    }
                }
            }
        }
        if let Some(next) = encoded {
            dependencies::write_reference(tokens, span, external, next)?;
        }
        Ok(())
    }

    // Excel 2024 keeps the first formula in a two-cell line beyond the
    // edit when a backward reference reaches the cut only at the last
    // cell. A vertical line that itself moves is split there instead.
    // On a left shift, a deleted first input gives the entire trailing
    // horizontal rule #REF!, even when later inputs survive.
    fn rule_origins(self, area: Area, row: u16, col: u16, point: bool) -> Result<Area> {
        let [start, end, _, _] = self.axes(self.area);
        let [first, last, lo, hi] = self.axes(area);
        if first <= end || first == last || lo != hi || (self.vertical && self.touches(area)) {
            return Ok(area);
        }
        let (r, c) = resolve_shared_reference(row, col, Some((area.first_row, area.first_column)))
            .map_err(|_| refused("invalid relative rule reference"))?;
        let input = Area::cell(r, c & 255);
        if !self.vertical && !self.insert && point && self.area.overlaps(input) {
            return Ok(self.rect(first, first, lo, hi));
        }
        let relative = if self.vertical { 0x8000 } else { 0x4000 };
        if last - first == 1
            && col & relative != 0
            && self.axes(input)[0].checked_add(1) == Some(start)
        {
            return Ok(self.rect(first, first, lo, hi));
        }
        Ok(area)
    }

    fn samples(self, out: &mut Vec<u16>, a: Area, row: bool, values: [u16; 2], x: u16, y: u16) {
        let (first, last, lo, hi, flag, max) = if row {
            (
                a.first_row,
                a.last_row,
                self.area.first_row,
                self.area.last_row,
                0x8000,
                u16::MAX,
            )
        } else {
            (
                a.first_column,
                a.last_column,
                self.area.first_column,
                self.area.last_column,
                0x4000,
                255,
            )
        };
        out.clear();
        out.push(first);
        if first == last {
            return;
        }
        out.push(last);
        let mut boundary = |n: u16| {
            for v in [n.saturating_sub(1), n, n.saturating_add(1)] {
                if v > first && v < last {
                    out.push(v);
                }
            }
        };
        boundary(lo);
        boundary(hi);
        for (i, flags) in [x, y].into_iter().enumerate() {
            if flags & flag == 0 {
                continue;
            }
            for edge in [0, max, lo, hi, values[1 - i]] {
                boundary(edge.wrapping_sub(values[i]) & max);
            }
        }
        out.sort_unstable();
        out.dedup();
    }
}
