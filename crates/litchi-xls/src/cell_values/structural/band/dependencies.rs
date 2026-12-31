//! Follow BIFF reference tokens without rendering or recompiling a formula.
use super::*;
use crate::formula::FormulaReferenceSpan as Span;

fn fields(span: Span) -> [usize; 4] {
    match span {
        Span::Cell { row, column } => [row, row, column, column],
        Span::Area {
            first_row,
            last_row,
            first_column,
            last_column,
        } => [first_row, last_row, first_column, last_column],
    }
}

// The formula scanner has validated the complete span in this token slice.
pub(super) fn values(bytes: &[u8], span: Span) -> [u16; 4] {
    fields(span).map(|at| u16::from_le_bytes([bytes[at], bytes[at + 1]]))
}

pub(super) fn ordered(to: Area, reverse_rows: bool, reverse_cols: bool) -> [u16; 4] {
    let mut rows = [to.first_row, to.last_row];
    let mut cols = [to.first_column, to.last_column];
    if reverse_rows {
        rows.reverse();
    }
    if reverse_cols {
        cols.reverse();
    }
    [rows[0], rows[1], cols[0], cols[1]]
}

pub(super) fn write_reference(
    bytes: &mut [u8],
    span: Span,
    external: bool,
    values: Option<[u16; 4]>,
) -> Result<()> {
    let [r, s, c, d] = fields(span);
    let Some([a, b, x, y]) = values else {
        // The error token keeps the original class, width and XTI.
        let at = r - if external { 3 } else { 1 };
        bytes[at] = (bytes[at] & 0x60)
            | match (external, r == s) {
                (true, true) => 0x1c,
                (true, false) => 0x1d,
                (false, true) => 0xa,
                (false, false) => 0xb,
            };
        bytes[r..d + 2].fill(0);
        return Ok(());
    };
    for (pos, n) in [
        (r, a),
        (s, b),
        (c, binary::read_u16_le_at(bytes, c)? & 0xff00 | x),
        (d, binary::read_u16_le_at(bytes, d)? & 0xff00 | y),
    ] {
        write_formula_u16(bytes, pos, n)?;
    }
    Ok(())
}

impl Band {
    fn reference(self, bytes: &mut [u8], span: Span, external: bool, relative: bool) -> Result<()> {
        let [a, b, x, y] = values(bytes, span);
        if relative && (x | y) & 0xc000 != 0 {
            return Err(refused(
                "shift cannot preserve this relative name or shared formula reference",
            ));
        }
        let dest = self.moved(Area::new(a, x & 255, b, y & 255))?;
        write_reference(
            bytes,
            span,
            external,
            dest.map(|to| ordered(to, a > b, x & 255 > y & 255)),
        )
    }

    fn tokens(
        self,
        tokens: &mut [u8],
        xti: &ExternSheets,
        tab: usize,
        local: bool,
        kind: u16,
        group: Option<Area>,
        results: &mut results::Results,
    ) -> Result<()> {
        if tokens.is_empty() {
            return Ok(());
        }
        let formula = results
            .scan(tokens, xti, self)
            .ok_or_else(|| refused("shift cannot read the references of this XLS formula"))?;
        if !formula.same.is_empty() && matches!(kind, LBL | BRAI) {
            return Err(refused(
                "shift cannot resolve an unqualified name or chart series",
            ));
        }
        let relative = matches!(kind, LBL | SHARED_FORMULA);
        for span in formula.same {
            if local {
                self.reference(tokens, span, false, relative)?;
            }
        }
        for span in formula.offsets {
            if local {
                if let Some(owner) = group {
                    self.shared(tokens, span, owner)?;
                } else {
                    self.reference(tokens, span, false, true)?;
                }
            }
        }
        for reference in formula.three {
            if let Some(span) = reference.reference
                && matches!(
                    target_3d(xti, reference.extern_sheet, tab)?,
                    Target3d::Shifted
                )
            {
                self.reference(tokens, span, true, relative)?;
            }
        }
        Ok(())
    }

    fn shared(self, tokens: &mut [u8], span: Span, owner: Area) -> Result<()> {
        self.relative_reference(tokens, span, &[owner], rule::Origin::Shared)
            .map_err(|_| refused("shift cannot preserve a relative shared formula"))
    }

    pub(super) fn whole(self, area: Area) -> bool {
        let [start, end, x, y] = self.axes(self.area);
        let [first, _, low, high] = self.axes(area);
        first >= start && (self.insert || first > end) && low >= x && high <= y
    }

    fn group(self, bytes: &mut [u8], kind: u16) -> Result<Area> {
        let p = bytes
            .get_mut(..6)
            .ok_or_else(|| refused("truncated XLS formula group"))?;
        let a = Area::new(
            binary::read_u16_le_at(p, 0)?,
            p[4].into(),
            binary::read_u16_le_at(p, 2)?,
            p[5].into(),
        );
        if self.touches(a) && !self.deletes(a) {
            if !self.whole(a) {
                return Err(rules::split_group(
                    if kind == ARRAY {
                        "an array formula"
                    } else {
                        "a shared formula"
                    },
                    a,
                ));
            }
            let to = self
                .moved(a)?
                .ok_or_else(|| refused("shift erases a formula group"))?;
            write_formula_u16(p, 0, to.first_row)?;
            write_formula_u16(p, 2, to.last_row)?;
            p[4] = to.first_column as u8;
            p[5] = to.last_column as u8;
        }
        Ok(a)
    }

    pub(super) fn dependencies(
        self,
        workbook: &mut [u8],
        records: &[RawRecord],
        tab: usize,
        target: std::ops::Range<usize>,
        limits: &SourceLimits,
        splits: &mut shared::Splits,
    ) -> Result<(bool, results::Results)> {
        let xti = extern_sheets(workbook, records)?;
        let bounds = bound_sheets_in(workbook, records)?;
        let name = decode_bound_name(record_payload(workbook, &bounds[tab].record, "BoundSheet")?)?;
        let mut changed = false;
        let mut depth = 0usize;
        let mut results = results::Results::new(&bounds, tab);
        results.track_text = !xti.observers.is_empty();
        let mut ruleset = rule::Rules::default();
        for (i, rec) in records.iter().enumerate() {
            match rec.kind {
                0x0809 => {
                    depth += 1;
                    if depth == 1 {
                        ruleset = rule::Rules::default();
                    }
                },
                0x000a => depth = depth.saturating_sub(1),
                _ => {},
            }
            let local = depth == 1 && target.contains(&rec.start);
            let k = rec.kind;
            let expanded_owner = local
                && k == SHARED_FORMULA
                && splits
                    .cells
                    .last()
                    .is_some_and(|(range, _)| range.end == rec.end - target.start);
            let expanded = if local && k == FORMULA {
                splits.member(
                    self,
                    rec.start - target.start,
                    &workbook[rec.start..],
                    limits,
                )?
            } else {
                None
            };
            let p = &mut workbook[rec.start + 4..rec.end];
            if depth == 1 {
                results.begin(i, rec, p, self)?;
            }
            if local && is_cell_record(k) {
                let row = binary::read_u16_le_at(p, 0)?;
                let col = binary::read_u16_le_at(p, 2)?;
                let last = if matches!(k, MUL_RK | MUL_BLANK) {
                    binary::read_u16_le_at(p, p.len() - 2)?
                } else {
                    col
                };
                results.cells_moved |= self.touches(Area::new(row, col, row, last));
                changed |= results.cells_moved;
            }
            match k {
                CONDFMT | rules::CONDFMT12 | rules::CFEX => ruleset.header(k, p)?,
                SX_VIEW if local => {
                    return Err(refused(
                        "shift cannot preserve a pivot table on this worksheet",
                    ));
                },
                crate::consolidation::DCON_NAME_RECORD_TYPE
                | crate::consolidation::DCON_BIN_RECORD_TYPE => {
                    return Err(refused("shift cannot preserve a named pivot table source"));
                },
                DCON_REF => {
                    use crate::consolidation::{ConsolidationSource, parse_source};
                    if let ConsolidationSource::CellRange { file, range } = parse_source(k, p)?
                        && file
                            .encoded_path()
                            .strip_prefix('\u{2}')
                            .is_some_and(|s| crate::sheet_name::equivalent(s, &name))
                        && self.touches(Area::new(
                            range.first_row(),
                            range.first_column().into(),
                            range.last_row(),
                            range.last_column().into(),
                        ))
                    {
                        return Err(refused("shift cannot preserve a pivot table data source"));
                    }
                },
                pivots::TABLE_11 | pivots::TABLE_12 => {
                    if local {
                        changed |= self.move_list(p, &records[i..], &name, None)?;
                    }
                    for range in crate::list_object::total_tokens(p, k) {
                        let tokens = &mut p[range];
                        let old = (!changed).then(|| tokens.to_vec());
                        self.tokens(tokens, &xti, tab, local, k, None, &mut results)?;
                        changed |= old.is_some_and(|before| before != tokens);
                    }
                },
                TABLE if local => changed |= self.shift_table(p)?,
                0x009e | 0x009d if local => {
                    return Err(refused("shift cannot preserve an AutoFilter"));
                },
                ROW if local && self.line.is_some() && self.vertical => {
                    changed |= binary::read_u16_le_at(p, 0)? >= self.area.first_row;
                },
                HLINK => check_hyperlink(p, limits)?,
                OBJ => {
                    for range in objects::links(p)? {
                        let tokens = &mut p[range];
                        let old = (!changed).then(|| tokens.to_vec());
                        self.tokens(tokens, &xti, tab, local, k, None, &mut results)?;
                        changed |= old.is_some_and(|before| before != tokens);
                    }
                },
                FORMULA | LBL | BRAI | DV | CF | rules::CF12 | ARRAY | SHARED_FORMULA => {
                    if records.get(i + 1).is_some_and(|r| r.kind == CONTINUE) {
                        return Err(refused("shift cannot preserve a continued XLS formula"));
                    }
                    if expanded_owner {
                        continue;
                    }
                    let old = (!changed).then(|| p.to_vec());
                    let group = if local && matches!(k, ARRAY | SHARED_FORMULA) {
                        Some(self.group(p, k)?)
                    } else {
                        None
                    };
                    // The row rebuild drops the complete group. Its inputs
                    // no longer need translating, even for relative offsets.
                    if group.is_some_and(|area| self.deletes(area)) {
                        continue;
                    }
                    let mut patch = |tokens: &mut [u8]| {
                        self.tokens(tokens, &xti, tab, local, k, group, &mut results)
                    };
                    if let Some(tokens) = expanded {
                        patch(tokens)?;
                    } else if k == FORMULA {
                        let len = formula_tokens(p)?.len();
                        let tokens = &mut p[22..22 + len];
                        if let Some((row, col)) = formula_anchor(tokens) {
                            results.anchor(row, col);
                            if local && let Some(to) = self.moved(Area::cell(row, col))? {
                                write_formula_u16(tokens, 1, to.first_row)?;
                                write_formula_u16(tokens, 3, to.first_column)?;
                            }
                        } else {
                            patch(tokens)?;
                        }
                    } else if matches!(k, CF | DV | rules::CF12) {
                        ruleset.patch(self, k, p, local, &xti, tab)?;
                    } else {
                        let (at, len) = match k {
                            LBL => {
                                let len = usize::from(binary::read_u16_le_at(p, 4)?);
                                if len == 0 {
                                    continue;
                                }
                                let wide =
                                    p.get(14).ok_or_else(|| refused("truncated XLS name"))? & 1;
                                (15 + usize::from(p[3]) * usize::from(1 + wide), len)
                            },
                            BRAI => (8, usize::from(binary::read_u16_le_at(p, 6)?)),
                            ARRAY => (14, rules::array_tokens(p)?.len()),
                            _ => (10, usize::from(binary::read_u16_le_at(p, 8)?)),
                        };
                        patch(
                            p.get_mut(at..at + len)
                                .ok_or_else(|| refused("truncated XLS formula"))?,
                        )?;
                    }
                    changed |= old.is_some_and(|old| old != p);
                },
                _ => {},
            }
        }
        Ok((changed, results))
    }
}
