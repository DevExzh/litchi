//! Rebuild the worksheet's changed range lists together. References in
//! rule expressions have already been visited by the workbook pass.
use super::*;
use crate::sheet_features::{cond_fmt_header, record, ref8};

const DVAL: u16 = 0x01b2;

pub(super) fn read(p: &[u8]) -> Result<Area> {
    Ok(Area::new(
        binary::read_u16_le_at(p, 0)?,
        binary::read_u16_le_at(p, 4)?,
        binary::read_u16_le_at(p, 2)?,
        binary::read_u16_le_at(p, 6)?,
    ))
}

impl Band {
    fn ranges(self, p: &[u8], kind: u16) -> Result<Vec<Area>> {
        let count = usize::from(binary::read_u16_le_at(p, 0)?);
        if count == 0 || p.len() != 2 + count * 8 {
            return Err(refused("invalid XLS range list"));
        }
        let mut out = Vec::with_capacity(count);
        for bytes in p[2..].chunks_exact(8) {
            let a = read(bytes)?;
            if kind == MERGED_CELLS {
                let [start, end, lo, hi] = self.axes(self.area);
                let [first, last, x, y] = self.axes(a);
                if self.touches(a) && (x < lo || y > hi) {
                    return Err(refused("shift would split a merged range"));
                }
                if self.touches(a) && self.insert && start <= first {
                    self.moved(self.rect(last, last, y, y))?;
                }
                let to = if self.touches(a) && !self.insert && first > end {
                    let n = end - start + 1;
                    Some(self.rect(first - n, last - n, x, y))
                } else {
                    self.moved(a)?
                };
                if let Some(to) = to
                    && to != Area::cell(to.first_row, to.first_column)
                {
                    out.push(to);
                }
            } else {
                let start = out.len();
                self.pieces(a, &mut out)?;
                if out.len() > start + 1 {
                    return Err(refused(if kind == DV {
                        "shift would split a data validation"
                    } else {
                        "shift would split a conditional format"
                    }));
                }
            }
        }
        Ok(out)
    }

    pub(super) fn features(self, sheet: &[u8], splits: &shared::Splits) -> Result<Vec<u8>> {
        let mut members = splits.cells.as_slice();
        let mut output = Vec::new();
        let mut start = 0;
        let mut dval = None;
        let mut validations = 0u32;
        let mut skip = 0;
        // Index the bounds already emitted in CondFmt. Offset zero
        // marks a deleted format whose extension must also disappear.
        let mut extensions = std::collections::HashMap::new();
        let records = raw_records(sheet)?;
        for (index, r) in top_level(&records) {
            let p = &sheet[r.start + 4..r.end];
            let k = r.kind;
            // Use the Formula header after invalidation. Its optional
            // String still follows the replaced Formula/ShrFmla pair.
            if let [(range, body), rest @ ..] = members
                && range.start == r.start
            {
                output.extend_from_slice(&sheet[start..r.start]);
                let mut bytes = p[..20].to_vec();
                bytes[14] &= !8;
                bytes.extend_from_slice(body);
                output.extend(record(FORMULA, &bytes)?);
                start = range.end;
                members = rest;
                continue;
            }
            if let Some(shift) = self.line
                && k == crate::view::WINDOW2_RECORD_TYPE
            {
                panes::patch(shift, sheet, &records[index..], &mut output, &mut start)?;
                continue;
            }
            if let Some(shift) = self.line
                && let Some(replacement) = lines::layout(k, p, shift)?
            {
                output.extend_from_slice(&sheet[start..r.start]);
                output.extend(replacement);
                start = r.end;
                continue;
            }
            if k == DVAL {
                if p.len() < 18 {
                    return Err(refused("invalid XLS validation header"));
                }
                dval = Some((output.len() + r.start - start, r.end - r.start));
            }
            if !matches!(
                k,
                MERGED_CELLS
                    | HLINK
                    | HLINK_TOOLTIP
                    | DV
                    | CONDFMT
                    | rules::CONDFMT12
                    | rules::CFEX
            ) && skip == 0
            {
                continue;
            }
            output.extend_from_slice(&sheet[start..r.start]);
            start = r.end;
            let mut bytes = Vec::new();
            match k {
                CF | rules::CF12 if skip > 0 => {
                    skip -= 1;
                    continue;
                },
                HLINK | HLINK_TOOLTIP => {
                    let at = if k == HLINK { 0 } else { 2 };
                    let a = read(
                        p.get(at..)
                            .ok_or_else(|| refused("invalid hyperlink range"))?,
                    )?;
                    let mut parts = Vec::new();
                    self.pieces(a, &mut parts)?;
                    if parts.len() > 1 {
                        return Err(refused("shift would split a hyperlink"));
                    }
                    for part in parts {
                        bytes.clear();
                        bytes.extend_from_slice(&p[..at]);
                        ref8(&mut bytes, part);
                        bytes.extend_from_slice(&p[at + 8..]);
                        output.extend(record(k, &bytes)?);
                    }
                    continue;
                },
                DV | MERGED_CELLS => {
                    let at = if k == DV {
                        crate::data_validation::operand_layout(p)?.1
                    } else {
                        0
                    };
                    let areas = self.ranges(&p[at..], k)?;
                    if areas.is_empty() {
                        continue;
                    }
                    if k == DV {
                        validations += 1;
                    }
                    bytes.extend_from_slice(&p[..at]);
                    bytes.extend_from_slice(&(areas.len() as u16).to_le_bytes());
                    for a in areas {
                        ref8(&mut bytes, a);
                    }
                },
                CONDFMT | rules::CONDFMT12 => {
                    let at = if k == CONDFMT { 0 } else { 12 };
                    let areas = self.ranges(
                        p.get(at + 12..)
                            .ok_or_else(|| refused("invalid conditional format"))?,
                        k,
                    )?;
                    let count = binary::read_u16_le_at(p, at)?;
                    let flags = binary::read_u16_le_at(p, at + 2)?;
                    if areas.is_empty() {
                        skip = count;
                        extensions.insert(flags >> 1, 0);
                        continue;
                    }
                    let body = cond_fmt_header(&areas, count, flags >> 1, flags & 1 != 0)?;
                    extensions.insert(flags >> 1, output.len() + 4 + at + 4);
                    if at != 0 {
                        bytes.extend_from_slice(&p[..4]);
                        bytes.extend_from_slice(&body[4..12]);
                    }
                    bytes.extend(body);
                },
                rules::CFEX => {
                    let id = binary::read_u16_le_at(p, 16)?;
                    let &offset = extensions
                        .get(&id)
                        .ok_or_else(|| refused("unmatched conditional format extension"))?;
                    if offset == 0 {
                        skip = u16::from(binary::read_u32_le_at(p, 12)? != 0);
                        continue;
                    }
                    bytes.extend_from_slice(p);
                    bytes[4..12].copy_from_slice(&output[offset..offset + 8]);
                },
                _ => return Err(refused("incomplete conditional format")),
            }
            output.extend(record(k, &bytes)?);
        }
        output.extend_from_slice(&sheet[start..]);
        if let Some((at, len)) = dval {
            if validations == 0 {
                output.drain(at..at + len);
            } else {
                output[at + 18..at + 22].copy_from_slice(&validations.to_le_bytes());
            }
        }
        Ok(output)
    }
}
