//! Reindex a DOC row's grid, descriptors, prefix arrays and cell ranges.
//! Insertion inherits the following cell, or the last cell when appending.

use super::{COMPLEX, Error, INVALID, Refusal, Result, TapParser, external, op, records_of};

// Word splits each kind of full-color shading into 22, 22 and 19 cells.
// The records need not be adjacent or in cell order.
static SHADING: [[u16; 3]; 2] = [
    [
        op::SPRM_T_DEF_TABLE_SHD,
        op::SPRM_T_DEF_TABLE_SHD2ND,
        op::SPRM_T_DEF_TABLE_SHD3RD,
    ],
    [
        op::SPRM_T_DEF_TABLE_SHD_RAW,
        op::SPRM_T_DEF_TABLE_SHD2ND_RAW,
        op::SPRM_T_DEF_TABLE_SHD3RD_RAW,
    ],
];

pub(super) struct Resize {
    pub at: u8,
    pub count: u8,
    pub width: Option<i16>,
}

impl Resize {
    // Which old cell supplies the layout of the new cell.
    fn template(&self) -> u8 {
        self.at.min(self.count - 1)
    }

    fn boundary(&self, index: u8) -> u8 {
        match self.width {
            Some(_) => index + u8::from(index > self.template()),
            None => index - u8::from(index > self.at),
        }
    }

    // Arrays can end before the edited cell. Preserve the suffix of an
    // earlier, longer array when a later record overrides only its prefix.
    fn array(&self, bytes: &[u8], stride: usize, out: &mut Vec<u8>) -> Result<()> {
        if !bytes.len().is_multiple_of(stride) || bytes.len() / stride > usize::from(self.count) {
            return Err(COMPLEX);
        }
        let start = usize::from(self.template()) * stride;
        if let Some(entry) = bytes.get(start..start + stride) {
            out.extend_from_slice(&bytes[..start]);
            if self.width.is_some() {
                out.extend_from_slice(entry);
                out.extend_from_slice(entry);
            }
            out.extend_from_slice(&bytes[start + stride..]);
        } else {
            out.extend_from_slice(bytes);
        }
        Ok(())
    }

    fn shading(
        &self,
        records: super::Grpprl<'_>,
        codes: &[u16; 3],
    ) -> Result<Option<[Vec<u8>; 3]>> {
        if self.count < 22 {
            return Ok(None);
        }
        let mut parts = [None; 3];
        let mut duplicate = false;
        for r in records.iter() {
            if let Some(i) = codes.iter().position(|&code| code == r.opcode) {
                duplicate |= parts[i].replace(r.operand_bytes()).is_some();
            }
        }
        // A single short prefix, possibly repeated, uses the ordinary
        // array path. A split array requires unambiguous boundaries.
        if parts[1..] == [None, None] && (duplicate || parts[0].is_none_or(|p| p.len() < 220)) {
            return Ok(None);
        }
        let mut joined = Vec::new();
        for (i, part) in parts.iter().enumerate() {
            if let Some(bytes) = part {
                if duplicate || joined.len() != i * 220 || bytes.len() > 220 {
                    return Err(Error::Refused(Refusal::TransferDependency {
                        dependency: "split shading array with missing or repeated entries",
                    }));
                }
                joined.extend_from_slice(bytes);
            }
        }
        let mut resized = Vec::new();
        self.array(&joined, 10, &mut resized)?;
        let mut output = [Vec::new(), Vec::new(), Vec::new()];
        for (i, bytes) in resized.chunks(220).enumerate() {
            // A newly required chunk follows the previous one. Leave
            // every existing chunk in its original place among other SPRMs.
            let record = &mut output[if parts[i].is_some() { i } else { i - 1 }];
            record.extend(codes[i].to_le_bytes());
            record.push(u8::try_from(bytes.len()).map_err(|_error| COMPLEX)?);
            record.extend_from_slice(bytes);
        }
        Ok(Some(output))
    }

    fn definition(&self, bytes: &[u8], out: &mut Vec<u8>) -> Result<()> {
        let count = usize::from(self.count);
        let at = usize::from(self.at);
        let (grid, cells) = bytes.split_at_checked(3 + 2 * count).ok_or(COMPLEX)?;
        if grid[0] != self.count {
            return Err(COMPLEX);
        }
        out.push(self.boundary(self.count));
        let edge = |i: usize| i16::from_le_bytes([grid[1 + 2 * i], grid[2 + 2 * i]]);
        let delta = match self.width {
            Some(w) => w,
            None => edge(at).checked_sub(edge(at + 1)).ok_or(COMPLEX)?,
        };
        for i in 0..=count {
            if i == at + 1 && self.width.is_none() {
                continue;
            }
            if i <= at {
                out.extend(edge(i).to_le_bytes());
            }
            if i > at || (i == at && self.width.is_some()) {
                out.extend(edge(i).checked_add(delta).ok_or(INVALID)?.to_le_bytes());
            }
        }
        let offset = out.len() + 20 * at;
        self.array(cells, 20, out)?;
        if let Some(w) = self.width
            && let Some(tc) = out.get_mut(offset..offset + 4)
        {
            tc[1] = (tc[1] & !0x0e) | 6;
            tc[2..].copy_from_slice(&w.to_le_bytes());
        }
        Ok(())
    }

    pub(super) fn apply(&self, body: &[u8]) -> Result<Vec<u8>> {
        use op::*;
        let mut out = Vec::with_capacity(body.len() + 64);
        let mut insert = None;
        let mut range_width = false;
        let records = records_of(body)?;
        let shading = [
            self.shading(records, &SHADING[0])?,
            self.shading(records, &SHADING[1])?,
        ];
        'record: for record in records.iter() {
            let code = record.opcode;
            for (codes, output) in SHADING.iter().zip(&shading) {
                if let Some(output) = output
                    && let Some(i) = codes.iter().position(|&v| code == v)
                {
                    out.extend_from_slice(&output[i]);
                    continue 'record;
                }
            }
            let bytes = record.operand_bytes();
            let start = out.len();
            out.extend_from_slice(&body[record.offset..record.offset + record.size]);
            match code {
                SPRM_T_DEF_TABLE | SPRM_T_INSERT => {
                    if insert.replace(code == SPRM_T_INSERT).is_some() {
                        return Err(COMPLEX);
                    }
                    if code == SPRM_T_INSERT {
                        if bytes[..2] != [0, self.count] {
                            return Err(COMPLEX);
                        }
                        out[start + 3] = self.boundary(self.count);
                    } else {
                        out.truncate(start + 4);
                        self.definition(bytes, &mut out)?;
                        let len = u16::try_from(out.len() - start - 3).map_err(|_error| COMPLEX)?;
                        out[start + 2..start + 4].copy_from_slice(&len.to_le_bytes());
                    }
                },
                SPRM_T_DEF_TABLE_SHD80
                | SPRM_T_DEF_TABLE_SHD
                | SPRM_T_DEF_TABLE_SHD_RAW
                | SPRM_T_CELL_BRC_TYPE
                | 0xd61a..=0xd61d => {
                    let stride = match code {
                        SPRM_T_DEF_TABLE_SHD80 => 2,
                        SPRM_T_CELL_BRC_TYPE | 0xd61a..=0xd61d => 4,
                        _ => 10,
                    };
                    out.truncate(start + 3);
                    self.array(bytes, stride, &mut out)?;
                    let len = out.len() - start - 3;
                    if len == 0 {
                        out.truncate(start);
                    } else {
                        out[start + 2] = u8::try_from(len).map_err(|_error| COMPLEX)?;
                    }
                },
                // The old sprmTSetBrc80 (0xd620) uses the same cell range.
                SPRM_T_DXA_COL
                | SPRM_T_CELL_WIDTH
                | SPRM_T_CELL_PADDING
                | SPRM_T_SET_BRC
                | 0xd620
                | SPRM_T_SET_SHD
                | SPRM_T_TEXT_FLOW
                | SPRM_T_VERT_ALIGN
                | SPRM_T_FIT_TEXT
                | SPRM_T_F_CELL_NO_WRAP
                | SPRM_T_CELL_F_HIDE_MARK => {
                    let &[a, b, ..] = bytes else {
                        return Err(COMPLEX);
                    };
                    if a > b || b > self.count {
                        return Err(COMPLEX);
                    }
                    range_width |= matches!(code, SPRM_T_CELL_WIDTH | SPRM_T_DXA_COL);
                    let pos = out.len() - bytes.len();
                    let range = [self.boundary(a), self.boundary(b)];
                    if range[0] == range[1] {
                        out.truncate(start);
                    } else {
                        out[pos..pos + 2].copy_from_slice(&range);
                    }
                },
                SPRM_T_DEF_TABLE10 => {
                    return Err(Error::Refused(Refusal::TransferDependency {
                        dependency: "legacy Word 6 table definition",
                    }));
                },
                SPRM_T_PROP_RMARK | SPRM_T_WALL | SPRM_P_WALL => {
                    return Err(Error::Refused(Refusal::TrackedText));
                },
                // Defaults and style padding always use the fixed 0..1
                // operand, even on rows with many cells. They and the other
                // row-wide properties do not follow cell indices.
                _ if (code >> 10) & 7 != 5 => {},
                SPRM_T_JC
                | SPRM_T_JC90
                | SPRM_T_ISTD
                | SPRM_T_DXA_LEFT
                | SPRM_T_DXA_GAP_HALF
                | SPRM_T_F_CANT_SPLIT90
                | SPRM_T_F_CANT_SPLIT
                | SPRM_T_TABLE_HEADER
                | SPRM_T_DYA_ROW_HEIGHT
                | SPRM_T_TLP
                | SPRM_T_F_BI_DI
                | SPRM_T_F_BI_DI90
                | SPRM_T_PC
                | SPRM_T_DXA_ABS
                | SPRM_T_DYA_ABS
                | SPRM_T_DXA_FROM_TEXT
                | SPRM_T_DYA_FROM_TEXT
                | SPRM_T_DXA_FROM_TEXT_RIGHT
                | SPRM_T_DYA_FROM_TEXT_BOTTOM
                | SPRM_T_TABLE_WIDTH
                | SPRM_T_TABLE_BORDERS
                | 0xd605
                | SPRM_T_F_AUTOFIT
                | SPRM_T_WIDTH_BEFORE
                | SPRM_T_WIDTH_AFTER
                | SPRM_T_WIDTH_INDENT
                | SPRM_T_CELL_SPACING_DEFAULT
                | SPRM_T_CELL_PADDING_DEFAULT
                | SPRM_T_CELL_PADDING_STYLE
                | SPRM_T_F_KEEP_FOLLOW
                | SPRM_T_F_NO_ALLOW_OVERLAP
                | SPRM_T_IPGP
                | SPRM_T_CNF
                | SPRM_T_SET_SHD_TABLE
                | SPRM_T_RSID
                | SPRM_T_CELL_VERT_ALIGN_STYLE
                | SPRM_T_CELL_NO_WRAP_STYLE
                | SPRM_T_CELL_SHD_STYLE
                | SPRM_T_C_HORZ_BANDS
                | SPRM_T_C_VERT_BANDS => {},
                _ => {
                    return Err(Error::Refused(Refusal::TransferDependency {
                        dependency: "table property whose cell positions cannot be shifted",
                    }));
                },
            }
        }
        if (insert.ok_or(COMPLEX)? || range_width)
            && let Some(w) = self.width
        {
            external::widths(&mut out, self.at, &[w])?;
        }
        let tap = TapParser::new(&bumpalo::Bump::new())
            .parse_tap(&out)
            .map_err(|_error| COMPLEX)?;
        if tap.cell_count != usize::from(self.boundary(self.count)) {
            return Err(COMPLEX);
        }
        if let Some(w) = self.width {
            let i = usize::from(self.at);
            let edges = tap.cell_boundaries.get(i..=i + 1).ok_or(COMPLEX)?;
            if edges[1].checked_sub(edges[0]) != Some(w) || !super::width_is(&tap, Some(self.at), w)
            {
                return Err(COMPLEX);
            }
        }
        Ok(out)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shading_moves_across_both_word_boundaries() -> Result<()> {
        for codes in &SHADING {
            for count in [22u8, 24, 44, 46, 62] {
                let mut body = op::SPRM_T_INSERT.to_le_bytes().to_vec();
                body.extend([0, count, 100, 0]);
                let entries: Vec<_> = (0..count)
                    .flat_map(|n| [0, 0, 0, 255, n, 0, 0, 0, 0, 0])
                    .collect();
                for (code, part) in codes.iter().zip(entries.chunks(220)) {
                    body.extend(op::SPRM_T_TABLE_HEADER.to_le_bytes());
                    body.push(0);
                    body.extend(code.to_le_bytes());
                    body.push(u8::try_from(part.len()).map_err(|_error| COMPLEX)?);
                    body.extend(part);
                }
                for at in [0, count - 1, count] {
                    let add = Resize {
                        at,
                        count,
                        width: Some(100),
                    }
                    .apply(&body)?;
                    let remove = Resize {
                        at,
                        count: count + 1,
                        width: None,
                    }
                    .apply(&add)?;
                    let colors = |bytes: &[u8]| -> Result<Vec<u8>> {
                        let mut result = Vec::new();
                        for r in records_of(bytes)?
                            .iter()
                            .filter(|r| codes.contains(&r.opcode))
                        {
                            assert_eq!(r.opcode, codes[result.len() / 22]);
                            assert!(r.operand_bytes().len() <= 220);
                            result.extend(r.operand_bytes().chunks_exact(10).map(|entry| entry[4]));
                        }
                        Ok(result)
                    };
                    let mut expected: Vec<_> = (0..count).collect();
                    assert_eq!(colors(&remove)?, expected);
                    expected.insert(usize::from(at), at.min(count - 1));
                    assert_eq!(colors(&add)?, expected);
                }
            }
        }
        Ok(())
    }
}
