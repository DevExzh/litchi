//! Word 97 and 2000 ignore sprmPTableProps and table styles ([MS-DOC] 2.4.3).
//! Keep the palette and full-color records in their view of the row consistent.

use super::external::EXTERNAL;
use super::{
    BorderStyle, Error, INVALID, Refusal, Result, Storage, StyleSheet, TableProperties,
    TableValue as V, TapParser, append_full_border, op, put, records_of, table_borders,
};

const TABLE_BORDERS80: u16 = 0xd605;
const CELL_COLORS: [u16; 4] = [0xd61a, 0xd61b, 0xd61c, 0xd61d];

pub(super) fn style_change(body: &[u8], values: &[V], sheet: Option<&StyleSheet>) -> Result<bool> {
    let Some(&V::Style(id)) = values.iter().find(|v| matches!(v, V::Style(_))) else {
        return Ok(false);
    };
    let sheet = sheet.ok_or(INVALID)?;
    let old = records_of(body)?
        .iter()
        .filter(|s| s.opcode == op::SPRM_T_ISTD)
        .last()
        .and_then(|s| s.operand_word());
    let (effective, new) = sheet.resolve_table_properties(id).map_err(Error::Invalid)?;
    let previous = if let Some(old) = old {
        let (index, previous) = sheet
            .resolve_table_properties(old)
            .map_err(Error::Invalid)?;
        if index == effective {
            return Ok(false);
        }
        previous
    } else {
        TableProperties::with_cell_count(0)
    };
    // These defaults would require reformatting cells or changing the grid.
    // Only the six resolved table borders can be materialized independently.
    if previous.style_defaults != new.style_defaults
        || previous.conditional_formats != new.conditional_formats
        || previous.width_before != new.width_before
        || previous.preferred_indent != new.preferred_indent
        || previous.cell_spacing != new.cell_spacing
        || previous.is_header_row != new.is_header_row
        || previous.allow_row_break != new.allow_row_break
        || previous.legacy_physical_justification != new.legacy_physical_justification
        || previous.modern_logical_justification != new.modern_logical_justification
    {
        return Err(Error::Refused(Refusal::ExternalTableStyle));
    }
    Ok(true)
}

pub(in crate::body_text::properties) fn nearest([r, g, b]: [u8; 3]) -> u8 {
    (1..=16)
        .min_by_key(|&i| {
            let (x, y, z) = TapParser::ico_to_rgb(i).unwrap_or_default();
            u32::from(x.abs_diff(r)).pow(2)
                + u32::from(y.abs_diff(g)).pow(2)
                + u32::from(z.abs_diff(b)).pow(2)
        })
        .unwrap_or_default()
}

// Brc80 packs the same width, line type and effects as Brc, with an Ico
// instead of a COLORREF. An automatic color has palette index zero.
pub(in crate::body_text::properties) fn border80(b: &[u8]) -> Result<[u8; 4]> {
    // A zero TC80 border can inherit a table line. Preserve an explicit
    // cancellation as Brc80MayBeNil ([MS-DOC] 2.9.18).
    if b[4..] == [0xff; 4] {
        return Ok([0xff; 4]);
    }
    if b[5] == 0 {
        return Ok([0; 4]);
    }
    if matches!(b[5], 26 | 27) {
        return Err(EXTERNAL);
    }
    let ico = if b[3] == 0 {
        nearest([b[0], b[1], b[2]])
    } else {
        0
    };
    Ok([b[4], b[5], ico, b[6]])
}

fn write_table(body: &mut Vec<u8>, borders: [Option<BorderStyle>; 6]) -> Result<()> {
    let mut full = Vec::with_capacity(48);
    let mut old = Vec::with_capacity(24);
    for border in borders {
        append_full_border(&mut full, border, false).map_err(|_error| INVALID)?;
        old.extend(border80(&full[full.len() - 8..])?);
    }
    put(body, TABLE_BORDERS80, &[], &old)?;
    put(body, op::SPRM_T_TABLE_BORDERS, &[], &full)
}

fn cell_border(body: &mut Vec<u8>, cell: u8, mask: u8, border: BorderStyle) -> Result<()> {
    // TC80 has four sides and no diagonal slots ([MS-DOC] 2.9.313).
    if mask & 15 == 0 {
        return Ok(());
    }
    let mut full = Vec::with_capacity(8);
    append_full_border(&mut full, Some(border), true).map_err(|_error| INVALID)?;
    let old = border80(&full)?;
    let index = usize::from(cell);
    let records = records_of(body)?;
    let def = records
        .iter()
        .find(|s| s.opcode == op::SPRM_T_DEF_TABLE)
        .ok_or(EXTERNAL)?;
    let count = usize::from(def.operand_byte().ok_or(EXTERNAL)?);
    // Skip the long operand header, count and grid, then flags and width.
    let first = def.offset + 4 + 1 + 2 * (count + 1) + 4;
    let end = def.offset + def.size;
    if first + 20 * index + 16 > end {
        return Err(EXTERNAL);
    }
    let mut colors = [None; 4];
    for record in records.iter() {
        match record.opcode {
            0xd61a..=0xd61d => {
                colors[usize::from(record.opcode - 0xd61a)] = Some(record.offset + 3)
            },
            0xd620 | op::SPRM_T_SET_BRC => {
                let data = record.operand_bytes();
                if (data[0]..data[1]).contains(&cell) && data[2] & mask != 0 {
                    return Err(EXTERNAL);
                }
            },
            op::SPRM_T_CELL_BRC_TYPE => return Err(EXTERNAL),
            _ => {},
        }
    }
    for (side, code) in CELL_COLORS.into_iter().enumerate() {
        if mask & (1 << side) == 0 {
            continue;
        }
        let start = first + 20 * index + 4 * side;
        body[start..start + 4].copy_from_slice(&old);
        if let Some(at) = colors[side] {
            body.get_mut(at + 4 * index..at + 4 * index + 4)
                .ok_or(EXTERNAL)?
                .copy_from_slice(&full[..4]);
        } else {
            // A color array, when present, must cover every cell. Preserve
            // the palette colors of cells that had only a TC80.
            let mut array = Vec::with_capacity(4 * count);
            for i in 0..count {
                let at = first + 20 * i + 4 * side;
                let rgb = body[..end]
                    .get(at + 2)
                    .and_then(|&ico| TapParser::ico_to_rgb(ico));
                array.extend(rgb.map_or([0, 0, 0, 255], |(r, g, b)| [r, g, b, 0]));
            }
            array[4 * index..4 * index + 4].copy_from_slice(&full[..4]);
            put(body, code, &[], &array)?;
        }
    }
    Ok(())
}

// Raw defaults distinguish style inheritance. The compatibility row has
// no style to inherit from, so only refresh a raw array already present.
// Adding a third array can overflow the inline PAPX on otherwise editable rows.
pub(super) fn shading_records(body: &[u8], storage: Storage) -> Result<&'static [(u16, bool)]> {
    static ARRAYS: [(u16, bool); 2] = [
        (op::SPRM_T_DEF_TABLE_SHD, false),
        (op::SPRM_T_DEF_TABLE_SHD_RAW, true),
    ];
    if storage == Storage::Compatibility
        && !records_of(body)?
            .iter()
            .any(|s| s.opcode == op::SPRM_T_DEF_TABLE_SHD_RAW)
    {
        return Ok(&ARRAYS[..1]);
    }
    Ok(&ARRAYS)
}

fn fill(body: &mut Vec<u8>, cell: u8, rgb: [u8; 3]) -> Result<()> {
    let mut old = Vec::new();
    for record in records_of(body)?.iter() {
        if record.opcode == op::SPRM_T_DEF_TABLE_SHD80 {
            let bytes = record.operand_bytes();
            old.resize(old.len().max(bytes.len()), 0xff);
            old[..bytes.len()].copy_from_slice(bytes);
        }
    }
    let start = 2 * usize::from(cell);
    old.resize(old.len().max(start + 2), 0xff);
    old[start..start + 2].copy_from_slice(&(u16::from(nearest(rgb)) << 5).to_le_bytes());
    put(body, op::SPRM_T_DEF_TABLE_SHD80, &[], &old)
}

pub(super) fn update(
    body: &mut Vec<u8>,
    primary: &[u8],
    column: Option<u8>,
    values: &[V],
    sheet: Option<&StyleSheet>,
    style_change: bool,
) -> Result<()> {
    if let Some(cell) = column {
        for value in values {
            match *value {
                V::Border(mask, b) => cell_border(body, cell, mask, b)?,
                V::Fill(rgb) => fill(body, cell, rgb)?,
                _ => {},
            }
        }
    } else if style_change || values.iter().any(|v| matches!(v, V::Border(..))) {
        let arena = bumpalo::Bump::new();
        let parser = TapParser::new(&arena);
        let mut borders = if style_change {
            let resolved = parser
                .parse_tap_with_stylesheet(
                    primary,
                    sheet.ok_or(INVALID)?,
                    &mut crate::leniency::ToleranceReport::default(),
                )
                .map_err(Error::Invalid)?;
            table_borders(&resolved)
        } else {
            table_borders(&parser.parse_tap(body).map_err(Error::Invalid)?)
        };
        for value in values {
            if let V::Border(mask, border) = *value {
                for (i, side) in borders.iter_mut().enumerate() {
                    if mask & (1 << i) != 0 {
                        *side = Some(border);
                    }
                }
            }
        }
        write_table(body, borders)?;
    }
    Ok(())
}
