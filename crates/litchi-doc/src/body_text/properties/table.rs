//! Direct formatting of the top-level row mark ([MS-DOC] 2.4.3 and 2.6.3).

pub(super) mod compatibility;
pub(super) mod external;
mod insert;

use super::{Edit, Error, PARAGRAPH_REVISIONS, Refusal, Result, papx_body_without};
use crate::parts::styles::StyleSheet;
use crate::parts::tap::{
    BorderStyle, BorderType, CellProperties, CellShading, TableJustification, TableProperties,
    TableWidth, TextDirection, VerticalAlignment, VerticalMergeStatus, WidthType,
};
use crate::parts::tap_parser::TapParser;
use crate::sprm::Grpprl;
use crate::sprm_operations as op;
use crate::writer::tap::{append_full_border, append_shading};

/// Direct row-mark properties in twips. Side bits select top, left, bottom,
/// right, then diagonal down and up or inside horizontal and vertical.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum TableValue {
    /// Cell background RGB.
    Fill([u8; 3]),
    /// Cell vertical alignment.
    Vertical(VerticalAlignment),
    /// Cell text flow.
    Direction(TextDirection),
    /// Stretch or compress the text into the cell.
    FitText(bool),
    /// Prefer a single line.
    NoWrap(bool),
    /// Cell width or preferred table width.
    Width(i16),
    /// Cell margins or row defaults.
    Padding(u8, i16),
    /// Cell or table borders.
    Border(u8, BorderStyle),
    /// Positive minimum height, negative exact height, or zero for automatic.
    Height(i16),
    /// Repeat this row as a header.
    Header(bool),
    /// Prevent a page break inside the row.
    CantSplit(bool),
    /// Logical table alignment.
    Align(TableJustification),
    /// Automatically resize columns to fit their contents.
    AutoFit(bool),
    /// Preferred table indent.
    Indent(i16),
    /// Cell spacing.
    CellSpacing(i16),
    /// Existing table style slot.
    Style(u16),
    /// One width per column in this row.
    Columns(Vec<i16>),
}

const COMPLEX: Error = Error::Refused(Refusal::ComplexTableCell);
const INVALID: Error = Error::Refused(Refusal::InvalidProperty);

fn records_of(body: &[u8]) -> Result<Grpprl<'_>> {
    Grpprl::parse(body).map_err(|error| Error::Invalid(error.into()))
}

// Only supersede records addressed to exactly this range (and side mask).
// A wider range still controls its other cells. Keep unknown bytes in order.
fn put(body: &mut Vec<u8>, code: u16, key: &[u8], value: &[u8]) -> Result<()> {
    let mut insert = None;
    let records = records_of(body)?;
    let mut next = Vec::with_capacity(body.len() + 3 + key.len() + value.len());
    for s in records.iter() {
        if code == op::SPRM_T_CELL_PADDING_DEFAULT && s.opcode == code {
            // A later default must not undo the new sides. Keep the other
            // sides at their original position, even across cell overrides.
            let remaining = s.operand_bytes()[2] & !key[2];
            if remaining != 0 {
                let at = next.len();
                next.extend_from_slice(&body[s.offset..s.offset + s.size]);
                next[at + 5] = remaining;
            }
            continue;
        }
        if s.opcode == code && s.operand_bytes().starts_with(key) {
            continue;
        }
        if (code == op::SPRM_T_ISTD && (s.opcode >> 10) & 7 == 5)
            || (code == op::SPRM_T_CELL_PADDING_DEFAULT && s.opcode == op::SPRM_T_CELL_PADDING)
            || (code == op::SPRM_T_DEF_TABLE_SHD80 && s.opcode == op::SPRM_T_DEF_TABLE_SHD)
        {
            insert.get_or_insert(next.len());
        }
        next.extend_from_slice(&body[s.offset..s.offset + s.size]);
    }
    let start = next.len();
    next.extend(code.to_le_bytes());
    if code >> 13 == 6 {
        next.push(u8::try_from(key.len() + value.len()).map_err(|_error| INVALID)?);
    }
    next.extend_from_slice(key);
    next.extend_from_slice(value);
    if let Some(at) = insert {
        let n = next.len() - start;
        next[at..].rotate_right(n);
    }
    *body = next;
    Ok(())
}

// TC80 records are optional. Keep them current for readers that do not
// apply the later range SPRMs. Override an existing range for this cell
// alone so that a shared range keeps its original effect elsewhere.
fn cell_flag(body: &mut Vec<u8>, cell: u8, code: u16, value: u8) -> Result<()> {
    let (mask, shift) = match code {
        op::SPRM_T_VERT_ALIGN => (3, 7),
        op::SPRM_T_FIT_TEXT => (1, 12),
        op::SPRM_T_F_CELL_NO_WRAP => (1, 13),
        _ => (7, 2),
    };
    let records = records_of(body)?;
    let ranged = records.iter().any(|s| s.opcode == code);
    let bytes = [value, 0];
    let len = if code == op::SPRM_T_TEXT_FLOW { 2 } else { 1 };
    let Some(def) = records.iter().find(|s| s.opcode == op::SPRM_T_DEF_TABLE) else {
        return put(body, code, &[cell, cell + 1], &bytes[..len]);
    };
    let offset = def.offset
        + 4
        + 3
        + 2 * usize::from(def.operand_byte().ok_or(COMPLEX)?)
        + 20 * usize::from(cell);
    if offset + 2 <= def.offset + def.size {
        let flags = u16::from_le_bytes([body[offset], body[offset + 1]]);
        let flags = (flags & !(mask << shift)) | (u16::from(value) << shift);
        body[offset..offset + 2].copy_from_slice(&flags.to_le_bytes());
        if !ranged {
            return Ok(());
        }
    }
    put(body, code, &[cell, cell + 1], &bytes[..len])
}

// Recompute the centers in one pass. Only requested cells get a new
// preferred width. Cells to their right move but retain their widths.
fn grid_layout(
    body: &mut [u8],
    first: usize,
    widths: &[i16],
    origin: Option<i16>,
) -> Result<usize> {
    let records = records_of(body)?;
    if records.iter().any(|s| {
        s.opcode == op::SPRM_T_DXA_COL || (!widths.is_empty() && s.opcode == op::SPRM_T_CELL_WIDTH)
    }) {
        return Err(COMPLEX);
    }
    let def = records
        .iter()
        .find(|s| s.opcode == op::SPRM_T_DEF_TABLE)
        .ok_or(COMPLEX)?;
    let span = def.offset + 4..def.offset + def.size;
    let data = &mut body[span];
    let tc = 3 + usize::from(data[0]) * 2;
    let (grid, cells) = data.split_at_mut(tc);
    let mut old = i16::from_le_bytes([grid[1], grid[2]]);
    let start = origin.unwrap_or(old);
    grid[1..3].copy_from_slice(&start.to_le_bytes());
    let mut pos = i32::from(start);
    for (i, edge) in grid[3..].as_chunks_mut::<2>().0.iter_mut().enumerate() {
        let end = i16::from_le_bytes(*edge);
        if let Some(&width) = i.checked_sub(first).and_then(|j| widths.get(j)) {
            if !(1..=31680).contains(&width) {
                return Err(INVALID);
            }
            if let Some(cell) = cells.get_mut(20 * i..20 * i + 4) {
                cell[1] = (cell[1] & !0x0e) | 6; // ftsDxa in TC80
                cell[2..].copy_from_slice(&width.to_le_bytes());
            }
            pos += i32::from(width);
        } else {
            pos += i32::from(end) - i32::from(old)
        }
        old = end;
        *edge = i16::try_from(pos)
            .ok()
            .filter(|p| (-31680..=31680).contains(p))
            .ok_or(INVALID)?
            .to_le_bytes();
    }
    Ok(cells.len() / 20)
}

fn shade(
    body: &mut Vec<u8>,
    index: usize,
    rgb: [u8; 3],
    cells: &[CellProperties],
    storage: Storage,
) -> Result<()> {
    let fill = CellShading {
        background_color: Some((rgb[0], rgb[1], rgb[2])),
        ..Default::default()
    };
    // A populated Shd has the same ten bytes in both arrays.
    let mut bytes = Vec::with_capacity(10);
    append_shading(&mut bytes, Some(fill), false);
    let offset = index * 10;
    // The ordinary array is used by older readers. The raw one distinguishes
    // style inheritance from an explicit unshaded cell.
    for &(code, raw) in compatibility::shading_records(body, storage)? {
        // LibreOffice can repeat an array. Each occurrence replaces only
        // the prefix it covers. Retain the preceding suffix byte for byte.
        let mut array = Vec::new();
        for record in records_of(body)?.iter().filter(|s| s.opcode == code) {
            let bytes = record.operand_bytes();
            array.resize(array.len().max(bytes.len()), 0);
            array[..bytes.len()].copy_from_slice(bytes);
        }
        for cell in cells.iter().take(index).skip(array.len() / 10) {
            append_shading(
                &mut array,
                cell.shading,
                !raw || cell.direct_style.shading && !cell.shading_inherits_from_style,
            );
        }
        array.resize(array.len().max(offset + 10), 0);
        array[offset..offset + 10].copy_from_slice(&bytes);
        put(body, code, &[], &array)?;
    }
    Ok(())
}

fn twips(n: i16) -> TableWidth {
    TableWidth {
        width_type: WidthType::Twips,
        value: n,
    }
}

fn width_is(tap: &TableProperties, column: Option<u8>, width: i16) -> bool {
    let (preferred, first, last) = match column {
        Some(i) => {
            let i = usize::from(i);
            (tap.cell_properties[i].preferred_width, i, i + 1)
        },
        None => (tap.preferred_width, 0, tap.cell_count),
    };
    if let Some(p) = preferred {
        return p == twips(width);
    }
    tap.cell_boundaries.get(last).is_some_and(|&edge| {
        // A table's derived total can differ slightly across rows due to
        // rounding. Explicit preferences and individual cells are exact.
        let actual = i32::from(edge) - i32::from(tap.cell_boundaries[first]);
        actual.abs_diff(i32::from(width)) <= if column.is_none() { 2 } else { 0 }
    })
}

fn padding_matches(cell: &CellProperties, mask: u8, width: i16) -> bool {
    [
        cell.padding_top,
        cell.padding_left,
        cell.padding_bottom,
        cell.padding_right,
    ]
    .iter()
    .enumerate()
    .all(|(i, &value)| mask & (1 << i) == 0 || value == Some(width))
}

// A default applies to every cell except sides explicitly overridden by
// sprmTCellPadding. Check the defaults themselves as well as the parsed TAP.
fn default_padding_matches(
    body: &[u8],
    tap: &TableProperties,
    mask: u8,
    width: i16,
) -> Result<bool> {
    let mut matching = 0;
    let mut overrides = [0u8; 63];
    for s in records_of(body)?.iter() {
        let data = s.operand_bytes();
        match s.opcode {
            op::SPRM_T_CELL_PADDING_DEFAULT => {
                matching &= !data[2];
                if data[3] == 3 && i16::from_le_bytes([data[4], data[5]]) == width {
                    matching |= data[2];
                }
            },
            op::SPRM_T_CELL_PADDING => {
                for m in &mut overrides[usize::from(data[0])..usize::from(data[1])] {
                    *m |= data[2];
                }
            },
            _ => {},
        }
    }
    Ok(matching & mask == mask
        && tap
            .cell_properties
            .iter()
            .zip(overrides)
            .all(|(cell, skip)| padding_matches(cell, mask & !skip, width)))
}

fn same_value(
    tap: &TableProperties,
    column: Option<u8>,
    resolved: Option<&CellProperties>,
    value: &TableValue,
) -> bool {
    use TableValue as V;
    if let Some(i) = column {
        let c = resolved.unwrap_or(&tap.cell_properties[usize::from(i)]);
        return match *value {
            V::Fill([r, g, b]) => c.background_color == Some((r, g, b)),
            V::Vertical(v) => c.vertical_alignment == v,
            V::NoWrap(b) => c.no_wrap == b,
            V::FitText(b) => c.fit_text == b,
            V::Direction(d) => c.text_direction == d,
            V::Padding(m, w) if (1..=15).contains(&m) => padding_matches(c, m, w),
            V::Width(w) if w > 0 => width_is(tap, column, w),
            _ => false,
        };
    }
    match *value {
        V::Style(id) => tap.table_style_index == Some(id),
        V::Height(h) => tap.row_height.unwrap_or(0) == h || (h > 0 && tap.row_height == Some(-h)),
        V::Header(b) => tap.is_header_row == b,
        V::CantSplit(b) => tap.allow_row_break != b,
        V::Align(a) => tap.justification == a,
        V::AutoFit(b) => tap.auto_fit == b,
        V::Indent(i) => tap.preferred_indent == Some(twips(i)),
        V::CellSpacing(n) => tap.cell_spacing.map_or(0, |v| i32::from(v.width)) == i32::from(n),
        V::Width(w) if w > 0 => width_is(tap, None, w),
        V::Columns(ref widths) if widths.len() == tap.cell_count => tap
            .cell_boundaries
            .windows(2)
            .zip(&tap.cell_properties)
            .zip(widths)
            .all(|((e, c), &w)| {
                w > 0
                    && i32::from(e[1]) - i32::from(e[0]) == i32::from(w)
                    && c.preferred_width.is_none_or(|p| p == twips(w))
            }),
        _ => false,
    }
}

fn inherits_border(tap: &TableProperties, body: &[u8], cell: u8, mut mask: u8) -> Result<bool> {
    for s in records_of(body)?
        .iter()
        .filter(|s| s.opcode == op::SPRM_T_SET_BRC)
    {
        let v = s.operand_bytes();
        if (v[0]..v[1]).contains(&cell) && v[7..] == [0xff; 4] {
            mask &= !v[2];
        }
    }
    Ok((mask & 1 != 0 && tap.border_top.is_some())
        || (mask & 2 != 0 && tap.border_left.is_some())
        || (mask & 4 != 0 && tap.border_bottom.is_some())
        || (mask & 8 != 0 && tap.border_right.is_some())
        || (mask & 5 != 0 && tap.border_horizontal.is_some())
        || (mask & 10 != 0 && tap.border_vertical.is_some()))
}

fn table_borders(tap: &TableProperties) -> [Option<BorderStyle>; 6] {
    [
        tap.border_top,
        tap.border_left,
        tap.border_bottom,
        tap.border_right,
        tap.border_horizontal,
        tap.border_vertical,
    ]
}

// Whether both values set the same property of the same side.
fn overlaps(a: &TableValue, b: &TableValue) -> bool {
    use TableValue as V;
    match (a, b) {
        (V::Border(a, _), V::Border(b, _)) | (V::Padding(a, _), V::Padding(b, _)) => a & b != 0,
        _ => std::mem::discriminant(a) == std::mem::discriminant(b),
    }
}

// Compare with the original resolved cell throughout. Parsing the modified
// TAP alone cannot recover conditional formatting from the rest of the table.
fn changes<'a>(
    body: &[u8],
    tap: &TableProperties,
    column: Option<u8>,
    resolved: Option<&CellProperties>,
    values: &'a [TableValue],
) -> Result<Vec<&'a TableValue>> {
    use TableValue as V;
    let mut pending: Vec<&TableValue> = Vec::new();
    let mut style_changed = false;
    // After a prior native edit the caller's cell can be stale. Without
    // a resolved cell, a plain TAP default cannot prove a style override
    // redundant.
    let unresolved = column.is_some() && resolved.is_none() && tap.table_style_index.is_some();
    let change_grid = values
        .iter()
        .any(|v| matches!(v, V::Columns(_)) && !same_value(tap, column, resolved, v));
    let is_style = |v: &&V| matches!(v, V::Style(_));
    for value in values
        .iter()
        .filter(is_style)
        .chain(values.iter().filter(|v| !is_style(v)))
    {
        let same = match *value {
            V::Border(mask, border) if (1..=63).contains(&mask) => {
                let sides = if let Some(i) = column {
                    let b = resolved
                        .unwrap_or(&tap.cell_properties[usize::from(i)])
                        .borders;
                    [
                        b.top,
                        b.left,
                        b.bottom,
                        b.right,
                        b.diagonal_down,
                        b.diagonal_up,
                    ]
                } else {
                    table_borders(tap)
                };
                let target = (border.border_type != BorderType::None).then_some(border);
                // A missing border can inherit a table line. An explicit
                // nil Brc suppresses that line instead.
                sides
                    .iter()
                    .enumerate()
                    .all(|(i, &b)| mask & (1 << i) == 0 || b == target)
                    && (column.is_none()
                        || target.is_some()
                        || !inherits_border(tap, body, column.unwrap_or(0), mask)?)
            },
            V::Padding(mask, width) if column.is_none() && (1..=15).contains(&mask) => {
                default_padding_matches(body, tap, mask, width)?
            },
            V::Width(_) if change_grid && tap.preferred_width.is_none() => false,
            _ => same_value(tap, column, resolved, value),
        };
        // A new style can replace values that matched the original row.
        // Keep explicit overrides even when they equal the old defaults.
        // The original no longer applies once an earlier value replaced it.
        if !same
            || pending.iter().any(|earlier| overlaps(earlier, value))
            || (unresolved && matches!(value, V::Vertical(_) | V::NoWrap(_) | V::Border(..)))
            || (style_changed
                && matches!(
                    value,
                    V::Align(_)
                        | V::Indent(_)
                        | V::CellSpacing(_)
                        | V::Border(..)
                        | V::Header(_)
                        | V::CantSplit(_)
                ))
        {
            style_changed |= matches!(value, V::Style(_));
            pending.push(value);
        }
    }
    Ok(pending)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Storage {
    Inline,
    Data,
    Compatibility,
}

fn format_copy(
    mut body: Vec<u8>,
    column: Option<u8>,
    values: &[TableValue],
    expected: usize,
    sheet: Option<&StyleSheet>,
    resolved: Option<&CellProperties>,
    storage: Storage,
) -> Result<Vec<u8>> {
    use TableValue as V;
    let arena = bumpalo::Bump::new();
    let parser = TapParser::new(&arena);
    let records = records_of(&body)?;
    let insert = {
        let mut defs = records
            .iter()
            .filter(|s| matches!(s.opcode, op::SPRM_T_DEF_TABLE | op::SPRM_T_INSERT));
        let def = defs.next().ok_or_else(|| storage.layout_error())?;
        if defs.next().is_some() || (def.opcode == op::SPRM_T_INSERT && storage != Storage::Data) {
            return Err(COMPLEX);
        }
        def.opcode == op::SPRM_T_INSERT
    };
    if records.iter().any(|s| {
        matches!(
            s.opcode,
            op::SPRM_P_HUGE_PAPX
                | op::SPRM_P_F_INNER_TTP
                | op::SPRM_P_F_INNER_TABLE_CELL
                | op::SPRM_P_WALL
                | op::SPRM_T_WALL
                | op::SPRM_T_PROP_RMARK
                | op::SPRM_T_DELETE
        ) || PARAGRAPH_REVISIONS.contains(&s.opcode)
            || (s.opcode == op::SPRM_P_ITAP && s.operand_dword() != Some(1))
    }) {
        return Err(COMPLEX);
    }
    let parse = |bytes: &[u8]| match sheet {
        Some(styles) => parser.parse_tap_with_stylesheet(
            bytes,
            styles,
            &mut crate::leniency::ToleranceReport::default(),
        ),
        None => parser.parse_tap(bytes),
    };
    let mut tap = parse(&body).map_err(|error| storage.parse_error(error))?;
    if tap
        .cell_properties
        .iter()
        .any(|c| c.vertical_merge_status != VerticalMergeStatus::None)
    {
        return Err(Error::Refused(Refusal::VerticallyMergedRow));
    }
    if tap.cell_count != expected
        || expected == 0
        || column.is_some_and(|c| usize::from(c) >= expected)
    {
        return Err(storage.layout_error());
    }
    let cell = column.unwrap_or(0);
    let pending = changes(&body, &tap, column, resolved, values)?;
    if pending.is_empty() {
        // An unchanged compatibility copy still needs its pointer patched.
        return Ok(if storage == Storage::Compatibility {
            body
        } else {
            Vec::new()
        });
    }
    for value in pending {
        if storage == Storage::Inline && body.len() + 2 > super::paragraph::MAX_PAPX_BYTES {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        let [lo, hi] = match *value {
            V::Width(n) | V::Indent(n) | V::Padding(_, n) | V::CellSpacing(n) => n.to_le_bytes(),
            _ => [0; 2],
        };
        match (column, value) {
            // Word materializes these in the compatibility definition.
            (_, V::Style(_) | V::Border(..)) if storage == Storage::Compatibility => continue,
            (Some(i), &V::Fill(rgb)) => {
                if i >= 22
                    || records_of(&body)?.iter().any(|s| {
                        matches!(
                            s.opcode,
                            op::SPRM_T_SET_SHD | op::SPRM_T_SET_SHD_ODD | op::SPRM_T_SET_SHD_TABLE
                        )
                    })
                {
                    return Err(COMPLEX);
                }
                shade(
                    &mut body,
                    usize::from(i),
                    rgb,
                    &tap.cell_properties,
                    storage,
                )?;
            },
            (Some(_), &V::Vertical(v)) => {
                cell_flag(&mut body, cell, op::SPRM_T_VERT_ALIGN, v as u8)?
            },
            (Some(_), &V::NoWrap(b)) => {
                cell_flag(&mut body, cell, op::SPRM_T_F_CELL_NO_WRAP, b.into())?
            },
            (Some(_), &V::FitText(b)) => cell_flag(&mut body, cell, op::SPRM_T_FIT_TEXT, b.into())?,
            (Some(_), &V::Direction(d)) => {
                let flow = match d {
                    TextDirection::LrTb => 0,
                    TextDirection::TbRl => 1,
                    TextDirection::BtLr => 3,
                    TextDirection::LrBt => 4,
                    TextDirection::TbLr => 5,
                };
                cell_flag(&mut body, cell, op::SPRM_T_TEXT_FLOW, flow)?;
            },
            (Some(i), &V::Width(w)) if insert => external::widths(&mut body, i, &[w])?,
            (None, V::Columns(ws)) if insert && ws.len() == expected => {
                external::widths(&mut body, 0, ws)?;
            },
            (Some(i), &V::Width(w)) => {
                grid_layout(&mut body, usize::from(i), &[w], None)?;
            },
            (None, V::Columns(ws)) if ws.len() == expected => {
                // The whole grid is being replaced. Supersede existing
                // range widths so they cannot override the new TC80s.
                body = papx_body_without(&body, &[op::SPRM_T_DXA_COL, op::SPRM_T_CELL_WIDTH])?;
                let descriptors = grid_layout(&mut body, 0, ws, None)?;
                // Keep explicit preferences on cells without a TC80.
                for (i, &w) in ws.iter().enumerate().skip(descriptors) {
                    if tap.cell_properties[i].preferred_width.is_some() {
                        let cell = u8::try_from(i).map_err(|_error| INVALID)?;
                        put(
                            &mut body,
                            op::SPRM_T_CELL_WIDTH,
                            &[cell, cell + 1],
                            &[3, w.to_le_bytes()[0], w.to_le_bytes()[1]],
                        )?;
                    }
                }
            },
            (_, &V::Padding(mask, _)) if (1..=15).contains(&mask) => {
                let code = if column.is_some() {
                    op::SPRM_T_CELL_PADDING
                } else {
                    op::SPRM_T_CELL_PADDING_DEFAULT
                };
                put(&mut body, code, &[cell, cell + 1, mask], &[3, lo, hi])?;
            },
            (_, &V::Border(mask, border)) if (1..=63).contains(&mask) => {
                let mut bytes = Vec::new();
                if column.is_some() {
                    append_full_border(&mut bytes, Some(border), true).map_err(|_error| INVALID)?;
                    put(
                        &mut body,
                        op::SPRM_T_SET_BRC,
                        &[cell, cell + 1, mask],
                        &bytes,
                    )?;
                } else {
                    let mut borders = table_borders(&tap);
                    for (i, b) in borders.iter_mut().enumerate() {
                        if mask & (1 << i) != 0 {
                            *b = Some(border);
                        }
                        append_full_border(&mut bytes, *b, false).map_err(|_error| INVALID)?;
                    }
                    put(&mut body, op::SPRM_T_TABLE_BORDERS, &[], &bytes)?;
                }
            },
            (None, &V::Height(h)) => {
                put(&mut body, op::SPRM_T_DYA_ROW_HEIGHT, &[], &h.to_le_bytes())?
            },
            (None, &V::Header(b)) => put(&mut body, op::SPRM_T_TABLE_HEADER, &[], &[b.into()])?,
            (None, &V::CantSplit(b)) => {
                put(&mut body, op::SPRM_T_F_CANT_SPLIT90, &[], &[b.into()])?;
                put(&mut body, op::SPRM_T_F_CANT_SPLIT, &[], &[b.into()])?;
            },
            (None, &V::Width(1..=31680)) => {
                put(&mut body, op::SPRM_T_TABLE_WIDTH, &[], &[3, lo, hi])?
            },
            (None, &V::Indent(indent)) => {
                // Some producers align the edge with the indent, others
                // offset it by the half-gap. Preserve the existing offset.
                let edge = tap.cell_boundaries[0];
                let offset = match tap.preferred_indent {
                    Some(w) if w.width_type == WidthType::Twips => {
                        i32::from(edge) - i32::from(w.value)
                    },
                    _ if edge == -tap.gap_half => i32::from(edge),
                    _ => 0,
                };
                let origin = i32::from(indent) + offset;
                let origin = i16::try_from(origin)
                    .ok()
                    .filter(|n| (-31680..=31680).contains(n))
                    .ok_or(INVALID)?;
                if !insert {
                    grid_layout(&mut body, 0, &[], Some(origin))?;
                }
                let left = origin.checked_add(tap.gap_half).ok_or(INVALID)?;
                put(&mut body, op::SPRM_T_DXA_LEFT, &[], &left.to_le_bytes())?;
                put(&mut body, op::SPRM_T_WIDTH_INDENT, &[], &[3, lo, hi])?;
            },
            (None, &V::CellSpacing(_)) => {
                let code = op::SPRM_T_CELL_SPACING_DEFAULT;
                put(&mut body, code, &[], &[0, 1, 15, 3, lo, hi])?;
            },
            (None, &V::AutoFit(b)) => put(&mut body, op::SPRM_T_F_AUTOFIT, &[], &[b.into()])?,
            (None, &V::Style(id)) => put(&mut body, op::SPRM_T_ISTD, &[], &id.to_le_bytes())?,
            (None, &V::Align(v)) => {
                let physical = if tap.right_to_left {
                    2 - v as u8
                } else {
                    v as u8
                };
                put(&mut body, op::SPRM_T_JC90, &[], &[physical, 0])?;
                put(&mut body, op::SPRM_T_JC, &[], &[v as u8, 0])?;
            },
            _ => return Err(INVALID),
        }
        tap = parse(&body).map_err(|_error| INVALID)?;
        if let (None, V::Padding(mask, width)) = (column, value)
            && !default_padding_matches(&body, &tap, *mask, *width)?
        {
            return Err(INVALID);
        }
    }
    Ok(body)
}

impl Edit {
    pub(crate) fn set_rows(
        &mut self,
        rows: &[crate::Row],
        column: Option<u8>,
        values: &[TableValue],
    ) -> Result<()> {
        if values.is_empty() || rows.is_empty() {
            return Err(INVALID);
        }
        // Some inline tables have no stylesheet. Only load it if a row
        // uses one or the assignment requests a new style.
        let mut sheet = None;
        let needs_style = values.iter().any(|v| matches!(v, TableValue::Style(_)));
        // Rows and revisions are both in main-story order.
        use crate::tracked_revision::RevisionKind;
        let revisions = self.editor.revisions().map_err(Error::Invalid)?;
        let mut revisions = revisions
            .iter()
            .filter(|r| {
                matches!(
                    r.kind,
                    RevisionKind::Insertion
                        | RevisionKind::Deletion
                        | RevisionKind::MoveFrom
                        | RevisionKind::MoveTo
                )
            })
            .peekable();
        let mut changes = Vec::new();
        let mut data = external::Data {
            source: self.editor.data(),
            appended: Vec::new(),
        };
        for row in rows {
            let end = row.cp_range().ok_or(COMPLEX)?.end();
            let mark = end.checked_sub(1).ok_or(COMPLEX)?;
            let before = external::row_mark(&self.editor, mark)?;
            let cells = row.cells_slice();
            if cells.iter().any(|c| {
                c.direct_paragraph_indices().count() != c.paragraphs_including_nested().len()
            }) {
                return Err(Error::Refused(Refusal::NestedTable));
            }
            while revisions.next_if(|r| r.end_cp <= mark).is_some() {}
            if revisions.peek().is_some_and(|r| r.start_cp < end) {
                return Err(Error::Refused(Refusal::TrackedText));
            }
            let copies = external::RowProperties::read(before, data.source)?;
            let resolved = column
                .filter(|_| !self.auxiliary_changed)
                .and_then(|i| cells.get(usize::from(i))?.properties());
            if sheet.is_none() && (needs_style || copies.uses_style()?) {
                let styles = self.editor.stylesheet().map_err(Error::Invalid)?;
                for v in values {
                    if let TableValue::Style(id) = v
                        && styles
                            .get(*id)
                            .is_none_or(|s| s.kind != crate::parts::styles::StyleKind::Table)
                    {
                        return Err(INVALID);
                    }
                }
                sheet = Some(styles);
            }
            let formatted = copies.format(
                &mut data,
                column,
                values,
                cells.len(),
                sheet.as_ref(),
                resolved,
            )?;
            if formatted.is_empty() {
                continue;
            }
            let mut after = before[..2].to_vec();
            after.extend(formatted);
            if before == after {
                continue;
            }
            if after.len() > super::paragraph::MAX_PAPX_BYTES {
                return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
            }
            let observed = self
                .changes
                .len()
                .saturating_add(self.auxiliary_operations)
                .saturating_add(changes.len() + 1);
            let limit = self.source.transaction_limits.operations;
            if observed > limit {
                return Err(Error::Refused(Refusal::OperationLimit { observed, limit }));
            }
            changes.push((mark, after));
        }
        if changes.is_empty() {
            return Ok(());
        }
        if !self
            .editor
            .replace_row_layouts(&changes, &data.appended)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ParagraphLayoutDependency));
        }
        // These changes use the exact package snapshots. There is no
        // corresponding durable text operation or three-way merge.
        self.auxiliary_changed = true;
        self.auxiliary_operations += changes.len();
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn format_row(
        body: Vec<u8>,
        column: Option<u8>,
        values: &[TableValue],
        expected: usize,
        sheet: Option<&StyleSheet>,
        resolved: Option<&CellProperties>,
    ) -> Result<Vec<u8>> {
        format_copy(
            body,
            column,
            values,
            expected,
            sheet,
            resolved,
            Storage::Inline,
        )
    }

    #[test]
    fn only_derived_table_widths_allow_grid_rounding() -> Result<()> {
        let body = vec![0x08, 0xd6, 6, 0, 1, 0, 0, 100, 0];
        let set = |body, column, width| {
            format_row(body, column, &[TableValue::Width(width)], 1, None, None)
        };
        assert!(set(body.clone(), None, 102)?.is_empty());
        assert!(!set(body.clone(), Some(0), 101)?.is_empty());
        let explicit = set(body, None, 103)?;
        assert!(!explicit.is_empty());
        assert!(!set(explicit, None, 102)?.is_empty());
        Ok(())
    }

    #[test]
    fn equal_grid_does_not_hide_a_cell_width_range() -> Result<()> {
        let body = vec![
            0x08, 0xd6, 8, 0, 2, 0, 0, 100, 0, 200, 0, 0x35, 0xd6, 5, 0, 2, 3, 50, 0,
        ];
        let widths = [TableValue::Columns(vec![100, 100])];
        let edited = format_row(body, None, &widths, 2, None, None)?;
        let tap = TapParser::new(&bumpalo::Bump::new())
            .parse_tap(&edited)
            .map_err(Error::Invalid)?;
        assert!(
            tap.cell_properties
                .iter()
                .all(|c| c.preferred_width == Some(twips(100)))
        );
        assert!(format_row(edited, None, &widths, 2, None, None)?.is_empty());
        Ok(())
    }

    #[test]
    fn default_padding_removes_only_overlapping_sides_and_keeps_cell_overrides() -> Result<()> {
        let body = vec![
            0x08, 0xd6, 8, 0, 2, 0, 0, 100, 0, 200, 0, 0x34, 0xd6, 6, 0, 1, 15, 3, 50, 0, 0x32,
            0xd6, 6, 0, 1, 2, 3, 244, 1, 0x34, 0xd6, 6, 0, 1, 2, 3, 58, 0,
        ];
        let edit = format_row(body, None, &[TableValue::Padding(2, 300)], 2, None, None)?;
        let arena = bumpalo::Bump::new();
        let parser = TapParser::new(&arena);
        let tap = parser.parse_tap(&edit).map_err(Error::Invalid)?;
        assert_eq!(tap.cell_properties[0].padding_left, Some(500));
        assert_eq!(tap.cell_properties[1].padding_left, Some(300));
        assert_eq!(tap.cell_properties[1].padding_bottom, Some(50));
        let edit = format_row(edit, None, &[TableValue::Padding(15, 300)], 2, None, None)?;
        let tap = parser.parse_tap(&edit).map_err(Error::Invalid)?;
        assert_eq!(tap.cell_properties[0].padding_left, Some(500));
        assert!(padding_matches(&tap.cell_properties[1], 15, 300));
        assert_eq!(
            records_of(&edit)?
                .iter()
                .filter(|s| s.opcode == op::SPRM_T_CELL_PADDING_DEFAULT)
                .count(),
            1
        );
        Ok(())
    }

    #[test]
    fn a_later_value_wins_even_when_it_equals_the_original() -> Result<()> {
        use TableValue as V;
        let body = vec![0x08, 0xd6, 8, 0, 2, 0, 0, 100, 0, 200, 0];
        let start = |column| {
            let values = [V::Padding(15, 50)];
            format_row(body.clone(), column, &values, 2, None, None)
        };
        let read = |edited: &[u8]| {
            TapParser::new(&bumpalo::Bump::new())
                .parse_tap(edited)
                .map_err(Error::Invalid)
        };
        for column in [None, Some(0)] {
            let sides = [V::Padding(15, 100), V::Padding(1, 50)];
            let edited = format_row(start(column)?, column, &sides, 2, None, None)?;
            let cell = &read(&edited)?.cell_properties[0];
            assert!(padding_matches(cell, 1, 50) && padding_matches(cell, 14, 100));
            let sides = [V::Padding(1, 50), V::Padding(15, 100)];
            let edited = format_row(start(column)?, column, &sides, 2, None, None)?;
            assert!(padding_matches(&read(&edited)?.cell_properties[0], 15, 100));
        }
        for values in [
            [V::FitText(true), V::FitText(false)],
            [V::NoWrap(true), V::NoWrap(false)],
        ] {
            let edited = format_row(body.clone(), Some(0), &values, 2, None, None)?;
            let cell = &read(&edited)?.cell_properties[0];
            assert!(!cell.fit_text && !cell.no_wrap);
        }
        let heights = [V::Height(300), V::Height(0)];
        let edited = format_row(body.clone(), None, &heights, 2, None, None)?;
        assert!(same_value(&read(&edited)?, None, None, &heights[1]));
        Ok(())
    }

    #[test]
    fn indent_preserves_the_original_gap_offset() -> Result<()> {
        for origin in [-108i16, 0] {
            let mut body = vec![2, 0x96, 108, 0, 8, 0xd6, 6, 0, 1];
            body.extend(origin.to_le_bytes());
            body.extend((origin + 800).to_le_bytes());
            body.extend([0x61, 0xf6, 3, 0, 0]);
            let edited = format_row(body, None, &[TableValue::Indent(240)], 1, None, None)?;
            let tap = TapParser::new(&bumpalo::Bump::new())
                .parse_tap(&edited)
                .map_err(Error::Invalid)?;
            assert_eq!(tap.cell_boundaries, [origin + 240, origin + 1040]);
            assert_eq!(tap.indent_left, origin + 348);
        }
        Ok(())
    }

    #[test]
    fn repeated_shading_arrays_preserve_the_last_value_for_each_cell() -> Result<()> {
        let mut body = vec![0x08, 0xd6, 8, 0, 2, 0, 0, 100, 0, 200, 0];
        let first = [0, 0, 0, 255, 1, 2, 3, 0, 0, 0];
        let second = [0, 0, 0, 255, 4, 5, 6, 0, 0, 0];
        body.extend([0x70, 0xd6, 20]);
        body.extend(first);
        body.extend(second);
        body.extend([0x70, 0xd6, 10]);
        body.extend(first);
        let edited = format_row(body, Some(0), &[TableValue::Fill([7, 8, 9])], 2, None, None)?;
        let tap = TapParser::new(&bumpalo::Bump::new())
            .parse_tap(&edited)
            .map_err(Error::Invalid)?;
        assert_eq!(tap.cell_properties[0].background_color, Some((7, 8, 9)));
        assert_eq!(tap.cell_properties[1].background_color, Some((4, 5, 6)));
        Ok(())
    }

    #[test]
    fn range_override_keeps_unknown_records_and_the_neighbour() -> Result<()> {
        let mut body = vec![
            0xff, 0x25, 0x37, // unknown paragraph property
            0x08, 0xd6, 8, 0, 2, 0, 0, 100, 0, 200, 0, // two cells without TC80s
            0x39, 0xd6, 3, 0, 2, 1, // nowrap on both
            0xfe, 0x25, 0x43,
        ];
        let values = [TableValue::NoWrap(false)];
        let edited = format_row(body.clone(), Some(1), &values, 2, None, None)?;
        body.extend([0x39, 0xd6, 3, 1, 2, 0]);
        assert_eq!(edited, body);
        let tap = TapParser::new(&bumpalo::Bump::new())
            .parse_tap(&edited)
            .map_err(Error::Invalid)?;
        assert!(tap.cell_properties[0].no_wrap);
        assert!(!tap.cell_properties[1].no_wrap);
        assert!(format_row(edited, Some(1), &values, 2, None, None)?.is_empty());
        Ok(())
    }
}
