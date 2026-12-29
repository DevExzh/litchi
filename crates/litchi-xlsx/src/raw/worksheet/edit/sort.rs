//! Permute the original cell spans so styles, cached results and extensions
//! travel together. Only a moved formula's relative references are translated.

use super::codec::{self, CellSlot};
use crate::workbook::settings::sort::{Order, attribute, refused};
use crate::{Address, Cell, Rect, Result, Worksheet};
use litchi_core::xml::escape_xml;
use quick_xml::events::Event;

pub(crate) fn reorder(
    xml: &[u8],
    sheet: &Worksheet,
    requested: Rect,
    order: &Order,
) -> Result<Vec<u8>> {
    let layout = codec::scan(xml)?;
    if layout.protected {
        return Err(refused("the worksheet is protected"));
    }
    if layout.merged.iter().any(|r| r.overlaps(requested)) {
        return Err(refused("unmerge cells before sorting the range"));
    }
    if layout.formula_ranges.iter().any(|r| r.overlaps(order.area)) {
        return Err(refused(
            "sorting would split a shared, array or data-table formula",
        ));
    }
    if !order.changed() {
        return Ok(xml.to_vec());
    }
    let data = &layout.sheet_data;
    let first = order.area.start().row().get();
    let start_col = order.area.start().column().get();
    let (end, end_col) = order.area.end();
    let rows = &data.rows[data.rows.partition_point(|r| r.number <= first)
        ..data.rows.partition_point(|r| r.number <= end)];
    let whole = rows
        .iter()
        .all(|row| row.cells.iter().all(|c| order.area.contains(c.address)));
    let mut slots = vec![None; order.sources.len()];
    for row in rows {
        slots[(row.number - first - 1) as usize] = Some(row);
    }
    let mut out = Vec::with_capacity(xml.len());
    let mut cursor = 0;
    for ((dest, &src), &old) in (first..).zip(&order.sources).zip(&slots) {
        if src == dest {
            continue;
        }
        let source = slots[(src - first) as usize];
        let cells = source.map_or(&[][..], |row| {
            let lo = row
                .cells
                .partition_point(|c| c.address.column().get() < start_col);
            let hi = row
                .cells
                .partition_point(|c| c.address.column().get() < end_col);
            &row.cells[lo..hi]
        });
        if let Some(row) = old {
            out.extend_from_slice(&xml[cursor..row.span.start]);
            cursor = row.span.end;
        } else {
            if cells.is_empty() && (!whole || source.is_none()) {
                continue;
            }
            let at = rows
                .get(rows.partition_point(|r| r.number <= dest))
                .map_or_else(
                    || rows.last().map_or(data.tag_end, |r| r.span.end),
                    |r| r.span.start,
                );
            out.extend_from_slice(&xml[cursor..at]);
            cursor = at;
        }
        let shell = if whole { source } else { old };
        let mut pos = 0;
        let mut close = 0;
        let name;
        if let Some(row) = shell {
            name = row.tag.name.as_ref();
            opening(
                xml,
                row.span.start,
                row.tag_end,
                (dest + 1).to_string(),
                &mut out,
            )?;
            if row.empty {
                if cells.is_empty() {
                    continue;
                }
                out.truncate(out.len() - 2);
                out.push(b'>');
            } else {
                pos = row.tag_end;
                close = row.close_start;
                for cell in row
                    .cells
                    .iter()
                    .take_while(|c| c.address.column().get() < start_col)
                {
                    pos = cell.span.end;
                }
                out.extend_from_slice(&xml[row.tag_end..pos]);
            }
        } else {
            name = data.tag.name.strip_suffix("sheetData").unwrap_or_default();
            let qname = format!("{name}row");
            out.extend_from_slice(format!(r#"<{qname} r="{}">"#, dest + 1).as_bytes());
            for cell in cells {
                moved(xml, sheet, cell, dest, &mut out)?;
            }
            codec::write_close(&mut out, &qname);
            continue;
        }
        for cell in cells {
            moved(xml, sheet, cell, dest, &mut out)?;
        }
        if let Some(row) = shell.filter(|r| !r.empty) {
            for c in &row.cells {
                if c.address.column().get() >= start_col && c.address.column().get() < end_col {
                    out.extend_from_slice(&xml[pos..c.span.start]);
                    pos = c.span.end;
                }
            }
            if let Some(c) = row
                .cells
                .iter()
                .find(|c| c.address.column().get() >= end_col)
            {
                out.extend_from_slice(&xml[pos..c.span.start]);
                opening(xml, c.span.start, c.tag_end, c.address.a1(), &mut out)?;
                pos = c.tag_end;
            }
        }
        out.extend_from_slice(&xml[pos..close]);
        codec::write_close(&mut out, name);
    }
    out.extend_from_slice(&xml[cursor..]);
    Ok(out)
}

fn opening(xml: &[u8], start: usize, end: usize, value: String, out: &mut Vec<u8>) -> Result<()> {
    let tag = &xml[start..end];
    let span = attribute(tag, b"r")?;
    out.extend_from_slice(&tag[..span.start]);
    if span.is_empty() {
        out.extend_from_slice(b" r=\"");
    }
    out.extend_from_slice(value.as_bytes());
    if span.is_empty() {
        out.push(b'"');
    }
    out.extend_from_slice(&tag[span.end..]);
    Ok(())
}

fn moved(
    xml: &[u8],
    sheet: &Worksheet,
    cell: &CellSlot,
    dest: u32,
    out: &mut Vec<u8>,
) -> Result<()> {
    if cell.mce_payload {
        return Err(refused("a cell uses alternate content"));
    }
    let from = cell.address;
    let to = Address::at(dest, from.column().get())?;
    opening(xml, cell.span.start, cell.tag_end, to.a1(), out)?;
    let mut pos = cell.tag_end;
    let stored = sheet.cell(from)?;
    if let crate::cell::View::Stored(Cell::Formula(f)) = stored {
        let mut found = false;
        for span in cell.primary.as_slice() {
            let bytes = &xml[span.start..span.end];
            let mut reader = quick_xml::Reader::from_reader(bytes);
            if let Event::Start(tag) = reader.read_event().map_err(crate::error::malformed)?
                && tag.local_name().as_ref() == b"f"
            {
                let translated =
                    crate::raw::formula::translate(f.text(), from.row().get(), 0, dest, 0);
                out.extend_from_slice(&xml[pos..span.start + reader.buffer_position() as usize]);
                out.extend_from_slice(escape_xml(&translated).as_bytes());
                pos = span.start
                    + memchr::memrchr(b'<', bytes).ok_or_else(|| refused("missing formula end"))?;
                found = true;
            }
        }
        if !found {
            return Err(refused("cannot translate the stored formula"));
        }
    }
    let date = match stored {
        crate::cell::View::Stored(Cell::Value(value)) => Some(value),
        crate::cell::View::Stored(Cell::Formula(f)) => f.cached().map(crate::formula::Cache::value),
        _ => None,
    };
    if let Some(crate::Value::Date(value)) = date
        && let std::borrow::Cow::Owned(normal) = value.excel_text().map_err(|_| {
            refused("the moved date must be a valid local or UTC time without a numeric offset")
        })?
    {
        let span = cell
            .primary
            .as_slice()
            .last()
            .ok_or_else(|| refused("missing date value"))?;
        let bytes = &xml[span.start..span.end];
        let mut reader = quick_xml::Reader::from_reader(bytes);
        if !matches!(reader.read_event(), Ok(Event::Start(tag)) if tag.local_name().as_ref() == b"v")
            || span.start < pos
        {
            return Err(refused("unexpected date markup"));
        }
        out.extend_from_slice(&xml[pos..span.start + reader.buffer_position() as usize]);
        out.extend_from_slice(normal.as_bytes());
        pos =
            span.start + memchr::memrchr(b'<', bytes).ok_or_else(|| refused("missing date end"))?;
    }
    out.extend_from_slice(&xml[pos..cell.span.end]);
    Ok(())
}
