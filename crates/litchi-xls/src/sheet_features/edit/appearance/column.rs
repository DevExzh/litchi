//! Default XFs and layout of a worksheet's ColInfo spans.

use super::{
    CellAppearance, Edit, FONT, Raw, Result, Sheet, Styles, globals, invalid, resolve, stream,
    u16_at, unique, unsupported,
};
use crate::cell_values::{STANDARD_WIDTH, default_column_width};
use crate::layout::COLINFO_RECORD_TYPE as COL;
use crate::worksheet::layout::DEF_COL_WIDTH_RECORD_TYPE as WIDTH;

/// A default number format and optional layout fields for one BIFF8 column.
#[derive(Clone, Debug, Default)]
#[non_exhaustive]
pub struct ColumnFormat {
    /// Zero-based column.
    pub column: u8,
    /// Excel number format code.
    pub code: String,
    /// Width in 1/256 character.
    pub width: Option<u16>,
    /// Whether Excel should treat the width as fitted.
    pub best_fit: Option<bool>,
    /// Whether the column is hidden.
    pub hidden: Option<bool>,
    /// Outline depth, 0 through 7.
    pub level: Option<u8>,
    /// Whether this column is a collapsed summary.
    pub collapsed: Option<bool>,
}

fn emit(out: &mut Vec<u8>, source: &[u8], first: u16, last: u16) {
    out.extend_from_slice(&COL.to_le_bytes());
    out.extend_from_slice(&(source.len() as u16).to_le_bytes());
    out.extend_from_slice(&first.to_le_bytes());
    out.extend_from_slice(&last.to_le_bytes());
    out.extend_from_slice(&source[4..]);
}

impl Edit {
    /// Set the default number format of an XLS column. Stored cells keep their XFs.
    ///
    /// # Errors
    ///
    /// Refuses invalid codes, protected or ambiguous layouts, and inconsistent
    /// or full formatting tables.
    pub fn set_column_number_format(&mut self, sheet: usize, column: u8, code: &str) -> Result<()> {
        self.set_column_formats(
            sheet,
            &[ColumnFormat {
                column,
                code: code.to_owned(),
                ..Default::default()
            }],
        )
    }

    /// Format columns together without rewriting the cell table.
    ///
    /// # Errors
    ///
    /// Refuses duplicate columns, invalid formats, protected or ambiguous
    /// worksheets and inconsistent formatting tables.
    pub fn set_column_formats(&mut self, sheet: usize, changes: &[ColumnFormat]) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let bytes = &self.stream;
        let global = globals(bytes)?;
        let layout = Sheet::parse(bytes, global.worksheet(sheet)?)?;
        super::super::merges::editable(bytes, &global, &layout)?;
        let records = &layout.records;
        let def = unique(records, WIDTH)?
            .filter(|r| r.payload(bytes).len() == 2)
            .ok_or_else(|| unsupported("missing default column width"))?;
        let first_u16 = |record: Raw| Some(record.payload(bytes)).filter(|p| p.len() >= 2);
        let standard = unique(records, STANDARD_WIDTH)?
            .and_then(first_u16)
            .map(|payload| u16_at(payload, 0));
        let font = global.records.iter().find(|r| r.kind == FONT);
        let font_height = font
            .and_then(|record| first_u16(*record))
            .map_or(200, |payload| u16_at(payload, 0));
        // A new record must not resize a column that has none.
        let width = default_column_width(u16_at(def.payload(bytes), 0), standard, font_height);
        let mut default = [0u8; 12];
        default[4..6].copy_from_slice(&width.to_le_bytes());
        default[6] = 15;
        let mut selected = [None; 256];
        for change in changes {
            if selected[usize::from(change.column)]
                .replace(change)
                .is_some()
                || !crate::NumberFormat::is_valid_code(&change.code)
                || change.width.is_some_and(|w| w > 255 * 256)
                || change.level.is_some_and(|l| l > 7)
            {
                return Err(invalid("invalid or repeated column format"));
            }
        }

        let mut styles = Styles::read(bytes, &global)?;
        let mut output = Vec::new();
        let mut end = def.end;
        let mut pos = 0;
        let mut outline = false;
        // Treat gaps as implicit defaults. Column 256 is the BIFF default
        // formatting sentinel and is never a target.
        for r in records
            .iter()
            .filter(|r| r.kind == COL)
            .chain([&records[layout.eof()]])
        {
            let p = r.payload(bytes);
            let (first, last) = if r.kind == COL {
                let bounds = (u16_at(p, 0), u16_at(p, 2));
                if !matches!(p.len(), 11 | 12)
                    || r.start != end
                    || r.start >= records[layout.dimensions].start
                    || bounds.0 < pos
                    || bounds.1 < bounds.0
                    || bounds.1 > 256
                {
                    return Err(unsupported("ambiguous column layout"));
                }
                end = r.end;
                bounds
            } else {
                (257, 256)
            };
            for (stop, template, stored) in [(first, &default[..], false), (last + 1, p, true)] {
                let mut start = pos;
                while pos < stop {
                    let col = pos;
                    pos += 1;
                    let Some(Some(change)) = selected.get(usize::from(col)) else {
                        continue;
                    };
                    let old = u16_at(template, 6);
                    let xf = styles.column_xf(old, &change.code)?;
                    let width = change.width.unwrap_or(u16_at(template, 4));
                    let mut flags = u16_at(template, 8);
                    if change.width.is_some() {
                        flags |= 2;
                        if width != u16_at(template, 4) {
                            flags &= !4;
                        }
                    }
                    if let Some(level) = change.level {
                        outline |= (flags >> 8) & 7 != u16::from(level);
                        flags = (flags & !0x700) | (u16::from(level) << 8);
                    }
                    for (field, mask) in [
                        (change.best_fit, 4),
                        (change.hidden, 1),
                        (change.collapsed, 0x1000),
                    ] {
                        if let Some(on) = field {
                            flags = (flags & !mask) | if on { mask } else { 0 };
                        }
                    }
                    if xf == old && width == u16_at(template, 4) && flags == u16_at(template, 8) {
                        continue;
                    }
                    if stored && start < col {
                        emit(&mut output, template, start, col - 1);
                    }
                    let mut changed = [0u8; 12];
                    changed[4..6].copy_from_slice(&width.to_le_bytes());
                    changed[6..8].copy_from_slice(&xf.to_le_bytes());
                    changed[8..10].copy_from_slice(&flags.to_le_bytes());
                    changed[10..template.len()].copy_from_slice(&template[10..]);
                    emit(&mut output, &changed, col, col);
                    start = pos;
                }
                if stored && start < stop {
                    emit(&mut output, template, start, stop - 1);
                }
            }
        }
        if output == bytes[def.end..end] {
            return Ok(());
        }
        // Check dangling references before publishing new workbook resources.
        resolve(
            bytes,
            &global,
            &[],
            styles.formatting.extended_formats().len(),
            None,
            "",
        )?;
        let mut result = bytes.clone();
        stream::splice(&mut result, def.end, end, &output)?;
        if outline {
            let start = records[0].start;
            let stop = records[layout.eof()].end - (end - def.end) + output.len();
            let mut body = result[start..stop].to_vec();
            crate::cell_values::sync_guts(&mut body)?;
            stream::splice(&mut result, start, stop, &body)?;
        }
        styles.publish(&mut result, &global)?;
        self.stream = result;
        self.operations = next;
        Ok(())
    }
}

impl Styles {
    fn column_xf(&mut self, old: u16, code: &str) -> Result<u16> {
        if let Some(xf) = self.formatting.extended_format(old) {
            let id = xf.number_format_id();
            if self.formatting.number_format(id).map_or_else(
                || {
                    id == 0 && code.eq_ignore_ascii_case("General")
                        || litchi_sheet::number_format::builtin(id.into()) == Some(code)
                },
                |f| f.code() == code,
            ) {
                return Ok(old);
            }
        }
        let id = self.number_format(code)?;
        self.change(old, &CellAppearance::default(), Some(id))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_new_column_record_takes_the_standard_width() {
        let mut book = crate::Builder::new();
        let sheet = book.add_worksheet("Data").unwrap();
        book.write_number(sheet, 0, 0, 1.0).unwrap();
        let mut edit = book.build().unwrap().edit_sheet_features().unwrap();
        for (standard, width) in [(None, 2_340), (Some(5_120_u16), 5_120)] {
            if let Some(standard) = standard {
                let global = globals(&edit.stream).unwrap();
                let layout = Sheet::parse(&edit.stream, global.worksheet(0).unwrap()).unwrap();
                let at = layout.records[layout.eof()].start;
                let record = stream::record(STANDARD_WIDTH, &standard.to_le_bytes()).unwrap();
                stream::splice(&mut edit.stream, at, at, &record).unwrap();
            }
            let column = 7 + u8::from(standard.is_some());
            edit.set_column_number_format(0, column, "0.00").unwrap();
            let global = globals(&edit.stream).unwrap();
            let layout = Sheet::parse(&edit.stream, global.worksheet(0).unwrap()).unwrap();
            let stored = layout
                .records
                .iter()
                .filter(|r| r.kind == COL)
                .map(|r| r.payload(&edit.stream))
                .find(|p| u16_at(p, 0) == u16::from(column))
                .unwrap();
            assert_eq!(u16_at(stored, 4), width);
        }
    }
}
