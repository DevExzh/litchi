//! Default XF on a single column, preserving both neighboring spans.

use super::{
    CellAppearance, Edit, Result, Sheet, Styles, globals, invalid, resolve, stream, u16_at, unique,
    unsupported,
};
use crate::layout::COLINFO_RECORD_TYPE as COL;
use crate::worksheet::layout::DEF_COL_WIDTH_RECORD_TYPE as WIDTH;

impl Edit {
    /// Set the default number format of an XLS column. Stored cells keep their XFs.
    ///
    /// # Errors
    ///
    /// Refuses invalid codes, protected or ambiguous layouts, and inconsistent
    /// or full formatting tables.
    pub fn set_column_number_format(&mut self, sheet: usize, column: u8, code: &str) -> Result<()> {
        if !crate::NumberFormat::is_valid_code(code) {
            return Err(invalid("invalid BIFF8 number format code"));
        }
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let bytes = &self.stream;
        let global = globals(bytes)?;
        let layout = Sheet::parse(bytes, global.worksheet(sheet)?)?;
        super::super::merges::editable(bytes, &global, &layout)?;
        let records = &layout.records;
        let mut at = layout
            .find(WIDTH)
            .ok_or_else(|| unsupported("missing default column width"))?
            + 1;
        let mut previous = None;
        let col = u16::from(column);
        let mut old = None;
        for (i, r) in records.iter().enumerate().filter(|(_, r)| r.kind == COL) {
            let p = r.payload(bytes);
            let (first, last) = (u16_at(p, 0), u16_at(p, 2));
            if !matches!(p.len(), 11 | 12)
                || first > last
                || last > 256
                || previous.is_some_and(|v| v >= first)
                || i >= layout.dimensions
                || !matches!(records[i - 1].kind, WIDTH | COL)
            {
                return Err(unsupported("ambiguous column layout"));
            }
            previous = Some(last);
            if last < col {
                at = i + 1;
            } else if first <= col {
                old = Some(u16_at(p, 6));
            }
        }
        let mut styles = Styles::read(bytes, &global)?;
        let xf = old.unwrap_or(15);
        if let Some(format) = styles.formatting.extended_format(xf)
            && (styles
                .formatting
                .number_format(format.number_format_id())
                .is_some_and(|f| f.code() == code)
                || (format.number_format_id() == 0 && code.eq_ignore_ascii_case("General")))
        {
            return Ok(());
        }
        let number = styles.number_format(code)?;
        let new = styles.change(xf, &CellAppearance::default(), Some(number))?;
        if new == xf {
            return Ok(());
        }
        // New global XFs must not activate any dangling cell references.
        resolve(
            bytes,
            &global,
            &[],
            styles.formatting.extended_formats().len(),
            None,
            "",
        )?;
        let r = records[at];
        let replacement = if old.is_some() {
            crate::cell_values::split_column_format(r.bytes(bytes), col, new)?
        } else {
            let def = unique(records, WIDTH)?.ok_or_else(|| unsupported("missing column width"))?;
            let width = u16_at(def.payload(bytes), 0).saturating_mul(256);
            let mut payload = Vec::new();
            for word in [col, col, width, new, 0, 0] {
                payload.extend_from_slice(&word.to_le_bytes());
            }
            stream::record(COL, &payload)?
        };
        let mut output = bytes.clone();
        stream::splice(
            &mut output,
            r.start,
            if old.is_some() { r.end } else { r.start },
            &replacement,
        )?;
        styles.publish(&mut output, &global)?;
        self.stream = output;
        self.operations = next;
        Ok(())
    }
}
