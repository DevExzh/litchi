//! Edit the NUL-delimited operand without rebuilding a validation's settings.

use super::{Area, DV, DVAL, Edit, RefusalKind, Result, refused, stream};
use crate::data_validation::{operand_layout, parse_dv, parse_dval};

fn literal(choices: &[String]) -> Result<Vec<u8>> {
    let invalid = || {
        refused(
            RefusalKind::InvalidValue,
            "an explicit list requires nonempty items without control characters and at most 255 UTF-16 units including separators",
        )
    };
    if choices.is_empty() || choices.len() > 255 {
        return Err(invalid());
    }
    let mut units = Vec::new();
    for (i, item) in choices.iter().enumerate() {
        if i != 0 {
            units.push(0);
        }
        if item.is_empty() || item.len() > 765 || item.chars().any(char::is_control) {
            return Err(invalid());
        }
        units.extend(item.encode_utf16());
        if units.len() > 255 {
            return Err(invalid());
        }
    }
    let mut bytes = vec![0x17, u8::try_from(units.len()).map_err(|_| invalid())?, 1];
    for unit in units {
        bytes.extend(unit.to_le_bytes());
    }
    Ok(bytes)
}

impl Edit {
    /// Replace the items of a literal dropdown at exactly these ordered
    /// ranges. A comma or double quote inside an item stays part of the item.
    ///
    /// # Errors
    ///
    /// Rejects formula lists, ambiguous ranges, continued records, invalid
    /// items, and lists exceeding 255 UTF-16 units including separators.
    pub fn set_validation_choices(
        &mut self,
        sheet: usize,
        ranges: &[Area],
        choices: &[String],
    ) -> Result<()> {
        self.ensure_ready()?;
        let bytes = literal(choices)?;
        let (_, layout) = self.sheet(sheet)?;
        let invalid = || {
            refused(
                RefusalKind::UnsupportedContent,
                "expected an unambiguous inline list in one contiguous DVal block",
            )
        };
        let (header, rules) = Self::validation_records(&layout);
        let header = header.ok_or_else(invalid)?;
        let meta = parse_dval(layout.records[header].payload(&self.stream))?;
        if usize::from(meta.declared_rule_count()) != rules.len()
            || layout.tail().filter(|(_, r)| r.kind == DVAL).count() != 1
        {
            return Err(invalid());
        }
        let mut found = None;
        for (offset, slot) in rules.into_iter().enumerate() {
            if slot != header + 1 + offset
                || layout
                    .records
                    .get(slot + 1)
                    .is_some_and(|r| r.kind == stream::CONTINUE)
            {
                return Err(invalid());
            }
            let payload = layout.records[slot].payload(&self.stream);
            let rule = parse_dv(payload, None)?;
            let mut areas = rule.ranges().iter().map(|r| {
                Area::new(
                    r.first_row(),
                    r.first_column().into(),
                    r.last_row(),
                    r.last_column().into(),
                )
            });
            if areas.clone().eq(ranges.iter().copied()) {
                if found.is_some() {
                    return Err(invalid());
                }
                let items = rule.list_choices().ok_or_else(invalid)?;
                found = Some((slot, payload, items));
            } else if areas.any(|area| ranges.iter().any(|r| area.overlaps(*r))) {
                return Err(invalid());
            }
        }
        let (slot, payload, old) = found.ok_or_else(|| {
            refused(
                RefusalKind::NotFound,
                "the validation range list does not exist",
            )
        })?;
        let operations = self.next_operation()?;
        if old != choices {
            let ([operand, _], _) = operand_layout(payload)?;
            let size = u16::try_from(bytes.len()).map_err(|_| invalid())?;
            let mut body = payload[..operand.start].to_vec();
            body[operand.start - 4..operand.start - 2].copy_from_slice(&size.to_le_bytes());
            body.extend(bytes);
            body.extend_from_slice(&payload[operand.end..]);
            let update = stream::record(DV, &body)?;
            self.replace(&layout, slot, slot + 1, &update)?;
        }
        self.operations = operations;
        Ok(())
    }
}
