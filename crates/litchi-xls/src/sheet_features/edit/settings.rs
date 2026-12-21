//! Resolve BIFF8 settings against the staged stream before changing any bytes.

use super::{Edit, Error, Globals, RefusalKind, Result, refused, stream, u16_at};
use stream::{CONTINUE, CONTINUE_FRT12, Raw};

const DATE1904: u16 = 0x0022;

pub(super) fn unsupported(reason: &'static str) -> Error {
    refused(RefusalKind::UnsupportedContent, reason)
}

pub(super) fn continued(records: &[Raw], index: usize) -> bool {
    records
        .get(index + 1)
        .is_some_and(|r| matches!(r.kind, CONTINUE | 0x0812 | 0x0875 | CONTINUE_FRT12))
}

pub(super) fn unique(records: &[Raw], kind: u16) -> Result<Option<Raw>> {
    let mut found = None;
    for (i, record) in records.iter().enumerate().filter(|(_, r)| r.kind == kind) {
        if found.is_some() || continued(records, i) {
            return Err(unsupported("duplicate or continued BIFF8 setting"));
        }
        found = Some(*record);
    }
    Ok(found)
}

pub(super) fn globals(bytes: &[u8]) -> Result<Globals> {
    let globals = Globals::parse(bytes)?;
    let bof = globals.records[0].payload(bytes);
    if bof.len() != 16 || u16_at(bof, 0) != 0x0600 || u16_at(bof, 2) != 5 {
        return Err(unsupported("settings require BIFF8 workbook globals"));
    }
    Ok(globals)
}

impl Edit {
    /// Set the current worksheet window's zoom percentage and column direction.
    /// Omitted settings retain their values.
    ///
    /// # Errors
    ///
    /// Refuses a zoom outside 10 through 400, a missing or ambiguous window,
    /// or malformed or misplaced scale records.
    pub fn set_sheet_view(
        &mut self,
        sheet: usize,
        zoom: Option<u16>,
        right_to_left: Option<bool>,
    ) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let (_, layout) = self.sheet(sheet)?;
        let window = unique(&layout.records, stream::WINDOW2)?
            .filter(|w| matches!(w.payload(&self.stream).len(), 10 | 18))
            .ok_or_else(|| unsupported("expected a BIFF8 worksheet window"))?;
        let at = window.start + 4;
        if let Some(percent) = zoom {
            if !(10..=400).contains(&percent) {
                return Err(refused(
                    RefusalKind::InvalidValue,
                    "worksheet zoom must be 10 through 400",
                ));
            }
            // [MS-XLS] 2.1.7.20.4 puts Scl after Window2 and optional PLV,
            // ahead of Pane and Selection. Its ratio is the current scale
            // ([MS-XLS] 2.4.247), independent of the inactive view's zoom.
            let scale = crate::view::SCL_RECORD_TYPE;
            let mut start = window.end;
            if let Some(plv) = unique(&layout.records, 0x088b)?.filter(|r| r.start == start) {
                start = plv.end;
            }
            let old = unique(&layout.records, scale)?;
            if old.is_some_and(|r| r.start != start || r.payload(&self.stream).len() != 4) {
                return Err(unsupported("invalid worksheet scale record"));
            }
            // Window2 holds the other modes' zooms ([MS-XLS] 2.4.346).
            // Scl overrides the current mode without changing those fields.
            let stored = window.payload(&self.stream);
            let field = if u16_at(stored, 0) & 0x0800 != 0 {
                10
            } else {
                12
            };
            let default = stored.len() == 10 || matches!(u16_at(stored, field), 0 | 100);
            if old.is_some() || percent != 100 || !default {
                let mut ratio = [0, 0, 100, 0];
                ratio[..2].copy_from_slice(&percent.to_le_bytes());
                stream::splice(
                    &mut self.stream,
                    start,
                    old.map_or(start, |r| r.end),
                    &stream::record(scale, &ratio)?,
                )?;
            }
        }
        if let Some(rtl) = right_to_left {
            self.stream[at] = (self.stream[at] & !0x40) | (u8::from(rtl) << 6);
        }
        self.operations = next;
        Ok(())
    }

    /// Select the workbook's 1904 date system. Existing serial numbers are unchanged.
    ///
    /// # Errors
    ///
    /// Refuses malformed, continued or ambiguous Date1904 records and a switch
    /// to 1904 in a workbook that omits the record.
    pub fn set_date_1904(&mut self, enabled: bool) -> Result<()> {
        let next = self.next_operation()?;
        self.ensure_ready()?;
        let globals = globals(&self.stream)?;
        if let Some(record) = unique(&globals.records, DATE1904)? {
            let payload = record.payload(&self.stream);
            if payload.len() != 2 || u16_at(payload, 0) > 1 {
                return Err(unsupported("invalid BIFF8 Date1904 record"));
            }
            self.stream[record.start + 4] = u8::from(enabled);
        } else if enabled {
            return Err(unsupported("the workbook has no Date1904 record"));
        }
        self.operations = next;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn date_changes_only_one_byte_and_refuses_ambiguous_records() {
        let package = crate::Package::new().unwrap();
        let mut edit = package.edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let mut expected = edit.stream.clone();
        let records = globals(&expected).unwrap().records;
        let date = unique(&records, DATE1904).unwrap().unwrap();
        expected[date.start + 4] = 1;
        edit.set_date_1904(true).unwrap();
        assert_eq!(edit.stream, expected);
        for kind in [CONTINUE, CONTINUE_FRT12, DATE1904] {
            let mut edit = package.edit_sheet_features().unwrap();
            edit.ensure_ready().unwrap();
            edit.stream
                .splice(date.end..date.end, stream::record(kind, &[0, 0]).unwrap());
            let before = edit.stream.clone();
            assert!(matches!(edit.set_date_1904(true), Err(Error::Refused(_))));
            assert_eq!(edit.stream, before);
            assert_eq!(edit.operations, 0);
        }
    }
}
