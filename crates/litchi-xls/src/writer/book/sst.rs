//! Shared strings in the workbook globals.

use super::{MAX_RECORD, Records, Writer, u16_of};
use crate::shared_string_index::{BucketBuilder, EXT_SST_RECORD_TYPE, SST_RECORD_TYPE};

impl Writer<'_> {
    /// SST with CONTINUE records split at string or character boundaries,
    /// then EXTSST.
    pub(super) fn sst_records(&self, records: &mut Records) {
        let mut kind = SST_RECORD_TYPE;
        let mut flush = |records: &mut Records, current: &mut Vec<u8>| {
            records.push(kind, current);
            current.clear();
            kind = 0x003c;
        };
        let mut current = Vec::new();
        current.extend_from_slice(&self.sst_total.to_le_bytes());
        let unique = u32::try_from(self.sst.len()).unwrap_or(0);
        current.extend_from_slice(&unique.to_le_bytes());
        // The optional index cannot represent a stride larger than u16.
        let mut buckets = BucketBuilder::new(unique);
        for (index, text) in self.sst.iter().enumerate() {
            let units: Vec<u16> = text.text.encode_utf16().collect();
            let wide = units.iter().any(|unit| *unit > 0xFF);
            let runs: Vec<(u16, u16)> = text
                .runs
                .iter()
                .filter(|run| (run.start as usize) < units.len())
                .map(|run| {
                    let font = self.font_index.get(run.font as usize).copied().unwrap_or(0);
                    (u16::try_from(run.start).unwrap_or(0), font)
                })
                .collect();
            let mut header = Vec::new();
            header.extend_from_slice(&u16_of(units.len()).to_le_bytes());
            let mut flags = u8::from(wide);
            if !runs.is_empty() {
                flags |= 0x08;
            }
            header.push(flags);
            if !runs.is_empty() {
                header.extend_from_slice(&u16_of(runs.len()).to_le_bytes());
            }
            // A string header never splits across records.
            if current.len() + header.len() + 1 > MAX_RECORD {
                flush(records, &mut current);
            }
            if let Ok(builder) = &mut buckets
                && index == builder.next()
            {
                let offset = u16_of(current.len() + 4);
                if let Err(error) = builder.push(records.data.len() + usize::from(offset), offset) {
                    buckets = Err(error);
                }
            }
            current.extend_from_slice(&header);
            let width = if wide { 2 } else { 1 };
            let mut remaining: &[u16] = &units;
            while !remaining.is_empty() {
                let room = (MAX_RECORD - current.len()) / width;
                if room == 0 {
                    flush(records, &mut current);
                    current.push(u8::from(wide));
                    continue;
                }
                let (now, later) = remaining.split_at(room.min(remaining.len()));
                for unit in now {
                    if wide {
                        current.extend_from_slice(&unit.to_le_bytes());
                    } else {
                        current.push(u8::try_from(*unit).unwrap_or(b'?'));
                    }
                }
                remaining = later;
            }
            for (start, font) in runs {
                if current.len() + 4 > MAX_RECORD {
                    flush(records, &mut current);
                }
                current.extend_from_slice(&start.to_le_bytes());
                current.extend_from_slice(&font.to_le_bytes());
            }
        }
        flush(records, &mut current);
        if let Ok(index) = buckets.and_then(BucketBuilder::finish) {
            records.push(EXT_SST_RECORD_TYPE, &index.to_payload());
        }
    }
}
