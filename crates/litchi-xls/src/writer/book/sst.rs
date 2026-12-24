//! Shared strings in the workbook globals.

use super::{MAX_RECORD, Records, Writer, u16_of};

impl Writer<'_> {
    /// SST with CONTINUE records split at string or character boundaries,
    /// then EXTSST.
    pub(super) fn sst_records(&self, records: &mut Records) {
        let mut chunks: Vec<Vec<u8>> = vec![Vec::new()];
        let mut current = Vec::new();
        current.extend_from_slice(&self.sst_total.to_le_bytes());
        current.extend_from_slice(&u32::try_from(self.sst.len()).unwrap_or(0).to_le_bytes());
        let mut buckets = 0usize;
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
                if let Some(last) = chunks.last_mut() {
                    last.extend_from_slice(&current);
                }
                current = Vec::new();
                chunks.push(Vec::new());
            }
            if index % 8 == 0 {
                buckets += 1;
            }
            current.extend_from_slice(&header);
            let width = if wide { 2 } else { 1 };
            let mut remaining: &[u16] = &units;
            while !remaining.is_empty() {
                let room = (MAX_RECORD - current.len()) / width;
                if room == 0 {
                    if let Some(last) = chunks.last_mut() {
                        last.extend_from_slice(&current);
                    }
                    current = vec![u8::from(wide)];
                    chunks.push(Vec::new());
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
                    if let Some(last) = chunks.last_mut() {
                        last.extend_from_slice(&current);
                    }
                    current = Vec::new();
                    chunks.push(Vec::new());
                }
                current.extend_from_slice(&start.to_le_bytes());
                current.extend_from_slice(&font.to_le_bytes());
            }
        }
        if let Some(last) = chunks.last_mut() {
            last.extend_from_slice(&current);
        }
        for (index, chunk) in chunks.iter().enumerate() {
            records.header(if index == 0 { 0x00FC } else { 0x003C }, chunk.len());
            records.data.extend_from_slice(chunk);
        }
        let mut payload = Vec::new();
        payload.extend_from_slice(&8_u16.to_le_bytes());
        payload.resize(2 + buckets * 8, 0);
        records.push(0x00FF, &payload);
    }
}
