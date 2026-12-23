//! Insert omitted protection and calculation records in one stream rebuild.

use super::{Result, stream, unsupported};
use crate::protection::{
    PASSWORD_TYPE, PROT4REV_TYPE, PROT4REVPASS_TYPE, PROTECT_TYPE, WINPROTECT_TYPE,
};
use crate::workbook_view::WINDOW1_RECORD_TYPE;
use stream::Globals;

#[derive(Default)]
pub(super) struct Plan {
    pub(super) words: Vec<(usize, u16)>,
    inserts: Vec<(usize, u16, u16)>,
}

impl Plan {
    pub(super) fn len(&self) -> usize {
        self.words.len() + self.inserts.len()
    }

    pub(super) fn insert(&mut self, at: usize, kind: u16, value: u16) {
        self.inserts.push((at, kind, value));
    }

    // [MS-XLS] 2.1.7.20.3 orders the protection block before Window1.
    // LibreOffice can omit any of the three leading words when clear.
    pub(super) fn protection(
        &mut self,
        globals: &Globals,
        structure: bool,
        windows: bool,
    ) -> Result<()> {
        let mut next = globals
            .records
            .iter()
            .find(|r| {
                matches!(
                    r.kind,
                    PROT4REV_TYPE | PROT4REVPASS_TYPE | WINDOW1_RECORD_TYPE
                )
            })
            .ok_or_else(|| unsupported("cannot locate the protection block before Window1"))?
            .start;
        let mut missing = Vec::new();
        for (kind, value) in [
            (PASSWORD_TYPE, false),
            (PROTECT_TYPE, structure),
            (WINPROTECT_TYPE, windows),
        ] {
            if let Some(i) = globals.first(kind) {
                let r = globals.records[i];
                if r.end > next {
                    return Err(unsupported("out-of-order BIFF8 protection records"));
                }
                next = r.start;
            } else {
                missing.push((next, kind, u16::from(value)));
            }
        }
        self.inserts.extend(missing.into_iter().rev());
        Ok(())
    }

    pub(super) fn apply(self, stream: &mut Vec<u8>) -> Result<()> {
        if self.inserts.is_empty() {
            Self::write_words(stream, self.words);
            return Ok(());
        }
        // Sheet edits are planned in physical order after the globals. Do
        // not splice the whole workbook once per missing CalcMode.
        let first = self.inserts[0].0;
        let globals = Globals::parse(stream)?;
        let offsets = stream::offset_patches(
            stream,
            &globals,
            first < globals.end(),
            &|at| at >= first,
            &|at| {
                let count = self.inserts.partition_point(|&(pos, _, _)| pos <= at);
                u32::try_from(at + count * 6).map_err(|_| {
                    crate::Error::InvalidData("XLS workbook offset exceeds 32 bits".into())
                })
            },
        )?;
        let mut rebuilt = Vec::new();
        rebuilt
            .try_reserve_exact(stream.len() + self.inserts.len() * 6)
            .map_err(|_| crate::Error::Allocation("inserting BIFF8 workbook settings"))?;
        Self::write_words(stream, self.words);
        for (at, value) in offsets {
            stream[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
        let mut start = 0;
        for (at, kind, value) in self.inserts {
            rebuilt.extend_from_slice(&stream[start..at]);
            rebuilt.extend_from_slice(&kind.to_le_bytes());
            rebuilt.extend_from_slice(&2u16.to_le_bytes());
            rebuilt.extend_from_slice(&value.to_le_bytes());
            start = at;
        }
        rebuilt.extend_from_slice(&stream[start..]);
        *stream = rebuilt;
        Ok(())
    }

    pub(super) fn write_words(bytes: &mut [u8], words: Vec<(usize, u16)>) {
        for (at, value) in words {
            bytes[at..at + 2].copy_from_slice(&value.to_le_bytes());
        }
    }
}
