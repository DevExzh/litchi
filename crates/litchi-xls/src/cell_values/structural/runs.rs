//! Shared-string identities and phonetic bytes for rich cell edits.
use super::{CONTINUE, Error, Result, binary, publish_strings, raw_sst_entries};

/// A list of rich strings staged on distinct LabelSst fields. Keep the
/// existing private-slot path for single edits. A replay can insert many
/// cells with a shared temporary empty string in a single row-block edit.
pub(crate) fn write_run_strings(
    workbook: &mut Vec<u8>,
    count: usize,
    updates: Vec<(usize, String, Vec<crate::SharedStringFormatRun>)>,
    phonetic: bool,
) -> Result<()> {
    let mut changes = Vec::new();
    let mut private = None;
    let mut extension = None;
    if let [(field, _, _)] = updates.as_slice() {
        let slot = binary::read_u32_le_at(workbook, *field)? as usize;
        private = Some((slot, *field));
        if phonetic {
            extension = raw_sst_entries(workbook, false)?
                .get_mut(slot)
                .and_then(Option::take)
                .and_then(|e| e.extension);
        }
    }
    // A fresh sheet shares one empty slot between the new records. If
    // nothing else uses it, overwrite that suffix instead of leaving a
    // phantom reference in the SST counts.
    let mut retained = count;
    if updates.len() > 1
        && updates.iter().all(|(field, _, _)| {
            binary::read_u32_le_at(workbook, *field).is_ok_and(|n| n as usize + 1 == count)
        })
    {
        let uses = super::raw_records(workbook)?
            .iter()
            .filter(|r| {
                r.kind == super::LABEL_SST
                    && binary::read_u32_le_at(workbook, r.start + 10)
                        .is_ok_and(|n| n as usize + 1 == count)
            })
            .count();
        if uses == updates.len() {
            retained -= 1;
        }
    }
    let mut seen = std::collections::HashMap::new();
    let mut fresh = Vec::new();
    for (field, text, runs) in &updates {
        let next = retained + seen.len();
        let slot = *seen.entry((text, runs)).or_insert(next);
        fresh.push(slot == next);
        super::super::write_field(workbook, *field, &(slot as u32).to_le_bytes())?;
    }
    for ((_, text, formatting_runs), insert) in updates.into_iter().zip(fresh) {
        if insert {
            changes.push(super::super::ResourceChange::RichSharedString {
                text,
                formatting_runs,
                insert,
            });
        }
    }
    publish_strings(
        workbook,
        count,
        retained,
        changes.iter().collect(),
        private,
        extension.as_deref(),
        &mut [],
    )
}

pub(super) fn append_extension(records: &mut Vec<Vec<u8>>, extension: Option<&[u8]>) -> Result<()> {
    // ExtRst follows the runs and has no character compression flag.
    if let Some(mut ext) = extension {
        while !ext.is_empty() {
            let last = records
                .last_mut()
                .ok_or(Error::Internal("missing SST record"))?;
            let n = (8228 - last.len()).min(ext.len());
            if n == 0 {
                records.push(vec![CONTINUE as u8, 0, 0, 0]);
                continue;
            }
            last.extend_from_slice(&ext[..n]);
            let size = (last.len() - 4) as u16;
            last[2..4].copy_from_slice(&size.to_le_bytes());
            ext = &ext[n..];
        }
    }
    Ok(())
}
