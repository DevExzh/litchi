//! Planning and writing the ordered attribute tables in a text storage.

use super::{
    BorrowedIndexEntry, EntryKind, Offsets, Range, RawField, RawFieldPolicy, RawFields,
    RewriteLimits, RewriteResult, TABLE_ENTRY_FIELD, TablePlan, TablePolicy, checked_add,
    encoded_length_delimited_len, inspect_index_entry, invalid, rewritten_varint_message_len,
    write_length_delimited_header, write_varint_message,
};

struct Entries<'a> {
    table: &'a [u8],
    fields: RawFields<'a>,
    kind: EntryKind,
    retain_start: bool,
    range: &'a Range<usize>,
    units: usize,
    limits: RewriteLimits,
    offsets: Offsets<'a>,
    previous: Option<u32>,
    ordinal: usize,
}

enum Entry<'a> {
    Unknown(&'a [u8]),
    Removed,
    Kept(RawField<'a>, BorrowedIndexEntry<'a>, u32),
}

impl<'a> Entries<'a> {
    /// All passes observe the same adjusted positions and duplicates.
    #[inline(never)]
    fn next(&mut self) -> RewriteResult<Option<Entry<'a>>> {
        let Some(field) = self.fields.next()? else {
            return Ok(None);
        };
        if field.number() != TABLE_ENTRY_FIELD {
            return Ok(Some(Entry::Unknown(field.raw())));
        }
        self.ordinal += 1;
        let entry = inspect_index_entry(
            field.canonical_payload(2, "TSWP table entry")?,
            self.kind,
            self.limits,
        )?;
        let adjusted = self.offsets.adjust(
            entry.index,
            self.range,
            self.units,
            self.retain_start,
            &self.table[field.end()..],
            self.limits,
        )?;
        if let Some(index) = adjusted
            && self.previous != Some(index)
        {
            self.previous = Some(index);
            return Ok(Some(Entry::Kept(field, entry, index)));
        }
        Ok(Some(Entry::Removed))
    }

    /// A ranged object table begins with its first object, optionally
    /// preceded by a single empty entry at zero.
    fn normalization(&mut self) -> RewriteResult<Option<Normalization>> {
        let mut previous = None;
        while let Some(entry) = self.next()? {
            if let Entry::Kept(_, item, index) = entry {
                if item.object.is_some() {
                    return Ok(Some(Normalization {
                        first: previous.unwrap_or(self.ordinal),
                        force_zero: previous.is_some(),
                        sentinel: previous.is_none() && index != 0,
                    }));
                }
                previous = Some(self.ordinal);
            }
        }
        Ok(None)
    }
}

#[derive(Default)]
struct Normalization {
    first: usize,
    force_zero: bool,
    sentinel: bool,
}

/// Measure and emit using the same field walk. The planner borrows the
/// input only, and execution writes into its pre-sized buffer.
#[inline(never)]
pub(super) fn index_table(
    table: &[u8],
    policy: TablePolicy,
    range: &Range<usize>,
    units: usize,
    limits: RewriteLimits,
    offsets: Offsets<'_>,
    mut output: Option<&mut Vec<u8>>,
) -> RewriteResult<TablePlan> {
    let entries = || -> RewriteResult<Entries<'_>> {
        Ok(Entries {
            table,
            fields: RawFields::new(table, limits)?,
            kind: policy
                .entry_kind()
                .ok_or_else(|| invalid("index table has no entry kind"))?,
            retain_start: policy.retain_start(),
            range,
            units,
            limits,
            offsets,
            previous: None,
            ordinal: 0,
        })
    };
    let normalization = if policy == TablePolicy::NormalizeObject {
        let Some(normalization) = entries()?.normalization()? else {
            return Ok(TablePlan {
                keep: false,
                changed: true,
                output_len: 0,
                generated_entries: 0,
            });
        };
        normalization
    } else {
        Normalization::default()
    };
    let mut entries = entries()?;
    let mut output_len = 0;
    let mut changed = normalization.sentinel;
    while let Some(entry) = entries.next()? {
        let length = match entry {
            Entry::Unknown(bytes) => {
                if let Some(out) = &mut output {
                    out.extend_from_slice(bytes);
                }
                bytes.len()
            },
            Entry::Kept(field, inspected, mut index) if entries.ordinal >= normalization.first => {
                if entries.ordinal == normalization.first {
                    if normalization.sentinel {
                        output_len = checked_add(output_len, 4, "normalized sentinel entry")?;
                        if let Some(out) = &mut output {
                            out.extend_from_slice(&[0x0a, 0x02, 0x08, 0x00]);
                        }
                    }
                    if normalization.force_zero {
                        index = 0;
                    }
                }
                if index == inspected.index {
                    if let Some(out) = &mut output {
                        out.extend_from_slice(field.raw());
                    }
                    field.raw().len()
                } else {
                    changed = true;
                    let payload = field.payload();
                    let size = rewritten_varint_message_len(
                        payload.len(),
                        inspected.index_field,
                        u64::from(index),
                    )?;
                    if let Some(out) = &mut output {
                        write_length_delimited_header(out, TABLE_ENTRY_FIELD, size)?;
                        write_varint_message(
                            out,
                            payload,
                            inspected.index_field,
                            u64::from(index),
                        )?;
                    }
                    encoded_length_delimited_len(TABLE_ENTRY_FIELD, size)?
                }
            },
            _ => {
                changed = true;
                continue;
            },
        };
        output_len = checked_add(output_len, length, "rewritten table entry")?;
    }
    let keep = !(policy == TablePolicy::DropEmptyObject && entries.ordinal != 0 && output_len == 0);
    Ok(TablePlan {
        keep,
        changed,
        output_len,
        generated_entries: usize::from(normalization.sentinel),
    })
}
