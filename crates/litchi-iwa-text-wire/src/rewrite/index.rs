//! Planning and writing the ordered attribute tables in a text storage.

use super::{
    EntryKind, Offsets, Range, RawFieldPolicy, RawFields, RewriteLimits, RewriteResult,
    TABLE_ENTRY_FIELD, TablePlan, TablePolicy, checked_add, encoded_length_delimited_len,
    inspect_index_entry, invalid, rewritten_varint_message_len, write_length_delimited_header,
    write_varint_message,
};

#[derive(Debug, Clone, Copy)]
struct Normalization {
    keep_from_ordinal: usize,
    force_zero_ordinal: Option<usize>,
    insert_sentinel: bool,
}

pub(super) fn plan_index_table(
    table: &[u8],
    policy: TablePolicy,
    range: &Range<usize>,
    replacement_units: usize,
    limits: RewriteLimits,
    offsets: Offsets<'_>,
) -> RewriteResult<TablePlan> {
    let kind = policy
        .entry_kind()
        .ok_or_else(|| invalid("index table has no entry kind"))?;
    let normalization_option = if policy == TablePolicy::NormalizeObject {
        find_normalization(
            table,
            kind,
            range,
            replacement_units,
            policy.retain_start(),
            limits,
            offsets,
        )?
    } else {
        Some(Normalization {
            keep_from_ordinal: 0,
            force_zero_ordinal: None,
            insert_sentinel: false,
        })
    };
    let Some(normalization) = normalization_option else {
        return Ok(TablePlan {
            keep: false,
            changed: true,
            output_len: 0,
            generated_entries: 0,
        });
    };
    let mut output_len = 0usize;
    let mut retained_entries = 0usize;
    let mut source_entries = 0usize;
    let mut unknown_table_fields = 0usize;
    let mut changed = normalization.keep_from_ordinal != 0 || normalization.insert_sentinel;
    let mut previous_adjusted = None;
    let mut ordinal = 0usize;
    let mut offsets = offsets;
    let mut fields = RawFields::new(table, limits)?;
    while let Some(field) = fields.next()? {
        if field.number() != TABLE_ENTRY_FIELD {
            output_len = checked_add(output_len, field.raw().len(), "table unknown fields")?;
            unknown_table_fields =
                checked_add(unknown_table_fields, 1, "unknown table field count")?;
            continue;
        }
        source_entries = checked_add(source_entries, 1, "source table entries")?;
        let entry = field.canonical_payload(2, "TSWP table entry")?;
        let inspected = inspect_index_entry(entry, kind, limits)?;
        let adjusted = offsets.adjust(
            inspected.index,
            range,
            replacement_units,
            policy.retain_start(),
            &table[field.end()..],
            limits,
        )?;
        let deduplicated = adjusted.is_some_and(|value| previous_adjusted == Some(value));
        if let Some(value) = adjusted
            && !deduplicated
        {
            previous_adjusted = Some(value);
        }
        let include =
            adjusted.is_some() && !deduplicated && ordinal >= normalization.keep_from_ordinal;
        if include {
            if normalization.insert_sentinel && ordinal == normalization.keep_from_ordinal {
                output_len = checked_add(output_len, 4, "normalized sentinel entry")?;
                retained_entries = checked_add(retained_entries, 1, "retained sentinel")?;
            }
            let adjusted_index =
                adjusted.ok_or_else(|| invalid("included index entry was dropped"))?;
            let final_index = if normalization.force_zero_ordinal == Some(ordinal) {
                0
            } else {
                adjusted_index
            };
            let encoded_entry_len = if final_index == inspected.index {
                field.raw().len()
            } else {
                let payload_len = rewritten_varint_message_len(
                    entry.len(),
                    inspected.index_field,
                    u64::from(final_index),
                )?;
                encoded_length_delimited_len(TABLE_ENTRY_FIELD, payload_len)?
            };
            output_len = checked_add(output_len, encoded_entry_len, "rewritten table entry")?;
            retained_entries = checked_add(retained_entries, 1, "retained table entries")?;
            changed |= final_index != inspected.index;
        } else {
            changed = true;
        }
        ordinal = checked_add(ordinal, 1, "table entry ordinal")?;
    }
    let removed_final_known_entry =
        source_entries != 0 && retained_entries == 0 && unknown_table_fields == 0;
    let keep = !(policy == TablePolicy::DropEmptyObject && removed_final_known_entry);
    if !keep {
        changed = true;
        output_len = 0;
    }
    Ok(TablePlan {
        keep,
        changed,
        output_len,
        generated_entries: usize::from(normalization.insert_sentinel && keep),
    })
}

fn find_normalization(
    table: &[u8],
    kind: EntryKind,
    range: &Range<usize>,
    replacement_units: usize,
    retain_start: bool,
    limits: RewriteLimits,
    offsets: Offsets<'_>,
) -> RewriteResult<Option<Normalization>> {
    let mut previous_adjusted = None;
    let mut previous_retained_ordinal = None;
    let mut ordinal = 0usize;
    let mut offsets = offsets;
    let mut fields = RawFields::new(table, limits)?;
    while let Some(field) = fields.next()? {
        if field.number() != TABLE_ENTRY_FIELD {
            continue;
        }
        let entry = inspect_index_entry(
            field.canonical_payload(2, "TSWP table entry")?,
            kind,
            limits,
        )?;
        let adjusted = offsets.adjust(
            entry.index,
            range,
            replacement_units,
            retain_start,
            &[],
            limits,
        )?;
        let retained = adjusted.is_some_and(|value| previous_adjusted != Some(value));
        if retained {
            let adjusted_index =
                adjusted.ok_or_else(|| invalid("retained normalization entry missing"))?;
            if entry.object.is_some() {
                return Ok(Some(match previous_retained_ordinal {
                    Some(previous) => Normalization {
                        keep_from_ordinal: previous,
                        force_zero_ordinal: Some(previous),
                        insert_sentinel: false,
                    },
                    None => Normalization {
                        keep_from_ordinal: ordinal,
                        force_zero_ordinal: None,
                        insert_sentinel: adjusted_index != 0,
                    },
                }));
            }
            previous_adjusted = Some(adjusted_index);
            previous_retained_ordinal = Some(ordinal);
        }
        ordinal = checked_add(ordinal, 1, "normalization entry ordinal")?;
    }
    Ok(None)
}

pub(super) fn write_index_table(
    output: &mut Vec<u8>,
    table: &[u8],
    policy: TablePolicy,
    range: &Range<usize>,
    replacement_units: usize,
    limits: RewriteLimits,
    offsets: Offsets<'_>,
) -> RewriteResult<()> {
    let kind = policy
        .entry_kind()
        .ok_or_else(|| invalid("index table has no entry kind"))?;
    let normalization = if policy == TablePolicy::NormalizeObject {
        find_normalization(
            table,
            kind,
            range,
            replacement_units,
            policy.retain_start(),
            limits,
            offsets,
        )?
        .ok_or_else(|| invalid("removed normalized table reached writer"))?
    } else {
        Normalization {
            keep_from_ordinal: 0,
            force_zero_ordinal: None,
            insert_sentinel: false,
        }
    };
    let mut previous_adjusted = None;
    let mut ordinal = 0usize;
    let mut offsets = offsets;
    let mut fields = RawFields::new(table, limits)?;
    while let Some(field) = fields.next()? {
        if field.number() != TABLE_ENTRY_FIELD {
            output.extend_from_slice(field.raw());
            continue;
        }
        let entry = field.canonical_payload(2, "TSWP table entry")?;
        let inspected = inspect_index_entry(entry, kind, limits)?;
        let adjusted = offsets.adjust(
            inspected.index,
            range,
            replacement_units,
            policy.retain_start(),
            &table[field.end()..],
            limits,
        )?;
        let deduplicated = adjusted.is_some_and(|value| previous_adjusted == Some(value));
        if let Some(value) = adjusted
            && !deduplicated
        {
            previous_adjusted = Some(value);
        }
        if adjusted.is_some() && !deduplicated && ordinal >= normalization.keep_from_ordinal {
            if normalization.insert_sentinel && ordinal == normalization.keep_from_ordinal {
                output.extend_from_slice(&[0x0a, 0x02, 0x08, 0x00]);
            }
            let adjusted_index =
                adjusted.ok_or_else(|| invalid("included index entry was dropped"))?;
            let final_index = if normalization.force_zero_ordinal == Some(ordinal) {
                0
            } else {
                adjusted_index
            };
            if final_index == inspected.index {
                output.extend_from_slice(field.raw());
            } else {
                let payload_len = rewritten_varint_message_len(
                    entry.len(),
                    inspected.index_field,
                    u64::from(final_index),
                )?;
                write_length_delimited_header(output, TABLE_ENTRY_FIELD, payload_len)?;
                write_varint_message(output, entry, inspected.index_field, u64::from(final_index))?;
            }
        }
        ordinal = checked_add(ordinal, 1, "table entry ordinal")?;
    }
    Ok(())
}
