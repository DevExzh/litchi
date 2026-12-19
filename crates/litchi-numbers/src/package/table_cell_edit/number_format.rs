//! Number assignments to literal Text cells and restoration of retained
//! Text settings. The active family changes with the value. The same
//! atomic edit must update the modern format list and the tile.

use litchi_iwa_protos::numbers_table_cell_storage_codec::{
    self as storage, TableDataListEntryAppend as Append, TableDataListEntryMutation as Mutation,
    TableDataListEntryRefCountEdit as Count, TableDataListEntryRemovalSpec as Removal,
};

use super::{
    Package, PreparedReplacement, binary_search_work,
    budget::{TransactionBudget, Usage},
    message_object_identifier, message_payload, require_exact_capacity, reserve_retained_vec,
    resolve::{MessageRoute, Target},
    tile, usize_u64,
};
use crate::{
    package::table_cells::{Error, LimitKind, Path},
    table::cells::{Change, Input},
};

// TSK.FormatStructArchive type 260 and the native automatic Number entry
// (type 256, automatic precision 253, minus sign, no grouping).
const TEXT: &[u8] = &[0x08, 0x84, 0x02];
const NUMBER: &[u8] = &[0x08, 0x80, 0x02, 0x10, 0xfd, 0x01, 0x20, 0, 0x28, 0];

#[derive(Clone, Copy)]
struct Entry {
    key: u32,
    count: u32,
}

#[derive(Default)]
struct Formats {
    text: Option<Entry>,
    number: Option<Entry>,
    last: u32,
    ambiguous: bool,
}

impl storage::StorageVisitor for Formats {
    fn visit_list_entry_record(
        &mut self,
        record: storage::TableDataListEntryRecord<'_>,
    ) -> Result<(), storage::DecodeError> {
        let entry = record.snapshot();
        self.ambiguous |=
            entry.key() <= self.last || entry.ref_count() == 0 || entry.format().is_none();
        self.last = entry.key();
        let (slot, payload) = match entry.format() {
            Some(TEXT) => (&mut self.text, TEXT),
            Some(NUMBER) => (&mut self.number, NUMBER),
            _ => return Ok(()),
        };
        // Both payloads fit a one-byte length. Besides that byte, only
        // three one-byte tags and the two varints may surround them.
        // Never retire an entry that also owns unknown fields.
        let expected = 4
            + tile::varint_len(u64::from(entry.key()))
            + tile::varint_len(u64::from(entry.ref_count()))
            + payload.len();
        self.ambiguous |= record.raw().len() != expected;
        self.ambiguous |= slot
            .replace(Entry {
                key: entry.key(),
                count: entry.ref_count(),
            })
            .is_some();
        Ok(())
    }
}

#[derive(Clone, Copy, Default)]
pub(super) enum Assignment {
    #[default]
    Keep,
    Number(u32),
    RestoreText,
}

pub(super) struct Plan {
    pub(super) replacement: Option<PreparedReplacement>,
    pub(super) assignments: Vec<Assignment>,
}

pub(super) fn release_assignments(
    assignments: Vec<Assignment>,
    budget: &mut TransactionBudget,
) -> Result<(), Error> {
    let elements = usize_u64(assignments.len());
    let bytes = usize_u64(size_of_val(assignments.as_slice()));
    drop(assignments);
    budget.release_retained(elements, bytes)
}

/// Inspect the saved format owner for changes between numbers and text.
/// A segmented, legacy-shared or noncanonical list keeps the ordinary
/// value-only write policy.
pub(super) fn prepare(
    source: &Package,
    target: &Target,
    changes: &[Change],
    budget: &mut TransactionBudget,
) -> Result<Option<Plan>, Error> {
    let path = target.path();
    let lists = &target.storage.lists;
    let Some(list) = lists.format.as_ref() else {
        return Ok(None);
    };
    if list.entries == 0
        || !list.segments.is_empty()
        || list.message == lists.format_pre_bnc.message
    {
        return Ok(None);
    }
    let payload = message_payload(source, list.message, path)?;
    let mut formats = Formats::default();
    let (options, mut envelope) = read_options(payload.len(), path)?;
    envelope.list_reads = 1;
    envelope.references = usize_u64(payload.len());
    let snapshot = budget.with_authorization(envelope, || {
        let (snapshot, report) =
            storage::decode_table_data_list_with_visitor(payload, options, &mut formats)
                .map_err(|_| Error::InvalidSource { path })?;
        Ok((
            snapshot,
            Usage {
                wire_bytes: usize_u64(report.source_bytes()),
                wire_fields: usize_u64(report.fields()),
                wire_work: usize_u64(report.work_bytes()),
                transaction_work: usize_u64(report.work_bytes()),
                references: usize_u64(report.references()),
                list_reads: 1,
                ..Usage::default()
            },
        ))
    })?;
    let Some(text) = formats.text else {
        return Ok(None);
    };
    if formats.ambiguous || snapshot.next_list_id() <= formats.last {
        return Ok(None);
    }
    let number = formats.number.unwrap_or(Entry {
        key: snapshot.next_list_id(),
        count: 0,
    });
    let mut scan = Census::new(text, number, changes, budget, path)?;
    // Inspect the touched strips first. An ordinary numeric clear or
    // string assignment rarely has a retained Text key. In that case
    // there is no reason to visit the rest of the workbook.
    scan.visit(source, target, true, budget)?;
    if (scan.additions == 0 && scan.restorations == 0)
        || !unique_owner(source, target, list.message, budget)?
    {
        release_assignments(scan.assignments, budget)?;
        return Ok(None);
    }
    scan.visit(source, target, false, budget)?;
    if scan.text_seen != text.count || scan.number_seen != number.count {
        return Err(Error::InvalidSource { path });
    }
    let updated = update_list(payload, list.entries, &scan, budget, path)?;
    Ok(Some(Plan {
        replacement: updated.map(|payload| PreparedReplacement {
            route: list.message,
            payload,
            references: None,
        }),
        assignments: scan.assignments,
    }))
}

fn unique_owner(
    source: &Package,
    target: &Target,
    route: MessageRoute,
    budget: &mut TransactionBudget,
) -> Result<bool, Error> {
    let id = message_object_identifier(source, route, target.path())?;
    let owner = target.storage.model;
    let maximum = budget.remaining()?.transaction_work;
    let envelope = Usage {
        transaction_work: maximum,
        ..Usage::default()
    };
    budget.with_authorization(envelope, || {
        let mut seen = false;
        let mut usage = Usage::default();
        for (component_index, component) in source.state.components.catalog().iter().enumerate() {
            for (object_index, object) in component.archive().objects.iter().enumerate() {
                for (message_index, message) in object.archive_info.message_infos.iter().enumerate()
                {
                    let refs = &message.object_references;
                    usage.transaction_work = usage
                        .transaction_work
                        .checked_add(1 + usize_u64(refs.len()))
                        .ok_or(Error::InvalidSource {
                            path: target.path(),
                        })?;
                    if usage.transaction_work > maximum {
                        return Err(Error::Limit {
                            kind: LimitKind::TransactionWork,
                            observed: usage.transaction_work,
                            maximum,
                            path: target.path(),
                        });
                    }
                    for &reference in refs {
                        if reference != id {
                            continue;
                        }
                        if seen
                            || component_index != owner.component_index
                            || object_index != owner.object_index
                            || message_index != owner.message_index
                        {
                            return Ok((false, usage));
                        }
                        seen = true;
                    }
                }
            }
        }
        Ok((seen, usage))
    })
}

struct Census<'a> {
    changes: &'a [Change],
    assignments: Vec<Assignment>,
    text: Entry,
    number: Entry,
    text_seen: u32,
    number_seen: u32,
    releases: u32,
    additions: u32,
    restorations: u32,
}

impl<'a> Census<'a> {
    fn new(
        text: Entry,
        number: Entry,
        changes: &'a [Change],
        budget: &mut TransactionBudget,
        path: Path,
    ) -> Result<Self, Error> {
        reserve_retained_vec::<Assignment>(budget, changes.len(), path)?;
        let mut assignments = Vec::new();
        assignments
            .try_reserve_exact(changes.len())
            .map_err(|_| Error::Allocation {
                kind: LimitKind::RetainedElements,
                amount: changes.len(),
            })?;
        require_exact_capacity(&assignments, changes.len(), path)?;
        assignments.resize(changes.len(), Assignment::Keep);
        Ok(Self {
            changes,
            assignments,
            text,
            number,
            text_seen: 0,
            number_seen: 0,
            releases: 0,
            additions: 0,
            restorations: 0,
        })
    }

    fn visit(
        &mut self,
        source: &Package,
        target: &Target,
        touched: bool,
        budget: &mut TransactionBudget,
    ) -> Result<(), Error> {
        let path = target.path();
        let size = target.storage.tile_size;
        let tile_count = target.storage.tiles.len();
        let search = binary_search_work(self.changes.len()) + 1;
        budget.reserve(Usage {
            transaction_work: usize_u64(
                tile_count
                    .checked_mul(search)
                    .ok_or(Error::InvalidSource { path })?,
            ),
            ..Usage::default()
        })?;
        for route in &target.storage.tiles {
            let index = self
                .changes
                .partition_point(|c| c.position().row() / size < route.tile_id);
            let has_changes = self
                .changes
                .get(index)
                .is_some_and(|c| c.position().row() / size == route.tile_id);
            if has_changes != touched {
                continue;
            }
            let payload = message_payload(source, route.message, path)?;
            let base = route
                .tile_id
                .checked_mul(size)
                .ok_or(Error::InvalidSource { path })?;
            let rows = target
                .native
                .rows
                .checked_sub(base)
                .ok_or(Error::InvalidSource { path })?
                .min(size);
            let (options, mut envelope) = read_options(payload.len(), path)?;
            // Each occupied v5 slot consumes at least twelve bytes. Include
            // one lookup in the sorted batch per potentially affected cell.
            let lookup = if touched { usize_u64(search) } else { 0 };
            let lookups = usize_u64(payload.len() / 12)
                .checked_mul(lookup)
                .ok_or(Error::InvalidSource { path })?;
            envelope.transaction_work = envelope
                .transaction_work
                .checked_add(lookups)
                .ok_or(Error::InvalidSource { path })?;
            envelope.tile_reads = 1;
            envelope.row_reads = u64::from(rows);
            budget.with_authorization(envelope, || {
                let mut occupied = 0u64;
                let report = tile::visit_cells(
                    payload,
                    target.native.columns,
                    rows as usize,
                    options,
                    |row, column, view| {
                        occupied += 1;
                        self.observe(base + row, column, view, touched)
                    },
                )
                .map_err(|error| super::map_tile_error(error, path))?;
                Ok((
                    (),
                    Usage {
                        wire_bytes: report.wire_bytes,
                        wire_fields: report.wire_fields,
                        wire_work: report.wire_work,
                        tile_reads: 1,
                        row_reads: report.rows_read,
                        transaction_work: report.wire_work
                            + report.cell_slots_scanned
                            + occupied * lookup,
                        ..Usage::default()
                    },
                ))
            })?;
        }
        Ok(())
    }

    fn observe(
        &mut self,
        row: u32,
        column: u32,
        cell: &crate::cell::wire::BncCellView<'_>,
        touched: bool,
    ) -> Result<(), tile::TileError> {
        use tile::TileError::InvalidSource;
        for key in cell.format_keys() {
            if key == self.text.key {
                self.text_seen = self.text_seen.checked_add(1).ok_or(InvalidSource)?;
            } else if key == self.number.key {
                self.number_seen = self.number_seen.checked_add(1).ok_or(InvalidSource)?;
            }
        }
        if !touched {
            return Ok(());
        }
        let literal = cell.literal_text_format_key() == Some(self.text.key);
        if !literal && cell.retained_text_keys() != Some((self.number.key, self.text.key)) {
            return Ok(());
        }
        let Ok(index) = self.changes.binary_search_by_key(&(row, column), |change| {
            let at = change.position();
            (at.row(), at.column())
        }) else {
            return Ok(());
        };
        if !matches!(self.assignments[index], Assignment::Keep) {
            return Err(InvalidSource);
        }
        self.assignments[index] = match (literal, self.changes[index].input_ref()) {
            (true, Some(Input::Number(_))) => {
                self.additions = self.additions.checked_add(1).ok_or(InvalidSource)?;
                if cell.explicit_format_flags() == 0 {
                    self.releases = self.releases.checked_add(1).ok_or(InvalidSource)?;
                }
                Assignment::Number(self.number.key)
            },
            (false, None | Some(Input::Text(_))) => {
                self.restorations = self.restorations.checked_add(1).ok_or(InvalidSource)?;
                Assignment::RestoreText
            },
            _ => Assignment::Keep,
        };
        Ok(())
    }
}

/// Bound one complete strict, borrowed message walk and the packed-cell
/// work by the length of the message, before any visitor runs.
fn read_options(bytes: usize, path: Path) -> Result<(storage::DecodeOptions, Usage), Error> {
    let work = bytes.checked_mul(16).ok_or(Error::InvalidSource { path })?;
    let n = usize_u64(bytes);
    // Beyond the strict codec, allow a byte walk of the packed cells,
    // a visit per offset and the accounting for each scanned slot.
    let envelope = Usage {
        wire_bytes: n,
        wire_fields: n,
        wire_work: n.checked_mul(18).ok_or(Error::InvalidSource { path })?,
        transaction_work: n.checked_mul(19).ok_or(Error::InvalidSource { path })?,
        ..Usage::default()
    };
    Ok((
        storage::DecodeOptions::new(bytes, bytes, work, 64, bytes, bytes),
        envelope,
    ))
}

fn update_list(
    payload: &[u8],
    entries: usize,
    scan: &Census<'_>,
    budget: &mut TransactionBudget,
    path: Path,
) -> Result<Option<Vec<u8>>, Error> {
    let text = scan.text;
    let number = scan.number;
    let count = number
        .count
        .checked_sub(scan.restorations)
        .and_then(|remaining| remaining.checked_add(scan.additions))
        .ok_or(Error::InvalidSource { path })?;
    // A batch may transfer a reference between two cells without
    // changing the entry at all.
    let mut updated = None;
    let mut entries = entries;
    if count != number.count {
        let change = if number.count == 0 {
            let next = number
                .key
                .checked_add(1)
                .ok_or(Error::InvalidSource { path })?;
            Mutation::Append(
                Append::format(number.key, count, NUMBER).advance_next_list_id(number.key, next),
            )
        } else if count == 0 {
            Mutation::Remove(Removal::format(number.key, number.count, NUMBER))
        } else {
            Mutation::RefCount(Count::new(number.key, number.count, count))
        };
        updated = Some(apply(payload, entries, change, budget, path)?);
        if number.count == 0 {
            entries = entries
                .checked_add(1)
                .ok_or(Error::InvalidSource { path })?;
        }
    }
    if scan.releases != 0 {
        let remaining = text
            .count
            .checked_sub(scan.releases)
            .ok_or(Error::InvalidSource { path })?;
        let release = if remaining == 0 {
            Mutation::Remove(Removal::format(text.key, text.count, TEXT))
        } else {
            Mutation::RefCount(Count::new(text.key, text.count, remaining))
        };
        let result = apply(
            updated.as_deref().unwrap_or(payload),
            entries,
            release,
            budget,
            path,
        )?;
        if let Some(intermediate) = updated {
            budget.release_retained(1, usize_u64(intermediate.len()))?;
        }
        updated = Some(result);
    }
    Ok(updated)
}

fn apply(
    payload: &[u8],
    entries: usize,
    change: Mutation<'_>,
    budget: &mut TransactionBudget,
    path: Path,
) -> Result<Vec<u8>, Error> {
    // One new canonical Number entry and a cursor advance fit in 32 bytes.
    // Reserve the codec's source-entry staging before it inspects the list.
    let bytes = payload
        .len()
        .checked_add(32)
        .ok_or(Error::InvalidSource { path })?;
    let work = bytes.checked_mul(32).ok_or(Error::InvalidSource { path })?;
    // The codec stages each borrowed entry and its two source offsets
    // in a growing vector. Include its initial four slots and geometric
    // growth. Check the actual capacity charge before writing the result.
    let scratch = entries
        .max(4)
        .checked_next_power_of_two()
        .and_then(|slots| {
            slots.checked_mul(size_of::<(
                storage::TableDataListEntryRecord<'static>,
                usize,
                usize,
            )>())
        })
        .ok_or(Error::InvalidSource { path })?;
    let bytes64 = usize_u64(bytes);
    let envelope = Usage {
        wire_bytes: bytes64 * 3,
        wire_fields: bytes64 * 6,
        wire_work: usize_u64(work),
        transaction_work: usize_u64(work)
            .checked_add(bytes64)
            .ok_or(Error::InvalidSource { path })?,
        references: bytes64 * 6,
        retained_elements: 1,
        retained_bytes: bytes64,
        output_bytes: bytes64,
        peak_scratch_bytes: usize_u64(scratch),
        allocation_events: usize_u64(entries) + 1,
        list_reads: 1,
        list_writes: 1,
        ..Usage::default()
    };
    budget.with_authorization(envelope, || {
        let options = storage::DecodeOptions::new(bytes, bytes * 4, work, 64, bytes, bytes);
        let plan = storage::prepare_table_data_list_entry_rewrite(payload, change, options)
            .map_err(|_| Error::InvalidSource { path })?;
        let needs = plan.requirements();
        if needs.scratch_bytes() > scratch
            || needs.work_bytes() > work
            || needs.output_bytes() > bytes
            || needs.fields() > bytes * 6
            || needs.references() > bytes * 6
            || needs.allocations() > entries + 1
        {
            return Err(Error::Verification { path });
        }
        let (output, report) = plan
            .execute(needs.exact_limits())
            .map_err(|_| Error::InvalidSource { path })?;
        let usage = Usage {
            wire_bytes: usize_u64(
                report.source().source_bytes()
                    + report.result().source_bytes()
                    + report.verification().source_bytes(),
            ),
            wire_fields: usize_u64(report.fields()),
            wire_work: usize_u64(report.work_bytes()),
            transaction_work: usize_u64(report.work_bytes()) + usize_u64(report.output_bytes()),
            references: usize_u64(report.references()),
            retained_elements: 1,
            retained_bytes: usize_u64(report.retained_bytes()),
            output_bytes: usize_u64(report.output_bytes()),
            peak_scratch_bytes: usize_u64(report.scratch_bytes()),
            allocation_events: usize_u64(report.allocations()),
            list_reads: 1,
            list_writes: 1,
            ..Usage::default()
        };
        Ok((output, usage))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    // Format list with a single one-reference Text entry and cursor 2.
    const LIST: &[u8] = &[8, 2, 16, 2, 26, 9, 8, 1, 16, 1, 50, 3, 8, 132, 2];

    #[test]
    fn a_text_entry_with_an_unknown_field_is_never_retired() {
        let mut extended = LIST.to_vec();
        extended[5] += 2;
        extended.extend_from_slice(&[0x78, 1]);
        for (data, ambiguous) in [(LIST, false), (extended.as_slice(), true)] {
            let mut formats = Formats::default();
            let (options, _) = read_options(data.len(), Path::Package).unwrap();
            storage::decode_table_data_list_with_visitor(data, options, &mut formats).unwrap();
            assert!(formats.text.is_some());
            assert_eq!(formats.ambiguous, ambiguous);
        }
    }

    #[test]
    fn format_rewrite_preflights_staging_and_accounts_for_the_result() {
        let package = Package::from_bytes(include_bytes!(
            "../../../../../test-data/iwork/numbers/basic.numbers"
        ))
        .unwrap();
        let mut budget = TransactionBudget::new(&package).unwrap();
        let before = budget.remaining().unwrap();
        let change = || Mutation::RefCount(Count::new(1, 1, 2));
        let result = apply(LIST, 1, change(), &mut budget, Path::Package).unwrap();
        let after = budget.remaining().unwrap();
        assert_eq!(result[9], 2);
        assert_eq!(
            before.retained_bytes - after.retained_bytes,
            usize_u64(result.len())
        );
        assert_eq!(
            before.output_bytes - after.output_bytes,
            usize_u64(result.len())
        );
        assert!(before.wire_work > after.wire_work);
        let mut limits = budget.limits();
        limits.max_scratch_bytes = 1;
        let mut small = TransactionBudget::from_limits(limits).unwrap();
        assert!(matches!(
            apply(LIST, 1, change(), &mut small, Path::Package),
            Err(Error::Limit {
                kind: LimitKind::PeakScratchBytes,
                ..
            })
        ));
        assert!(!small.authorization_is_pending());
        assert_eq!(small.remaining().unwrap().output_bytes, before.output_bytes);
    }
}
