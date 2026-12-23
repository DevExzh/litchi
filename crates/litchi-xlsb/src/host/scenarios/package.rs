//! Worksheet-stream package facade for the Scenario Manager.
//!
//! The facade splices only the balanced scenario collection. Every record
//! outside that span remains byte-for-byte in its original position. A
//! parsed manager containing opaque records can be read and round-tripped,
//! but semantic replacement/removal is refused because the safe placement of
//! an unknown structural record cannot be inferred.

use super::codec;
use super::model::{MAX_CHANGED_CELLS, MAX_SCENARIOS, MAX_UNKNOWN_RECORDS, Manager};
use crate::package::error::{Error, Result};
use crate::part_edit::{Rank, SheetLayout};
use crate::raw::{Record, Records, kind};

const MAX_MANAGER_RECORDS: usize = MAX_SCENARIOS * (MAX_CHANGED_CELLS + 2) + MAX_UNKNOWN_RECORDS;

/// Global collection state, independent of the worksheet's current section.
/// Only a worksheet with a Scenario Manager needs the semantic decoder.
#[derive(Default)]
pub(crate) struct Collection {
    active: Option<Box<codec::ManagerReader>>,
    complete: Option<Box<Manager>>,
    records: usize,
}

impl Collection {
    #[inline]
    pub(crate) fn observe(&mut self, record: Record<'_>, limits: crate::raw::Limits) -> Result<()> {
        if self.active.is_some()
            || matches!(record.kind(), kind::BEGIN_SCEN_MAN | kind::END_SCEN_MAN)
        {
            self.step(record, limits)?;
        }
        Ok(())
    }

    fn step(&mut self, record: Record<'_>, limits: crate::raw::Limits) -> Result<()> {
        let invalid = |val| Error::Unrecognized {
            typ: "Scenario Manager collection",
            val,
        };
        match record.kind() {
            kind::BEGIN_SCEN_MAN => {
                if self.active.is_some() || self.complete.is_some() {
                    return Err(invalid("multiple BrtBeginScenMan records"));
                }
                self.active = Some(Box::new(codec::ManagerReader::new(
                    record.payload(),
                    limits,
                )?));
            },
            kind::END_SCEN_MAN => {
                if self.complete.is_some() {
                    return Err(invalid("multiple BrtEndScenMan records"));
                }
                let active = self
                    .active
                    .take()
                    .ok_or_else(|| invalid("BrtEndScenMan has no matching BrtBeginScenMan"))?;
                if !record.is_empty() {
                    return Err(Error::InvalidLength {
                        expected: 0,
                        found: record.len(),
                    });
                }
                self.complete = Some(Box::new(active.finish()?));
            },
            _ => {
                if self.records >= MAX_MANAGER_RECORDS {
                    return Err(invalid("record count exceeds"));
                }
                self.records += 1;
                if let Some(active) = &mut self.active {
                    active.feed(record, limits)?;
                }
            },
        }
        Ok(())
    }

    pub(crate) fn finish(&mut self) -> Result<Option<Manager>> {
        if self.active.is_some() {
            return Err(Error::UnexpectedEndOfStream("BrtEndScenMan"));
        }
        Ok(self.complete.take().map(|value| *value))
    }
}

struct Block {
    begin: usize,
    manager: Manager,
    end: usize,
}

fn locate(data: &[u8], limits: crate::raw::Limits) -> Result<Option<Block>> {
    let mut iterator = Records::new(data, limits);
    let mut collection = Collection::default();
    let mut begin = 0;
    let mut end = 0;
    while let Some(result) = iterator.next() {
        let record = result?;
        collection.observe(record, limits)?;
        if record.kind() == kind::BEGIN_SCEN_MAN {
            begin = record.offset();
        } else if record.kind() == kind::END_SCEN_MAN {
            end = iterator.offset();
        }
    }
    Ok(collection.finish()?.map(|manager| Block {
        begin,
        manager,
        end,
    }))
}

fn insertion_offset(data: &[u8], limits: crate::raw::Limits) -> Result<usize> {
    let mut iterator = Records::new(data, limits);
    let mut offset = None;
    let mut has_cells = false;
    while let Some(result) = iterator.next() {
        let record = result?;
        has_cells |= record.kind() == kind::END_SHEET_DATA;
        if record.kind() == kind::END_SHEET {
            if offset.replace(record.offset()).is_some() {
                return Err(Error::Unrecognized {
                    typ: "Scenario Manager insertion",
                    val: "worksheet must contain exactly one BrtEndSheet",
                });
            }
        }
    }
    // The standalone codec also accepts a worksheet suffix without a cell table.
    if has_cells {
        return Ok(SheetLayout::scan_with_limits(data, limits)?.insertion(Rank::ScenarioManager));
    }
    offset.ok_or(Error::Unrecognized {
        typ: "Scenario Manager insertion",
        val: "worksheet must contain exactly one BrtEndSheet",
    })
}

/// Parse the worksheet's Scenario Manager collection, if present.
pub fn parse_worksheet(data: &[u8], limits: crate::raw::Limits) -> Result<Option<Manager>> {
    Ok(locate(data, limits)?.map(|block| block.manager))
}

/// Replace or remove the worksheet's Scenario Manager collection.
///
/// Passing `None` removes the collection. Passing `Some` inserts it in worksheet
/// order when absent, or replaces the existing balanced collection.
/// Unknown records in an existing manager are retained only for an unchanged
/// round trip; changing that manager is rejected as unsafe.
pub fn replace_worksheet(
    data: &[u8],
    manager: Option<&Manager>,
    limits: crate::raw::Limits,
) -> Result<Vec<u8>> {
    let block = locate(data, limits)?;
    let Some(block) = block else {
        let Some(manager) = manager else {
            return Ok(data.to_vec());
        };
        let encoded = codec::write_manager(manager, limits)?;
        let offset = insertion_offset(data, limits)?;
        let capacity = data
            .len()
            .checked_add(encoded.len())
            .ok_or(Error::InvalidLength {
                expected: usize::MAX,
                found: data.len(),
            })?;
        let mut output = Vec::with_capacity(capacity);
        output.extend_from_slice(&data[..offset]);
        output.extend_from_slice(&encoded);
        output.extend_from_slice(&data[offset..]);
        return Ok(output);
    };

    let original = block.manager;
    if manager.is_some_and(|candidate| candidate == &original) {
        return Ok(data.to_vec());
    }
    if original.is_opaque() {
        if manager.is_some_and(|candidate| candidate != &original) {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "edit_scenarios",
                "the Scenario Manager source contains opaque records",
            ));
        }
        if manager.is_none() {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "edit_scenarios",
                "the Scenario Manager source contains opaque records",
            ));
        }
        return Ok(data.to_vec());
    }

    let start = block.begin;
    let end = block.end;
    let replacement = manager
        .map(|manager| codec::write_manager(manager, limits))
        .transpose()?;
    let replacement_len = replacement.as_ref().map_or(0, Vec::len);
    let removed = end.checked_sub(start).ok_or(Error::InvalidLength {
        expected: 0,
        found: end,
    })?;
    let capacity = data
        .len()
        .checked_sub(removed)
        .and_then(|length| length.checked_add(replacement_len))
        .ok_or(Error::InvalidLength {
            expected: usize::MAX,
            found: data.len(),
        })?;
    let mut output = Vec::with_capacity(capacity);
    output.extend_from_slice(&data[..start]);
    if let Some(replacement) = replacement {
        output.extend_from_slice(&replacement);
    }
    output.extend_from_slice(&data[end..]);
    Ok(output)
}
