//! Semantic conversion between the scenario record sequence and its model.

use super::super::model::{
    ChangedCell, Child, Entry, MAX_CHANGED_CELLS, MAX_SCENARIOS, MAX_UNKNOWN_PAYLOAD,
    MAX_UNKNOWN_RECORDS, Manager, Scenario, UnknownRecord,
};
use super::wire;
use crate::package::error::{Error, Result};
use crate::raw::{Encoder, Record};

#[derive(Default)]
struct OpaqueBudget {
    count: usize,
    bytes: usize,
}

fn retain_unknown(record: &Record<'_>, budget: &mut OpaqueBudget) -> Result<UnknownRecord> {
    budget.count = budget.count.checked_add(1).ok_or(Error::Unrecognized {
        typ: "scenario unknown records",
        val: "record count overflow",
    })?;
    if budget.count > MAX_UNKNOWN_RECORDS {
        return Err(Error::Unrecognized {
            typ: "scenario unknown records",
            val: "record count exceeds",
        });
    }
    budget.bytes = budget
        .bytes
        .checked_add(record.payload().len())
        .ok_or(Error::Unrecognized {
            typ: "scenario unknown records",
            val: "payload byte count overflow",
        })?;
    if budget.bytes > MAX_UNKNOWN_PAYLOAD {
        return Err(Error::Unrecognized {
            typ: "scenario unknown records",
            val: "payload bytes exceed",
        });
    }
    UnknownRecord::new(record.kind().get(), record.payload())
}

/// Decode one scenario at a time. The changing cells, presence of an open
/// child, and cumulative opaque-record budget survive input window changes.
pub(crate) struct ManagerReader {
    header: wire::Header,
    scenarios: Vec<Scenario>,
    unknown: Vec<UnknownRecord>,
    order: Vec<Entry>,
    budget: OpaqueBudget,
    child: Option<ScenarioReader>,
}

struct ScenarioReader {
    header: wire::ChildHeader,
    changed: Vec<ChangedCell>,
    unknown: Vec<UnknownRecord>,
    order: Vec<Child>,
}

impl ManagerReader {
    pub(crate) fn new(data: &[u8], limits: crate::raw::Limits) -> Result<Self> {
        Ok(Self {
            header: wire::parse_manager_header(data, limits)?,
            scenarios: Vec::new(),
            unknown: Vec::new(),
            order: Vec::new(),
            budget: OpaqueBudget::default(),
            child: None,
        })
    }

    pub(crate) fn feed(&mut self, record: Record<'_>, limits: crate::raw::Limits) -> Result<()> {
        let kind = record.kind();
        if kind == wire::begin_scenario() {
            if self.child.is_some() {
                return Err(Error::Unrecognized {
                    typ: "Scenario collection",
                    val: "unexpected record",
                });
            }
            if self.scenarios.len() >= MAX_SCENARIOS {
                return Err(Error::Unrecognized {
                    typ: "BrtBeginScenMan",
                    val: "scenario count exceeds safety limit",
                });
            }
            self.child = Some(ScenarioReader {
                header: wire::parse_scenario_header(record.payload(), limits)?,
                changed: Vec::new(),
                unknown: Vec::new(),
                order: Vec::new(),
            });
        } else if kind == wire::end_scenario() {
            let child = self.child.take().ok_or(Error::UnexpectedRecord {
                expected: wire::begin_scenario().get(),
                found: kind.get(),
            })?;
            self.order.push(Entry::Scenario(self.scenarios.len()));
            self.scenarios.push(child.finish()?);
        } else if let Some(child) = &mut self.child {
            if kind == wire::scenario_cell() {
                if child.changed.len() >= MAX_CHANGED_CELLS {
                    return Err(Error::Unrecognized {
                        typ: "BrtBeginSct cref",
                        val: "declared, found BrtSlc records",
                    });
                }
                child.order.push(Child::Changed(child.changed.len()));
                child
                    .changed
                    .push(wire::parse_changed_cell(record.payload(), limits)?);
            } else {
                child.order.push(Child::Unknown(child.unknown.len()));
                child
                    .unknown
                    .push(retain_unknown(&record, &mut self.budget)?);
            }
        } else {
            self.order.push(Entry::Unknown(self.unknown.len()));
            self.unknown
                .push(retain_unknown(&record, &mut self.budget)?);
        }
        Ok(())
    }

    pub(crate) fn finish(self) -> Result<Manager> {
        if self.child.is_some() {
            return Err(Error::UnexpectedEndOfStream("BrtEndSct"));
        }
        let index = |v| (v != u16::MAX).then_some(usize::from(v));
        Manager::from_wire(
            index(self.header.current),
            index(self.header.shown),
            self.header.result_ranges,
            self.scenarios,
            self.unknown,
            self.order,
        )
    }
}

impl ScenarioReader {
    fn finish(self) -> Result<Scenario> {
        let header = self.header;
        if usize::from(header.count) != self.changed.len() {
            return Err(Error::Unrecognized {
                typ: "BrtBeginSct cref",
                val: "declared, found BrtSlc records",
            });
        }
        Scenario::from_wire(
            header.name,
            header.locked,
            header.hidden,
            header.comment,
            header.user_name,
            self.changed,
            self.unknown,
            self.order,
        )
    }
}

pub(crate) fn write_manager(manager: &Manager, limits: crate::raw::Limits) -> Result<Vec<u8>> {
    manager.validate()?;
    let mut bytes = Vec::new();
    let mut writer = Encoder::new(&mut bytes, limits);
    wire::write_record(
        &mut writer,
        wire::begin_manager(),
        &wire::write_manager_header(
            manager.current(),
            manager.shown(),
            manager.result_ranges(),
            limits,
        )?,
    )?;

    if manager.order.is_empty() {
        for scenario in manager.scenarios() {
            write_scenario(&mut writer, scenario, limits)?;
        }
        for record in manager.unknown_records() {
            write_unknown(&mut writer, record)?;
        }
    } else {
        for entry in &manager.order {
            match *entry {
                Entry::Scenario(index) => write_scenario(
                    &mut writer,
                    manager.scenarios().get(index).ok_or(Error::Unrecognized {
                        typ: "BrtBeginScenMan order",
                        val: "scenario index is invalid",
                    })?,
                    limits,
                )?,
                Entry::Unknown(index) => write_unknown(
                    &mut writer,
                    manager
                        .unknown_records()
                        .get(index)
                        .ok_or(Error::Unrecognized {
                            typ: "BrtBeginScenMan order",
                            val: "unknown-record index is invalid",
                        })?,
                )?,
            }
        }
    }
    wire::write_record(&mut writer, wire::end_manager(), &[])?;
    Ok(bytes)
}

fn write_scenario<W: std::io::Write>(
    writer: &mut Encoder<W>,
    scenario: &Scenario,
    limits: crate::raw::Limits,
) -> Result<()> {
    wire::write_record(
        writer,
        wire::begin_scenario(),
        &wire::write_scenario_header(
            scenario.changed_cells().len(),
            scenario.locked(),
            scenario.hidden(),
            scenario.name(),
            scenario.comment(),
            scenario.user_name(),
            limits,
        )?,
    )?;

    if scenario.order.is_empty() {
        for cell in scenario.changed_cells() {
            wire::write_record(
                writer,
                wire::scenario_cell(),
                &wire::write_changed_cell(cell, limits)?,
            )?;
        }
        for record in scenario.unknown_records() {
            write_unknown(writer, record)?;
        }
    } else {
        for entry in &scenario.order {
            match *entry {
                Child::Changed(index) => wire::write_record(
                    writer,
                    wire::scenario_cell(),
                    &wire::write_changed_cell(
                        scenario
                            .changed_cells()
                            .get(index)
                            .ok_or(Error::Unrecognized {
                                typ: "BrtBeginSct order",
                                val: "changed-cell index is invalid",
                            })?,
                        limits,
                    )?,
                )?,
                Child::Unknown(index) => write_unknown(
                    writer,
                    scenario
                        .unknown_records()
                        .get(index)
                        .ok_or(Error::Unrecognized {
                            typ: "BrtBeginSct order",
                            val: "unknown-record index is invalid",
                        })?,
                )?,
            }
        }
    }
    wire::write_record(writer, wire::end_scenario(), &[])
}

fn write_unknown<W: std::io::Write>(writer: &mut Encoder<W>, record: &UnknownRecord) -> Result<()> {
    let kind = crate::raw::Kind::new(record.kind()).map_err(|error| Error::from(error))?;
    wire::write_record(writer, kind, record.payload())
}
