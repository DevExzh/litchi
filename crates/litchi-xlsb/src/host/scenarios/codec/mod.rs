//! BIFF12 wire conversion for Scenario Manager records.

mod semantic;
mod wire;

pub(crate) use semantic::{ManagerReader, write_manager};
#[cfg(test)]
pub(crate) use wire::{begin_scenario, scenario_cell};
