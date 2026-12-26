//! Borrow the source while constructing the directory and allocation tables.

use super::{
    EndChainScratch, HeaderPlan, OleError, OleFile, OleFileLimits, PhysicalSectorRole,
    ToleranceReport, try_filled_vec,
};
use std::io::{Read, Seek};

pub(super) trait Source: Read + Seek {}
impl<R: Read + Seek> Source for R {}

/// Share header checks and sector walks across all source types. Dynamic
/// dispatch is confined to I/O while opening the file.
pub(super) fn parse(
    reader: &mut dyn Source,
    limits: OleFileLimits,
) -> Result<OleFile<&mut dyn Source>, OleError> {
    let plan = HeaderPlan::read(reader, limits)?;
    let sector_roles = try_filled_vec(
        plan.physical_sector_count,
        PhysicalSectorRole::Unclaimed,
        "physical sector roles",
    )?;
    let mut ole = OleFile {
        reader,
        file_size: plan.file_size,
        sector_size: plan.sector_size,
        mini_sector_size: plan.mini_sector_size,
        mini_stream_cutoff: plan.mini_stream_cutoff,
        fat: Vec::new(),
        minifat: Vec::new(),
        root_chain: Vec::new(),
        first_dir_sector: plan.first_dir_sector,
        root: None,
        dir_entries: Vec::new(),
        dir_name_data: Vec::new(),
        ministream: None,
        sector_roles,
        stream_chain: EndChainScratch::default(),
        tolerance: ToleranceReport::default(),
        misordered_siblings: false,
        unreadable_streams: Vec::new(),
    };
    ole.load_tables(&plan, limits)?;
    Ok(ole)
}
