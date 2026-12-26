//! Borrow the source while constructing the directory and allocation tables.

use super::{
    EndChainScratch, HeaderPlan, OleError, OleFile, OleFileLimits, PhysicalSectorRole,
    ToleranceReport, try_filled_vec,
};
use std::io::{self, Read, Seek, SeekFrom};

/// The calls that opening a file makes, so that each kind of reader adds no
/// more than these.
pub(super) trait Source {
    fn get(&mut self, bytes: &mut [u8]) -> io::Result<usize>;
    fn get_exact(&mut self, bytes: &mut [u8]) -> io::Result<()>;
    fn go_to(&mut self, position: SeekFrom) -> io::Result<u64>;
}

impl<R: Read + Seek> Source for R {
    fn get(&mut self, bytes: &mut [u8]) -> io::Result<usize> {
        self.read(bytes)
    }

    fn get_exact(&mut self, bytes: &mut [u8]) -> io::Result<()> {
        self.read_exact(bytes)
    }

    fn go_to(&mut self, position: SeekFrom) -> io::Result<u64> {
        self.seek(position)
    }
}

/// A reader of any kind as the one source of the opening code.
pub(super) struct Input<'a>(&'a mut dyn Source);

impl Read for Input<'_> {
    fn read(&mut self, bytes: &mut [u8]) -> io::Result<usize> {
        self.0.get(bytes)
    }

    fn read_exact(&mut self, bytes: &mut [u8]) -> io::Result<()> {
        self.0.get_exact(bytes)
    }
}

impl Seek for Input<'_> {
    fn seek(&mut self, position: SeekFrom) -> io::Result<u64> {
        self.0.go_to(position)
    }
}

/// Share header checks and sector walks across all source types. Dynamic
/// dispatch is confined to I/O while opening the file.
pub(super) fn parse(
    reader: &mut dyn Source,
    limits: OleFileLimits,
) -> Result<OleFile<Input<'_>>, OleError> {
    let mut reader = Input(reader);
    let plan = HeaderPlan::read(&mut reader, limits)?;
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
