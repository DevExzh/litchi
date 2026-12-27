//! Read the data of a stream, compiled once for all kinds of readers.

use std::io::SeekFrom;

use super::open::Source;
use super::{
    DirectoryEntry, EndChainScratch, OleError, SECTOR_BATCH_SCRATCH_BYTES, contiguous_fat_range,
    present_bytes, try_filled_vec, try_vec_with_capacity, visit_sector_runs,
};

/// The parts of an open file that a read needs.
pub(super) struct Streams<'a> {
    pub(super) reader: &'a mut dyn Source,
    pub(super) file_size: u64,
    pub(super) sector_size: usize,
    pub(super) mini_sector_size: usize,
    pub(super) fat: &'a [u32],
    pub(super) minifat: &'a [u32],
    pub(super) root: Option<&'a DirectoryEntry>,
    pub(super) ministream: &'a mut Option<Vec<u8>>,
    pub(super) chain: &'a mut EndChainScratch,
}

impl Streams<'_> {
    /// Read a stream by following the FAT chain with optimized batching
    ///
    /// This implementation batches contiguous sector reads to minimize
    /// system calls (lseek + read), which is a major performance bottleneck.
    pub(super) fn read_fat(
        &mut self,
        start_sector: u32,
        declared_size: u64,
    ) -> Result<Vec<u8>, OleError> {
        // Small streams reuse the chain scratch. Avoid growing it for
        // large streams that can be read with one seek.
        if let Ok(size) = usize::try_from(declared_size)
            && size >= SECTOR_BATCH_SCRATCH_BYTES
            && let Some(range) =
                contiguous_fat_range(self.fat, start_sector, size, self.sector_size)
            && (range.start as u64) < self.file_size
        {
            let mut data = try_filled_vec(size, 0u8, "FAT stream data")?;
            // The end of the last sector can be missing; it reads as zeroes.
            let position = range.start as u64;
            let present = present_bytes(self.file_size, position, size);
            self.reader.go_to(SeekFrom::Start(position))?;
            self.reader.get_exact(&mut data[..present])?;
            return Ok(data);
        }

        // The chain buffers are moved out while the batched read borrows the
        // reader, and put back whatever the outcome: `collect` leaves every
        // visited bit clear on success and on error alike. Until they are put
        // back, the reader holds an empty scratch, so a panic in between
        // leaves it an all-clear one.
        let mut chain = std::mem::take(self.chain);
        let result = self.read_fat_chain(&mut chain, start_sector, declared_size);
        chain.release_oversized();
        *self.chain = chain;
        result
    }

    /// [`Self::read_fat`] with the chain collected into `chain`,
    /// with the checks and errors of `collect_sector_chain`.
    fn read_fat_chain(
        &mut self,
        chain: &mut EndChainScratch,
        start_sector: u32,
        declared_size: u64,
    ) -> Result<Vec<u8>, OleError> {
        chain.collect(self.fat, start_sector, "FAT")?;
        let sectors = chain.sectors();
        let size = usize::try_from(declared_size)
            .map_err(|_err| OleError::CorruptedFile("FAT stream is too large".to_string()))?;
        let required_sectors = size.div_ceil(self.sector_size);
        if sectors.len() < required_sectors {
            return Err(OleError::CorruptedFile(
                "FAT chain is shorter than the declared stream size".to_string(),
            ));
        }

        // Allocate only the declared stream size. A valid chain may contain
        // unused sectors after the logical end, and a corrupt file must not
        // turn those into an avoidable allocation.
        let mut data = try_filled_vec(size, 0u8, "FAT stream data")?;

        // Batch read contiguous sectors
        self.read_sectors_batched(&sectors[..required_sectors], &mut data)?;

        Ok(data)
    }

    /// Read multiple sectors with batching optimization
    ///
    /// Groups contiguous sectors and reads them in a single I/O operation
    /// to minimize the number of lseek + read system calls. The run
    /// segmentation and its checks are [`visit_sector_runs`], which the
    /// in-place stream comparison shares.
    pub(super) fn read_sectors_batched(
        &mut self,
        sectors: &[u32],
        buffer: &mut [u8],
    ) -> Result<(), OleError> {
        let sector_size = self.sector_size;
        let file_size = self.file_size;
        let buffer_len = buffer.len();
        let reader = &mut *self.reader;
        visit_sector_runs(
            sectors,
            sector_size,
            file_size,
            buffer_len,
            |position, buffer_offset, requested| {
                // The buffer arrives zero-filled, so a truncated final sector
                // keeps its real bytes and reads as zeroes beyond the end of
                // the file.
                let present = present_bytes(file_size, position, requested);
                reader.go_to(SeekFrom::Start(position))?;
                reader.get_exact(&mut buffer[buffer_offset..buffer_offset + present])?;
                Ok(())
            },
        )
    }

    /// Read a stream by following the `MiniFAT` chain with optimized copying
    ///
    /// This implementation pre-allocates and copies data more efficiently
    /// than the naive sector-by-sector approach.
    pub(super) fn read_minifat(
        &mut self,
        start_sector: u32,
        size: u64,
    ) -> Result<Vec<u8>, OleError> {
        // Ensure ministream is loaded
        if self.ministream.is_none() {
            let (ministream_start, ministream_size) = self
                .root
                .as_ref()
                .map(|root| (root.start_sector, root.size))
                .ok_or_else(|| OleError::CorruptedFile("No root entry".to_string()))?;
            let mut ministream_data = self.read_fat(ministream_start, ministream_size)?;
            let ministream_len = usize::try_from(ministream_size)
                .map_err(|_err| OleError::CorruptedFile("Mini stream is too large".to_string()))?;
            if ministream_data.len() < ministream_len {
                return Err(OleError::CorruptedFile(
                    "Mini stream chain is shorter than its declared size".to_string(),
                ));
            }
            ministream_data.truncate(ministream_len);
            *self.ministream = Some(ministream_data);
        }

        // The chain buffers are moved out for the collection and the copy,
        // and put back whatever the outcome, as `read_fat` does.
        // The load above has already put back the buffers it used.
        let mut chain = std::mem::take(self.chain);
        let result = self.read_minifat_chain(&mut chain, start_sector, size);
        chain.release_oversized();
        *self.chain = chain;
        result
    }

    /// [`Self::read_minifat`] after the root mini stream's load,
    /// with the chain collected into `chain`.
    fn read_minifat_chain(
        &self,
        chain: &mut EndChainScratch,
        start_sector: u32,
        size: u64,
    ) -> Result<Vec<u8>, OleError> {
        let ministream = self
            .ministream
            .as_ref()
            .ok_or_else(|| OleError::CorruptedFile("No mini stream".to_string()))?;
        // The same checks and errors as `collect_sector_chain`, into the
        // retained buffers.
        chain.collect(self.minifat, start_sector, "MiniFAT")?;
        let sectors = chain.sectors();
        let stream_len = usize::try_from(size)
            .map_err(|_err| OleError::CorruptedFile("MiniFAT stream is too large".to_string()))?;
        let chain_capacity = sectors
            .len()
            .checked_mul(self.mini_sector_size)
            .ok_or_else(|| OleError::CorruptedFile("MiniFAT stream size overflow".to_string()))?;
        if chain_capacity < stream_len {
            return Err(OleError::CorruptedFile(
                "MiniFAT chain is shorter than the declared stream size".to_string(),
            ));
        }

        // Pre-allocate result buffer with exact size needed
        let mut data = try_vec_with_capacity(stream_len, "MiniFAT stream data")?;

        // Copy the stream's bytes from each mini sector in chain order. Only
        // those bytes must lie inside the loaded mini stream, which holds
        // exactly the root size: the unused tail of the stream's last sector
        // may extend past it, as open-time validation admits (see
        // `MiniStreamEnd`). Sectors after the stream's last byte are not read.
        for &sector in sectors {
            let copy_len = self
                .mini_sector_size
                .min(stream_len.saturating_sub(data.len()));
            if copy_len == 0 {
                break;
            }
            let position = usize::try_from(sector)
                .ok()
                .and_then(|sector_id| sector_id.checked_mul(self.mini_sector_size))
                .ok_or_else(|| {
                    OleError::CorruptedFile("Mini sector offset overflow".to_string())
                })?;
            let end = position
                .checked_add(copy_len)
                .ok_or_else(|| OleError::CorruptedFile("Mini sector end overflow".to_string()))?;
            let bytes = ministream
                .get(position..end)
                .ok_or_else(|| OleError::CorruptedFile("Mini sector out of bounds".to_string()))?;
            data.extend_from_slice(bytes);
        }

        // Truncate to actual size
        data.truncate(stream_len);
        Ok(data)
    }
}
