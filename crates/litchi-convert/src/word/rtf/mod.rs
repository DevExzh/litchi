//! Rich Text Format adapters for the Word composition model.

pub(super) mod coverage;
mod decoration;
pub(super) mod format;
mod picture;
pub(super) mod read;
mod table_props;
pub(super) mod write;

use crate::error::{Error, Result};
use crate::options::Options;
use litchi_core::FileFormat;

fn open(bytes: &[u8], options: &Options) -> Result<litchi_rtf::Package> {
    litchi_rtf::Package::from_bytes_with_options(bytes, open_options(options)?)
        .map_err(|e| Error::read(FileFormat::Rtf, e))
}

fn open_options(options: &Options) -> Result<litchi_rtf::read::OpenOptions> {
    use litchi_rtf::read::{OpenOptions, SourceLimits};
    let lim = options.reopen_limits;
    let cap =
        |value: u64, maximum: usize| usize::try_from(value).unwrap_or(usize::MAX).min(maximum);
    let limits = SourceLimits::builder()
        .max_input_bytes(cap(
            lim.max_input_bytes,
            SourceLimits::DEFAULT_MAX_INPUT_BYTES,
        ))
        .and_then(|b| {
            b.max_binary_bytes(cap(
                lim.max_entry_bytes,
                SourceLimits::DEFAULT_MAX_BINARY_BYTES,
            ))
        })
        .and_then(|b| {
            b.max_aggregate_binary_bytes(cap(
                lim.max_aggregate_bytes,
                SourceLimits::DEFAULT_MAX_AGGREGATE_BINARY_BYTES,
            ))
        })
        .and_then(|b| {
            b.max_decompressed_bytes(cap(
                lim.max_aggregate_bytes,
                SourceLimits::DEFAULT_MAX_DECOMPRESSED_BYTES,
            ))
        })
        .and_then(|b| b.build())
        .map_err(|e| Error::read(FileFormat::Rtf, e))?;
    Ok(OpenOptions::from(limits))
}
