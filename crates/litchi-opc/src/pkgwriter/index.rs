//! Use the same publication plan for an in-memory ZIP and an open file.

use crate::error::Result;
use crate::{OpcError, SourceArtifact, source_backed::SourceReader};
use soapberry_zip::{PreservationIndex, PreservationPlan, PreservedEntry, ZipArchive};
use std::io::{Cursor, Write};

pub(super) enum Index<'a> {
    Owned(PreservationIndex<'a, Cursor<&'a [u8]>>),
    Positional(&'a SourceArtifact, PreservationIndex<'a, SourceReader>),
}

impl<'a> Index<'a> {
    pub(super) fn owned(
        archive: &'a ZipArchive<Cursor<&'a [u8]>>,
        len: u64,
    ) -> Result<Option<Self>> {
        let mut buffer = Vec::new();
        buffer
            .try_reserve_exact(soapberry_zip::RECOMMENDED_BUFFER_SIZE)
            .map_err(|source| OpcError::Allocation {
                resource: "OPC ZIP preservation index",
                source,
            })?;
        buffer.resize(soapberry_zip::RECOMMENDED_BUFFER_SIZE, 0_u8);
        let index = PreservationIndex::new(
            archive,
            &mut buffer,
            soapberry_zip::office::ArchiveLimits::default(),
        );
        // Never discard trailing bytes beyond the EOCD.
        Ok(index
            .ok()
            .filter(|index| index.archive_end_offset() == len)
            .map(Self::Owned))
    }

    pub(super) fn entries(&self) -> &[PreservedEntry] {
        match self {
            Self::Owned(index) => index.entries(),
            Self::Positional(_, index) => index.entries(),
        }
    }

    pub(super) fn archive_end_offset(&self) -> u64 {
        match self {
            Self::Owned(index) => index.archive_end_offset(),
            Self::Positional(_, index) => index.archive_end_offset(),
        }
    }

    pub(super) fn is_current(&self) -> bool {
        match self {
            Self::Owned(_) => true,
            Self::Positional(source, _) => source.check_publication_source().is_ok(),
        }
    }

    pub(super) fn write(&self, plan: &PreservationPlan, writer: &mut dyn Write) -> Result<()> {
        let result = match self {
            Self::Owned(index) => index.write_to(plan, writer),
            Self::Positional(source, index) => {
                let result = index.write_to(plan, writer);
                source.check_publication_source()?;
                result
            },
        };
        result
            .map(|_| ())
            .map_err(|error| OpcError::ZipError(error.to_string()))
    }
}
