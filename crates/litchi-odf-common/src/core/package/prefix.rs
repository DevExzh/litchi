//! Bounded probes on the retained ZIP index.
use super::OwnedPackage;
use soapberry_zip::office::VerifiedEntryReaderError;

impl OwnedPackage {
    /// Read at most one buffer from an embedded member for header inspection.
    /// A prefix does not establish the integrity of the complete member.
    #[doc(hidden)]
    pub fn member_prefix<'a>(&self, path: &str, buffer: &'a mut [u8]) -> Option<&'a [u8]> {
        let id = self.index.entry_id(path)?;
        let size = self.index.metadata_for(id).ok()?.uncompressed_size();
        let n = size.min(buffer.len() as u64) as usize;
        // Abort at the end of the prefix instead of draining a large member.
        let read = self
            .index
            .with_verified_entry_reader_abortable(id, |reader| {
                reader.read_exact(&mut buffer[..n]).map_err(|_| false)?;
                if size > n as u64 { Err(true) } else { Ok(()) }
            });
        match read {
            Ok(()) | Err(VerifiedEntryReaderError::Callback(true)) => Some(&buffer[..n]),
            _ => None,
        }
    }
}
