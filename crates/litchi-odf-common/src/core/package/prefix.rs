//! Bounded header probes for embedded resources.
use super::OwnedPackage;
use flate2::{Decompress, FlushDecompress};
use soapberry_zip::{CompressionMethod, ZipArchive};

impl OwnedPackage {
    /// Borrow a stored prefix or inflate at most one buffer of a Deflate member.
    /// This metadata probe does not verify the complete member's checksum.
    #[doc(hidden)]
    pub fn member_prefix<'a>(&'a self, path: &str, buffer: &'a mut [u8]) -> Option<&'a [u8]> {
        let archive = ZipArchive::from_slice(self.as_bytes()).ok()?;
        for entry in archive.entries() {
            let entry = entry.ok()?;
            if entry.file_path().as_bytes() != path.as_bytes() {
                continue;
            }
            if entry.is_encrypted() || entry.is_dir() {
                return None;
            }
            let local = archive.get_entry_borrowed(entry.wayfinder()).ok()?;
            if local.file_path().as_bytes() != path.as_bytes() {
                return None;
            }
            let data = local.data();
            let n = entry.uncompressed_size_hint().min(buffer.len() as u64) as usize;
            return match entry.compression_method() {
                CompressionMethod::Store => data.get(..n),
                CompressionMethod::Deflate => {
                    let mut reader = Decompress::new(false);
                    reader
                        .decompress(data, &mut buffer[..n], FlushDecompress::None)
                        .ok()?;
                    (reader.total_out() == n as u64).then_some(&buffer[..n])
                },
                _ => None,
            };
        }
        None
    }
}
