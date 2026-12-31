use super::{PhysPkgReader, Result, map_archive_error};
use std::sync::Arc;

impl PhysPkgReader<'_> {
    /// Read a physical ZIP member without copying its cached contents.
    ///
    /// This uses the same archive limits as [`Self::read_member`]. For OPC
    /// parts, use [`Self::blob_for`] to apply the part budgets as well.
    ///
    /// # Errors
    /// Returns an error if the member is missing, encrypted or unreadable.
    pub fn read_member_shared(&self, name: &str) -> Result<Arc<Vec<u8>>> {
        self.archive
            .validate_unencrypted_entry(name)
            .map_err(|error| map_archive_error(&error))?;
        self.archive
            .read_shared(name)
            .map_err(|error| map_archive_error(&error))
    }
}

#[cfg(test)]
mod tests {
    use super::super::{PackURI, PhysPkgReader, PhysPkgWriter, SourceLimits};

    #[test]
    fn embedded_grid_reader_reuses_the_archive_buffer() {
        let mut writer = PhysPkgWriter::new();
        let uri = PackURI::new("/drs/e2oDoc.xml").unwrap();
        writer.write(&uri, b"<a:tblGrid/>").unwrap();
        let package = writer.finish().unwrap();
        let reader = PhysPkgReader::new(&package, SourceLimits::default()).unwrap();
        let grid = reader.read_member_shared(uri.membername()).unwrap();
        let cached = reader.archive().read_shared(uri.membername()).unwrap();
        assert_eq!(grid.as_ptr(), cached.as_ptr());
    }
}
