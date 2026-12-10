//! On-demand access to one workbook drawing group's native picture files.

use super::drawing::Group;
use litchi_odraw::{Record, image};

/// Indexed OfficeArt picture store. The files share the reassembled drawing
/// group and each requested BLIP is decoded independently.
#[non_exhaustive]
pub struct Pictures {
    bytes: Vec<u8>,
    starts: Vec<usize>,
}

impl Pictures {
    /// Read the one-based picture referenced by an OfficeArt shape.
    ///
    /// # Errors
    ///
    /// Returns a typed OfficeArt error for an invalid or unavailable BLIP.
    pub fn get(&self, id: u32) -> litchi_odraw::Result<Option<image::File<'_>>> {
        let Some(&at) = id.checked_sub(1).and_then(|i| self.starts.get(i as usize)) else {
            return Ok(None);
        };
        let limits = image::Limits::default();
        let (record, _) = Record::parse(&self.bytes, at, limits.record_limits())?;
        image::record(&record, limits).map(Some)
    }
}

impl crate::Package {
    /// Index the workbook's OfficeArt picture store without decoding the pictures.
    ///
    /// # Errors
    ///
    /// Returns an error if the globals or the drawing group are unreadable.
    pub fn drawing_pictures(&self) -> crate::package::Result<Option<Pictures>> {
        self.sheet_feature_reader()?.pictures()
    }
}

impl super::Reader<'_> {
    /// Index the picture store in the captured workbook without decoding its BLIPs.
    ///
    /// # Errors
    ///
    /// Returns an error when its OfficeArt drawing group is unreadable.
    pub fn pictures(&self) -> crate::package::Result<Option<Pictures>> {
        let Some(group) = Group::parse(&self.bytes, &self.globals)? else {
            return Ok(None);
        };
        let Some((_, entries)) = group.store()? else {
            return Ok(None);
        };
        Ok(Some(Pictures {
            bytes: group.bytes,
            starts: entries.into_iter().map(|e| e.at).collect(),
        }))
    }
}
