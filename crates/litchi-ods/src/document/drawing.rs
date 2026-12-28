//! Spreadsheet drawing formatting transactions.
mod pictures;
use super::{Collision, Edit, FamilyResult, Resource, invalid_family};
use crate::advanced::sheet_features::DrawingSpec;
use crate::advanced::sheet_features::drawing::{self, Assignment};
pub use pictures::PictureBatch;

impl Edit {
    /// Format distinct shapes and pictures on one sheet in a single publication.
    ///
    /// # Errors
    /// Returns an error for missing drawings, overlapping changes or a failed splice.
    pub fn format_sheet_drawings(
        &mut self,
        sheet: &str,
        changes: &[Assignment],
    ) -> FamilyResult<()> {
        if changes.iter().flat_map(|a| &a.format).any(|(key, _)| {
            matches!(
                key,
                drawing::Attr::Transform
                    | drawing::Attr::Clip
                    | drawing::Attr::Brightness
                    | drawing::Attr::Contrast
            )
        }) {
            self.require_drawing_prefixes()?;
        }
        let bytes = drawing::apply(
            &self.candidate,
            sheet,
            changes,
            self.package.standard_drawing_prefixes(),
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing.format", sheet, bytes)
    }
}

impl super::Package {
    /// Whether content uses standard prefixes for drawing edits.
    #[must_use]
    pub fn standard_drawing_prefixes(&self) -> bool {
        self.package.standard_drawing_prefixes()
    }

    /// Size in bytes of an embedded picture without reading its payload.
    ///
    /// # Errors
    /// Returns an error for an invalid path or unavailable package metadata.
    pub fn picture_size(&self, path: &str) -> FamilyResult<Option<u64>> {
        Ok(self
            .package
            .package()
            .package()?
            .member_materialized_size(path)?)
    }
}

impl crate::SourceBackedSpreadsheet {
    /// Read at most the requested prefix for image geometry. A prefix is
    /// not proof of the integrity of the remaining image bytes.
    #[must_use]
    pub fn picture_prefix<'a>(&self, path: &str, buffer: &'a mut [u8]) -> Option<&'a [u8]> {
        use litchi_odf_common::core::SourceMemberReaderError;
        let package = &self.effective().ok()?.package;
        let path = litchi_odf_common::package::resolve_package_path(path).ok()?;
        let size = package.member_materialized_size(&path).ok()??;
        let n = buffer.len().min(usize::try_from(size).ok()?);
        let read = package.with_verified_member_reader_abortable(&path, |reader| {
            reader.read_exact(&mut buffer[..n]).map_err(|_| false)?;
            // A full sink stops decompression of a large member immediately.
            if size > n as u64 { Err(true) } else { Ok(()) }
        });
        match read {
            Ok(()) | Err(SourceMemberReaderError::Callback(true)) => Some(&buffer[..n]),
            _ => None,
        }
    }

    /// Read a single embedded image and its declared media type for replay.
    ///
    /// # Errors
    /// Returns an error if the member is unreadable or the path is invalid.
    pub fn embedded_picture(&self, path: &str) -> FamilyResult<Option<Resource>> {
        let book = self.effective()?;
        let Some(media) = book.package.manifest()?.get_media_type(path) else {
            return Ok(None);
        };
        book.member_data(path)?
            .map(|bytes| Resource::new(path, media, bytes))
            .transpose()
    }

    /// Size in bytes of an embedded picture without reading its payload.
    ///
    /// # Errors
    /// Returns an error for an invalid path or unavailable package metadata.
    pub fn picture_size(&self, path: &str) -> FamilyResult<Option<u64>> {
        Ok(self.effective()?.package.member_materialized_size(path)?)
    }
}

impl super::Package {
    /// Read at most the image header requested by the caller.
    #[must_use]
    pub fn picture_prefix<'a>(&'a self, path: &str, buffer: &'a mut [u8]) -> Option<&'a [u8]> {
        let path = litchi_odf_common::package::resolve_package_path(path).ok()?;
        self.package.package().member_prefix(&path, buffer)
    }

    /// Prepare the resource for a new or replacement picture, reusing any identical member.
    ///
    /// # Errors
    /// Returns an error if a package member is unavailable or invalid.
    pub fn picture_resource(
        &self,
        bytes: Vec<u8>,
        format: litchi_odf_common::media::authoring::Format,
    ) -> FamilyResult<Resource> {
        let (path, _) = self.package.package().picture_path(&bytes, format)?;
        Resource::new(path, format.media_type(), bytes)
    }
}

impl Edit {
    fn require_drawing_prefixes(&self) -> FamilyResult<()> {
        if !self.package.standard_drawing_prefixes() {
            return Err(drawing::unsupported_prefixes().into());
        }
        Ok(())
    }

    /// Insert a drawing on the sheet or in a specified logical cell.
    ///
    /// # Errors
    /// Returns an error for invalid geometry, conflicting resources or an invalid anchor.
    pub fn add_sheet_drawing_at(
        &mut self,
        sheet: &str,
        spec: &DrawingSpec,
        resource: Option<(Resource, Collision)>,
        placement: &drawing::Placement,
    ) -> FamilyResult<usize> {
        let standard = self.package.standard_drawing_prefixes();
        if placement.cell.is_some() {
            self.require_drawing_prefixes()?;
        }
        let mut candidate = self.clone();
        match (&spec.image, resource) {
            (Some(path), Some((resource, collision))) if *path == resource.path => {
                candidate.put_resource(resource, collision)?;
            },
            (None, None) => {},
            _ => return invalid_family("ODS drawing image and resource disagree"),
        }
        let (bytes, position) = crate::advanced::sheet_features::add_drawing(
            &candidate.candidate,
            sheet,
            spec,
            placement,
            standard,
            candidate.before.limits.package_bytes,
        )?;
        candidate.stage_spliced("drawing.add", &spec.name, bytes)?;
        *self = candidate;
        Ok(position)
    }
}

impl Edit {
    /// Edit a picture and replace its image atomically.
    ///
    /// # Errors
    /// Returns an error for invalid resources, unavailable frames or a failed splice.
    pub fn set_sheet_picture(
        &mut self,
        sheet: &str,
        index: usize,
        change: &crate::advanced::sheet_features::DrawingChange,
        update: &drawing::Update,
    ) -> FamilyResult<()> {
        self.require_drawing_prefixes()?;
        let mut candidate = self.clone();
        if let Some(resource) = &update.resource {
            candidate.put_resource(resource.clone(), Collision::ReuseEquivalent)?;
        }
        let bytes = crate::advanced::sheet_features::set_drawing(
            &candidate.candidate,
            sheet,
            (crate::advanced::sheet_features::DrawingKind::Picture, index),
            change,
            update,
            true,
            self.before.limits.package_bytes,
        )?;
        candidate.stage_structure("drawing.set", sheet, bytes)?;
        *self = candidate;
        Ok(())
    }
}

impl Edit {
    /// Move an existing cell-anchored drawing, retaining the frame markup.
    ///
    /// # Errors
    /// Returns an error if the drawing has no independent cell anchor.
    pub fn move_sheet_drawing(
        &mut self,
        sheet: &str,
        kind: crate::advanced::sheet_features::DrawingKind,
        index: usize,
        cell: (u32, u32),
    ) -> FamilyResult<()> {
        self.require_drawing_prefixes()?;
        let bytes = drawing::anchor::relocate(
            &self.candidate,
            sheet,
            kind,
            index,
            cell,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced_family("drawing.set", sheet, bytes)
    }
}
