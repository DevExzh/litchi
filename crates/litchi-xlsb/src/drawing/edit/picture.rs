//! Worksheet drawing formatting and picture media replacement.

use litchi_spreadsheet_drawing::Error as DrawingError;

use super::{
    BlobPart, Edit, ElementKind, Limits, LinkPolicy, PackageError, PictureFormat, Result,
    drawing_layout, invalid, objects, rt, unsupported_drawing,
};

impl Edit {
    /// Edit effects, a shape gradient, a picture crop or an external click link.
    /// The index counts only objects of the selected kind on this worksheet.
    ///
    /// # Errors
    /// Refuses invalid values, ambiguous markup and drawings shared across sheets.
    pub fn format_object(
        &mut self,
        sheet: usize,
        kind: ElementKind,
        index: usize,
        format: &PictureFormat,
    ) -> Result<bool> {
        let apply = if kind == ElementKind::Shape {
            objects::format_shape
        } else if kind == ElementKind::Picture {
            objects::format_picture
        } else {
            return Err(unsupported_drawing());
        };
        let drawing = self.checked_drawing(sheet, LinkPolicy::Renderable)?;
        let limits = Limits::from_source_limits(self.staged.opc().read_limits());
        let part = self.staged.opc().get_part(&drawing)?;
        let Some((xml, rels)) =
            apply(part.blob(), part.rels(), index, format, &limits).map_err(format_error)?
        else {
            return Ok(false);
        };
        let part = self.staged.opc_mut()?.get_part_mut(&drawing)?;
        part.set_blob(xml);
        if let Some(rels) = rels {
            *part.rels_mut() = rels;
        }
        self.staged.touch(&drawing);
        Ok(true)
    }

    /// Replace the image of the top-level picture with the given non-visual ID.
    /// A separate relationship to the old image keeps that media part alive.
    ///
    /// # Errors
    /// Refuses an ambiguous or shared relationship, invalid image metadata,
    /// an oversized image, or a change to a signed workbook.
    pub fn replace_image(
        &mut self,
        sheet: usize,
        id: u32,
        image: Vec<u8>,
        content_type: &str,
        extension: &str,
    ) -> Result<bool> {
        let package = self.staged.opc();
        let limits = Limits::from_source_limits(package.read_limits());
        if image.len() > limits.max_image_bytes {
            return Err(PackageError::limit(
                super::LimitKind::ImageBytes,
                image.len(),
                limits.max_image_bytes,
            ));
        }
        if !content_type.starts_with("image/")
            || extension.is_empty()
            || !extension.bytes().all(|b| b.is_ascii_alphanumeric())
        {
            return Err(invalid(
                "a picture needs an image content type and extension",
            ));
        }
        let drawing = self.checked_drawing(sheet, LinkPolicy::Renderable)?;
        let part = package.get_part(&drawing)?;
        // A single embedded raster stays on the ordinary path even when
        // another anchor on this sheet uses SVG.
        let original = drawing_layout(part.blob(), &limits, false)?.picture_relationship(id);
        if content_type == litchi_ooxml_common::picture::SVG
            || (original.is_err() && memchr::memmem::find(part.blob(), b"svgBlip").is_some())
        {
            let elements = self.elements(sheet)?;
            let mut pictures = elements
                .iter()
                .filter(|e| e.kind == ElementKind::Picture)
                .enumerate()
                .filter(|(_, e)| e.id == Some(id));
            let (index, picture) = pictures.next().ok_or_else(unsupported_drawing)?;
            if id == 0 || pictures.next().is_some() {
                return Err(unsupported_drawing());
            }
            let old = litchi_opc::PackURI::new(
                &picture.image.as_ref().ok_or_else(unsupported_drawing)?.part,
            )
            .map_err(|_error| unsupported_drawing())?;
            let preview = (content_type == litchi_ooxml_common::picture::SVG)
                .then(|| self.staged.free_name("/xl/media/image", ".png"))
                .transpose()?;
            let media = self
                .staged
                .free_name("/xl/media/image", &format!(".{extension}"))?;
            let touched = objects::replace_source(
                self.staged.opc_mut()?,
                &drawing,
                index,
                &old,
                BlobPart::new(media, content_type.to_owned(), image),
                preview,
            )
            .map_err(format_error)?;
            for name in &touched {
                self.staged.touch(name);
            }
            return Ok(!touched.is_empty());
        }
        let (relationship, shared) = original.map_err(|_error| unsupported_drawing())?;
        let old = part
            .rels()
            .get(&relationship)
            .filter(|r| !r.is_external() && matches!(r.reltype(), rt::IMAGE | rt::STRICT_IMAGE))
            .ok_or_else(unsupported_drawing)?
            .target_partname()?;
        let source = package.get_part(&old)?;
        if source.blob() == image && source.content_type() == content_type {
            return Ok(false);
        }
        if shared
            || !source.content_type().starts_with("image/")
            || source.rels().iter().next().is_some()
        {
            return Err(unsupported_drawing());
        }
        let media = self
            .staged
            .free_name("/xl/media/image", &format!(".{extension}"))?;
        self.staged
            .opc_mut()?
            .get_part_mut(&drawing)?
            .rels_mut()
            .retarget(&relationship, media.relative_ref(drawing.base_uri()))?;
        self.staged.touch(&drawing);
        self.staged
            .add_part(BlobPart::new(media, content_type.to_owned(), image))?;
        if !crate::part_edit::is_referenced(self.staged.opc(), &old) {
            self.staged.remove_part(&old)?;
        }
        Ok(true)
    }
}

fn format_error(error: DrawingError) -> PackageError {
    if let DrawingError::ProtectedPaint(key, reason) = error {
        let kind = litchi_core::edit::RefusalKind::UnsupportedProperty;
        return PackageError::refused(kind, key, reason);
    }
    if let DrawingError::InvalidValue(reason) = error {
        return PackageError::InvalidFormat(reason);
    }
    if matches!(error, DrawingError::UnsupportedEffect) {
        return unsupported_drawing();
    }
    error.into()
}
