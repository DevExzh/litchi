//! Worksheet picture insertion and updates to a drawing part and its relationships.

use litchi_opc::constants::content_type as ct;
use litchi_spreadsheet_drawing::edit::DrawingParts;

use super::{
    BlobPart, Edit, ElementKind, Limits, PackURI, PictureFormat, PictureSpec, Result, objects, rt,
};
use crate::part_edit::WorksheetLayout;

// Only newly authored anchors and empty drawing roots pass through here.
// Each carries local declarations, independent of the parent's prefixes.
pub(super) fn picture_markup(xml: String, strict: bool) -> String {
    if !strict {
        return xml;
    }
    xml.replacen(
        "http://schemas.openxmlformats.org/drawingml/2006/",
        "http://purl.oclc.org/ooxml/drawingml/",
        2,
    )
    .replacen(
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
        r#"xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships""#,
        1,
    )
}

// The root, not a nested namespace declaration or the package's workbook,
// selects the drawing dialect. Leave malformed parts to the normal writer.
pub(super) fn strict_drawing(xml: &[u8]) -> bool {
    use quick_xml::{NsReader, events::Event, name::ResolveResult};
    let mut reader = NsReader::from_reader(xml);
    loop {
        match reader.read_resolved_event() {
            Ok((ns, Event::Start(_) | Event::Empty(_))) => {
                return matches!(ns,ResolveResult::Bound(uri) if uri.as_ref()==b"http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing");
            },
            Ok((_, Event::Eof)) | Err(_) => return false,
            _ => {},
        }
    }
}

impl Edit {
    pub(super) fn drawing_for(&mut self, sheet: usize) -> Result<PackURI> {
        let worksheet = self.staged.worksheet(sheet)?;
        if let Some(drawing) = objects::drawing_of(self.staged.opc().get_part(&worksheet)?.rels())?
        {
            return Ok(drawing);
        }
        let drawing = self.staged.free_name("/xl/drawings/drawing", ".xml")?;
        let layout = WorksheetLayout::scan(self.staged.blob(&worksheet)?)?;
        let strict = layout.strict;
        let opc = self.staged.opc_mut()?;
        opc.add_part(Box::new(BlobPart::new(
            drawing.clone(),
            ct::OFC_DRAWING.to_owned(),
            picture_markup(objects::EMPTY_DRAWING.to_owned(), strict).into_bytes(),
        )));
        let id = opc.get_part_mut(&worksheet)?.relate_to(
            &drawing.relative_ref(worksheet.base_uri()),
            if strict {
                rt::STRICT_DRAWING
            } else {
                rt::DRAWING
            },
        );
        let xml =
            layout.insert_relationship_child(opc.get_part(&worksheet)?.blob(), "drawing", &id)?;
        opc.get_part_mut(&worksheet)?.set_blob(xml);
        self.staged.touch(&drawing);
        self.staged.touch(&worksheet);
        Ok(drawing)
    }

    /// Add a picture; returns its index among the worksheet's pictures.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or a chartsheet, an invalid
    /// placement, name or content type, a full drawing, or a signed workbook.
    pub fn add_picture(&mut self, sheet: usize, spec: &PictureSpec) -> Result<usize> {
        self.insert_picture(sheet, spec)
    }

    /// Add an image with optional source crop, opacity, accessibility and click properties.
    ///
    /// # Errors
    /// As [`Self::add_picture`], also refusing invalid picture formatting.
    pub fn add_formatted_picture(
        &mut self,
        sheet: usize,
        spec: &PictureSpec,
        format: &PictureFormat,
    ) -> Result<usize> {
        if format == &PictureFormat::default() {
            return self.add_picture(sheet, spec);
        }
        let mut candidate = Self {
            staged: self.staged.clone(),
        };
        let index = candidate.insert_picture(sheet, spec)?;
        candidate.format_picture(sheet, index, format)?;
        *self = candidate;
        Ok(index)
    }

    fn insert_picture(&mut self, sheet: usize, spec: &PictureSpec) -> Result<usize> {
        let limits = Limits::from_source_limits(self.staged.opc().read_limits());
        objects::check_picture(spec, &limits)?;
        let drawing = self.drawing_for(sheet)?;
        let strict = strict_drawing(self.staged.blob(&drawing)?);
        let id = objects::next_id(self.staged.blob(&drawing)?, &limits)?;
        let media = self
            .staged
            .free_name("/xl/media/image", &format!(".{}", spec.extension))?;
        let opc = self.staged.opc_mut()?;
        opc.add_part(Box::new(BlobPart::new(
            media.clone(),
            spec.content_type.clone(),
            spec.image.clone(),
        )));
        let relationship_id = opc.get_part_mut(&drawing)?.relate_to(
            &media.relative_ref(drawing.base_uri()),
            if strict { rt::STRICT_IMAGE } else { rt::IMAGE },
        );
        self.staged.touch(&media);
        self.staged.touch(&drawing);
        let preview = if spec.content_type == litchi_ooxml_common::picture::SVG {
            let name = self.staged.free_name("/xl/media/image", ".png")?;
            let opc = self.staged.opc_mut()?;
            opc.add_part(Box::new(BlobPart::new(
                name.clone(),
                "image/png".into(),
                litchi_ooxml_common::picture::TRANSPARENT_PNG.to_vec(),
            )));
            let id = opc.get_part_mut(&drawing)?.relate_to(
                &name.relative_ref(drawing.base_uri()),
                if strict { rt::STRICT_IMAGE } else { rt::IMAGE },
            );
            self.staged.touch(&name);
            Some(id)
        } else {
            None
        };
        let fragment =
            objects::picture_with_preview(spec, id, &relationship_id, preview.as_deref(), &limits)?;
        Ok(self.staged.append(
            &drawing,
            &picture_markup(fragment, strict),
            ElementKind::Picture,
        )? - 1)
    }

    /// Change the source crop, opacity, decorative flag or external click link of a picture.
    ///
    /// # Errors
    /// Refuses an invalid value, a shared drawing or ambiguous picture markup.
    pub fn format_picture(
        &mut self,
        sheet: usize,
        index: usize,
        format: &PictureFormat,
    ) -> Result<bool> {
        self.format_object(sheet, ElementKind::Picture, index, format)
    }

    /// Change the linear fill, effects or external click link of a shape.
    ///
    /// # Errors
    /// Refuses a shared drawing, ambiguous markup or invalid formatting.
    pub fn format_shape(
        &mut self,
        sheet: usize,
        index: usize,
        format: &PictureFormat,
    ) -> Result<bool> {
        self.format_object(sheet, ElementKind::Shape, index, format)
    }

    fn format_object(
        &mut self,
        sheet: usize,
        kind: ElementKind,
        index: usize,
        format: &PictureFormat,
    ) -> Result<bool> {
        if let Some(Some(url)) = &format.hyperlink {
            crate::hyperlinks::model::validate_text(url, "drawing hyperlink")?;
        }
        let drawing = self.checked_drawing(sheet)?;
        let limits = Limits::from_source_limits(self.staged.opc().read_limits());
        let part = self.staged.opc().get_part(&drawing)?;
        let apply = if kind == ElementKind::Shape {
            objects::format_shape
        } else {
            objects::format_picture
        };
        let Some((xml, rels)) = apply(part.blob(), part.rels(), index, format, &limits)? else {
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
}
