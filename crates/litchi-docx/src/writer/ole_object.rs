#![expect(
    clippy::cast_precision_loss,
    reason = "OOXML unit conversion intentionally uses floating-point output"
)]
#![expect(
    clippy::shadow_reuse,
    reason = "parser bindings are intentionally refined after validation"
)]
//! Embedded OLE/package object authoring for DOCX documents.
//!
//! An embedded object is serialized as a `<w:object>` element wrapping a VML
//! shape (`v:shape`, optionally with a `v:imagedata` preview) and an
//! `o:OLEObject` descriptor carrying the `ProgID`, shape identity, and the
//! relationship ID of the payload part. Word receives a Windows `Package`
//! for a compound file with an Office Open XML ProgID.
//! Its relationship is `package` for ZIP storage and `oleObject` for compound
//! storage, including password-protected Office files.
//!
//! Payloads are never activated or executed. The preview is a plain image part.

use crate::drawing::{AnchorId, append_word2010_anchor_id};
use crate::error::{Error, Result};
use crate::format::ImageFormat;
use litchi_core::unit::{EMUS_PER_INCH, EMUS_PER_PT, EMUS_PER_TWIP};
use litchi_core::xml::escape_xml;
use litchi_ooxml_common::embedded::ObjectContent;
use std::fmt::Write as FmtWrite;

/// Maximum embedded payload size accepted by the authoring API (64 MiB).
pub const MAX_OLE_PAYLOAD_BYTES: usize = 64 * 1024 * 1024;
/// Maximum `ProgID` length per the COM `ProgID` contract.
const MAX_PROG_ID_LENGTH: usize = 39;
/// Maximum VML shape ID length accepted by the authoring API.
const MAX_SHAPE_ID_LENGTH: usize = 255;

/// A mutable embedded OLE/package object being authored in a document.
///
/// Built with [`OleObject::new`], then embedded via
/// [`crate::builder::Document::add_ole_object`], which assigns the
/// VML shape identity and validates uniqueness.
///
/// # Examples
///
/// ```rust,no_run
/// use litchi_docx::Builder;
/// use litchi_docx::builder::OleObject;
///
/// let mut builder = Builder::new()?;
/// let object = OleObject::new("Package", b"opaque bytes".to_vec())?;
/// builder.document()?.add_ole_object(object)?;
/// builder.build()?.save("out.docx")?;
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
#[derive(Debug, Clone)]
pub struct OleObject {
    /// COM `ProgID` of the embedded object (e.g. `Package`, `Excel.Sheet.12`).
    pub(crate) prog_id: String,
    /// VML shape ID (`v:shape@id` / `o:OLEObject@ShapeID`); assigned by
    /// `Document::add_ole_object` when left empty.
    pub(crate) shape_id: String,
    /// OLE object ID (`o:OLEObject@ObjectID`); assigned alongside the shape ID.
    pub(crate) object_id: u32,
    /// Payload bytes stored verbatim as the embedded object part.
    pub(crate) content: ObjectContent,
    /// Shape width in EMUs (English Metric Units, 1 inch = `914_400` EMUs).
    pub(crate) width_emu: i64,
    /// Shape height in EMUs.
    pub(crate) height_emu: i64,
    /// Optional preview image (data and detected format) shown in place of
    /// the object; stored as an ordinary media part.
    pub(crate) preview: Option<(Vec<u8>, ImageFormat)>,
    /// Optional Word 2010 identifier on the enclosing `w:object` element.
    pub(crate) anchor_id: Option<AnchorId>,
}

impl OleObject {
    /// Create an embedded object with a `ProgID` and file bytes.
    ///
    /// The shape defaults to one square inch; resize with
    /// [`Self::set_size_emu`]. The payload must not exceed
    /// [`MAX_OLE_PAYLOAD_BYTES`].
    ///
    /// Word discards a compound file paired with an Office Open XML
    /// program on save. Such files get the `Package` ProgID and a neutral
    /// name such as `embedded.xlsx`. An existing Package keeps its bytes.
    ///
    /// # Arguments
    ///
    /// * `prog_id` - COM `ProgID` (1–39 chars, letters/digits/`.`, starting
    ///   with a letter; e.g. `Package`, `Word.Document.12`)
    /// * `payload` - File bytes, never activated
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn new(prog_id: impl Into<String>, payload: Vec<u8>) -> Result<Self> {
        let prog_id = prog_id.into();
        validate_prog_id(&prog_id)?;
        if payload.len() > MAX_OLE_PAYLOAD_BYTES {
            return Err(Error::InvalidFormat(format!(
                "OLE object payload exceeds {MAX_OLE_PAYLOAD_BYTES} bytes"
            )));
        }
        let wrapped = crate::object::package_compound_file(&payload, None, "", "", &prog_id)?;
        let (prog_id, content) = match wrapped {
            Some(content) => ("Package".to_owned(), content),
            None => {
                let content = ObjectContent::for_program(&prog_id, payload);
                (prog_id, content)
            },
        };
        Ok(Self {
            content,
            prog_id,
            shape_id: String::new(),
            object_id: 0,
            width_emu: EMUS_PER_INCH,
            height_emu: EMUS_PER_INCH,
            preview: None,
            anchor_id: None,
        })
    }

    /// Get the `ProgID`.
    #[must_use]
    pub fn prog_id(&self) -> &str {
        &self.prog_id
    }

    /// Get the stored part bytes, including any Windows Package wrapper.
    #[must_use]
    pub fn payload(&self) -> &[u8] {
        self.content.bytes()
    }

    /// Get the optional preview image bytes and detected format.
    #[must_use]
    pub fn preview(&self) -> Option<(&[u8], ImageFormat)> {
        self.preview
            .as_ref()
            .map(|(data, format)| (data.as_slice(), *format))
    }

    /// Get the assigned VML shape ID (empty until the object is added to a
    /// document or explicitly set).
    #[must_use]
    pub fn shape_id(&self) -> &str {
        &self.shape_id
    }

    /// Return the optional Word 2010 identifier on the enclosing object.
    #[must_use]
    pub fn anchor_id(&self) -> Option<AnchorId> {
        self.anchor_id
    }

    /// Set the checked Word 2010 identifier on the enclosing `w:object`.
    pub fn set_anchor_id(&mut self, anchor_id: AnchorId) -> &mut Self {
        self.anchor_id = Some(anchor_id);
        self
    }

    /// Remove the Word 2010 identifier from the enclosing object.
    pub fn clear_anchor_id(&mut self) -> &mut Self {
        self.anchor_id = None;
        self
    }

    /// Set the shape extents in EMUs (both must be positive).
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn set_size_emu(&mut self, width_emu: i64, height_emu: i64) -> Result<&mut Self> {
        if width_emu <= 0 || height_emu <= 0 {
            return Err(Error::InvalidFormat(
                "OLE object extents must be positive EMU values".to_string(),
            ));
        }
        self.width_emu = width_emu;
        self.height_emu = height_emu;
        Ok(self)
    }

    /// Set an explicit VML shape ID instead of accepting the allocated one.
    ///
    /// The ID must be unique within the document;
    /// [`crate::builder::Document::add_ole_object`] rejects
    /// collisions with existing shapes.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn set_shape_id(&mut self, shape_id: impl Into<String>) -> Result<&mut Self> {
        let shape_id = shape_id.into();
        validate_shape_id(&shape_id)?;
        self.shape_id = shape_id;
        Ok(self)
    }

    /// Set an optional preview image rendered in place of the object.
    ///
    /// The image format is detected from the bytes (PNG, JPEG, GIF, EMF, and
    /// the other formats supported by [`ImageFormat`]); the image is stored
    /// as an ordinary media part.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn set_preview(&mut self, data: Vec<u8>) -> Result<&mut Self> {
        let format = ImageFormat::detect_from_bytes(&data)
            .ok_or_else(|| Error::InvalidFormat("Unknown preview image format".to_string()))?;
        self.preview = Some((data, format));
        Ok(self)
    }

    /// Serialize the `<w:object>` element.
    ///
    /// `ole_rid` is the relationship ID of the payload part and `preview_rid`
    /// the relationship ID of the preview image part; when a relationship ID
    /// is unavailable (placeholder serialization), a deterministic
    /// `{{OLE_OBJECT_*}}` placeholder is emitted, matching the writer's
    /// hyperlink/image placeholder convention. The enclosing `<w:r>` wrapper
    /// is emitted by the paragraph writer.
    pub(crate) fn to_xml(
        &self,
        xml: &mut String,
        ole_rid: Option<&str>,
        preview_rid: Option<&str>,
    ) -> Result<()> {
        if self.shape_id.is_empty() {
            return Err(Error::InvalidFormat(
                "OLE object has no shape ID; add it via Document::add_ole_object".to_string(),
            ));
        }
        let ole_rid = ole_rid.map_or_else(
            || format!("{{{{OLE_OBJECT_{}}}}}", self.shape_id),
            str::to_owned,
        );
        let shape_id = escape_xml(&self.shape_id);
        let width_twips = self.width_emu / EMUS_PER_TWIP;
        let height_twips = self.height_emu / EMUS_PER_TWIP;
        let width_pt = self.width_emu as f64 / EMUS_PER_PT as f64;
        let height_pt = self.height_emu as f64 / EMUS_PER_PT as f64;
        write!(
            xml,
            r#"<w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" w:dxaOrig="{width_twips}" w:dyaOrig="{height_twips}""#,
        )
        .map_err(|error| Error::Xml(error.to_string()))?;
        append_word2010_anchor_id(xml, self.anchor_id)?;
        xml.push('>');
        write!(
            xml,
            r#"<v:shape id="{shape_id}" style="width:{width_pt}pt;height:{height_pt}pt" o:ole="">"#
        )
        .map_err(|error| Error::Xml(error.to_string()))?;
        if self.preview.is_some() {
            let preview_rid = preview_rid.map_or_else(
                || format!("{{{{OLE_PREVIEW_{}}}}}", self.shape_id),
                str::to_owned,
            );
            write!(xml, r#"<v:imagedata r:id="{preview_rid}" o:title=""/>"#)
                .map_err(|error| Error::Xml(error.to_string()))?;
        }
        xml.push_str("</v:shape>");
        write!(
            xml,
            r#"<o:OLEObject Type="Embed" ProgID="{}" ShapeID="{shape_id}" DrawAspect="Content" ObjectID="_{}" r:id="{ole_rid}"/>"#,
            escape_xml(&self.prog_id),
            self.object_id,
        )
        .map_err(|error| Error::Xml(error.to_string()))?;
        xml.push_str("</w:object>");
        Ok(())
    }
}

/// Validate a COM `ProgID`: 1–39 characters, ASCII letters/digits/`.`,
/// starting with a letter.
fn validate_prog_id(prog_id: &str) -> Result<()> {
    let mut characters = prog_id.chars();
    let valid = !prog_id.is_empty()
        && prog_id.len() <= MAX_PROG_ID_LENGTH
        && characters
            .next()
            .is_some_and(|first| first.is_ascii_alphabetic())
        && characters.all(|c| c.is_ascii_alphanumeric() || c == '.');
    if !valid {
        return Err(Error::InvalidFormat(format!(
            "invalid OLE ProgID '{prog_id}'"
        )));
    }
    Ok(())
}

/// Validate a VML shape ID: 1–255 characters of ASCII alphanumerics,
/// underscores, and hyphens.
pub(crate) fn validate_shape_id(shape_id: &str) -> Result<()> {
    let valid = !shape_id.is_empty()
        && shape_id.len() <= MAX_SHAPE_ID_LENGTH
        && shape_id
            .bytes()
            .all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-'));
    if !valid {
        return Err(Error::InvalidFormat(format!(
            "invalid OLE shape ID '{shape_id}'"
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::drawing::AnchorId;
    use litchi_ooxml_common::embedded::{Kind, Target};

    #[test]
    fn validates_prog_ids() {
        assert!(OleObject::new("Package", vec![1]).is_ok());
        assert!(OleObject::new("Excel.Sheet.12", vec![1]).is_ok());
        assert!(OleObject::new("", vec![1]).is_err());
        assert!(OleObject::new("1Package", vec![1]).is_err());
        assert!(OleObject::new("Has Space", vec![1]).is_err());
        assert!(OleObject::new("X".repeat(40), vec![1]).is_err());
    }

    #[test]
    fn rejects_oversized_payloads_and_bad_shape_ids() {
        assert!(OleObject::new("Package", vec![0; MAX_OLE_PAYLOAD_BYTES + 1]).is_err());
        let mut object = OleObject::new("Package", vec![1]).unwrap();
        assert!(object.set_shape_id("_x0000_i1025").is_ok());
        assert!(object.set_shape_id("bad id").is_err());
        assert!(object.set_shape_id("").is_err());
        assert!(object.set_size_emu(0, 914_400).is_err());
        assert!(object.set_size_emu(914_400, -1).is_err());
    }

    #[test]
    fn serializes_object_element_with_relationships() {
        let mut object = OleObject::new("Package", b"payload".to_vec()).unwrap();
        object.shape_id = "_x0000_i1025".to_string();
        object.object_id = 1025;
        let mut xml = String::new();
        object.to_xml(&mut xml, Some("rId9"), None).unwrap();
        assert!(xml.contains(r#"<w:object xmlns:v="urn:schemas-microsoft-com:vml""#));
        assert!(xml.contains(r#"<v:shape id="_x0000_i1025" "#));
        assert!(xml.contains(r#"o:ole="">"#));
        assert!(xml.contains(
            r#"<o:OLEObject Type="Embed" ProgID="Package" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1025" r:id="rId9"/>"#
        ));
        assert!(!xml.contains("imagedata"));
    }

    #[test]
    fn authors_checked_legacy_object_anchor_id() {
        let mut object = OleObject::new("Package", b"payload".to_vec()).unwrap();
        object.shape_id = "_x0000_i1025".to_string();
        object.object_id = 1025;
        let anchor_id = AnchorId::new(0x2a).unwrap();
        object.set_anchor_id(anchor_id);
        assert_eq!(object.anchor_id(), Some(anchor_id));

        let mut xml = String::new();
        object.to_xml(&mut xml, Some("rId9"), None).unwrap();
        assert!(
            xml.contains(r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#)
        );
        assert!(xml.contains(r#"mc:Ignorable="w14" w14:anchorId="0000002a""#));

        let fragment = format!(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{xml}</w:p>"#
        );
        let anchors = crate::paragraph::Paragraph::new(fragment.into_bytes())
            .legacy_anchors()
            .unwrap();
        assert_eq!(anchors.len(), 1);
        assert_eq!(anchors[0].anchor_id(), Some(anchor_id));
    }

    #[test]
    fn serializes_preview_and_placeholders() {
        const PNG_HEADER: &[u8] = &[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];
        let mut object = OleObject::new("Package", b"payload".to_vec()).unwrap();
        object.set_preview(PNG_HEADER.to_vec()).unwrap();
        object.shape_id = "_x0000_i1026".to_string();
        object.object_id = 1026;

        let mut xml = String::new();
        object.to_xml(&mut xml, None, None).unwrap();
        assert!(xml.contains(r#"r:id="{{OLE_OBJECT__x0000_i1026}}""#));
        assert!(xml.contains(r#"<v:imagedata r:id="{{OLE_PREVIEW__x0000_i1026}}" o:title=""/>"#));

        let mut xml = String::new();
        object
            .to_xml(&mut xml, Some("rId9"), Some("rId10"))
            .unwrap();
        assert!(xml.contains(r#"<v:imagedata r:id="rId10" o:title=""/>"#));
    }

    #[test]
    fn rejects_serialization_without_shape_id() {
        let object = OleObject::new("Package", b"payload".to_vec()).unwrap();
        assert!(object.to_xml(&mut String::new(), None, None).is_err());
    }

    #[test]
    fn round_trips_embedded_object_through_saved_package() {
        use crate::Package;
        use tempfile::NamedTempFile;

        let file = NamedTempFile::with_suffix(".docx")
            .unwrap()
            .into_temp_path();
        let payload: Vec<u8> = (0u8..=255).collect();
        let mut builder = crate::Builder::new().unwrap();
        builder
            .document()
            .unwrap()
            .add_paragraph_with_text("host paragraph");
        let object = OleObject::new("Package", payload.clone()).unwrap();
        let object = builder.document().unwrap().add_ole_object(object).unwrap();
        assert_eq!(object.shape_id(), "_x0000_i1025");
        let package = builder.build().unwrap();
        package.save(&file).unwrap();

        let reopened = Package::open(&file).unwrap();
        let entries = reopened.embedded().unwrap();
        assert_eq!(entries.len(), 1);
        let entry = &entries[0];
        assert_eq!(entry.kind(), Kind::Object);
        assert_eq!(entry.source().as_str(), "/word/document.xml");
        let Target::Internal(discovered) = entry.target() else {
            panic!("expected an internal embedded payload")
        };
        assert_eq!(
            discovered.part().as_str(),
            "/word/embeddings/oleObject1.bin"
        );
        assert_eq!(
            discovered.content_type(),
            "application/vnd.openxmlformats-officedocument.oleObject"
        );
        assert_eq!(discovered.bytes(), payload.as_slice());
    }

    #[test]
    fn native_office_files_keep_their_file_type() {
        let plain = include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsx"
        );
        let legacy = include_bytes!("../../../../test-data/ole/xls/SimpleWithColours.xls");
        for (bytes, program, kind, suffix, media_type) in [
            (
                plain.as_slice(),
                "Excel.Sheet.12",
                Kind::Package,
                ".xlsx",
                litchi_opc::constants::content_type::SML_SHEET,
            ),
            (
                legacy.as_slice(),
                "Excel.Sheet.8",
                Kind::Object,
                ".xls",
                "application/vnd.ms-excel",
            ),
        ] {
            let mut builder = crate::Builder::new().unwrap();
            let object = OleObject::new(program, bytes.to_vec()).unwrap();
            builder.document().unwrap().add_ole_object(object).unwrap();
            let package = builder.build().unwrap();
            let saved = package.to_bytes().unwrap();
            let reopened = crate::Package::from_bytes(&saved).unwrap();
            let entries = reopened.embedded().unwrap();
            assert_eq!(entries.len(), 1);
            assert_eq!(entries[0].kind(), kind);
            let Target::Internal(part) = entries[0].target() else {
                panic!("expected an internal workbook");
            };
            assert!(part.part().as_str().ends_with(suffix));
            assert_eq!(part.content_type(), media_type);
            assert!(part.bytes() == bytes);
        }
    }

    #[test]
    fn allocates_distinct_identities_for_multiple_objects() {
        use crate::Package;
        use tempfile::NamedTempFile;

        let file = NamedTempFile::with_suffix(".docx")
            .unwrap()
            .into_temp_path();
        let mut builder = crate::Builder::new().unwrap();
        {
            let document = builder.document().unwrap();
            let first = OleObject::new("Package", b"first".to_vec()).unwrap();
            let first = document.add_ole_object(first).unwrap();
            assert_eq!(first.shape_id(), "_x0000_i1025");
            let second = OleObject::new("Word.Document.12", b"second".to_vec()).unwrap();
            let second = document.add_ole_object(second).unwrap();
            assert_eq!(second.shape_id(), "_x0000_i1026");

            // An explicit shape ID colliding with an assigned one is rejected.
            let mut duplicate = OleObject::new("Package", b"dup".to_vec()).unwrap();
            duplicate.set_shape_id("_x0000_i1025").unwrap();
            assert!(document.add_ole_object(duplicate).is_err());
        }
        let package = builder.build().unwrap();
        package.save(&file).unwrap();

        let reopened = Package::open(&file).unwrap();
        let entries = reopened.embedded().unwrap();
        assert_eq!(entries.len(), 2);
        let mut part_names: Vec<String> = entries
            .iter()
            .map(|entry| match entry.target() {
                Target::Internal(payload) => payload.part().as_str().to_owned(),
                Target::External(_) => panic!("expected internal payloads"),
            })
            .collect();
        part_names.sort_unstable();
        assert_eq!(
            part_names,
            [
                "/word/embeddings/oleObject1.bin".to_owned(),
                "/word/embeddings/oleObject2.bin".to_owned()
            ]
        );
    }

    #[test]
    fn coexists_with_text_boxes_and_images() {
        use crate::textbox::TextBoxAnchor;
        use crate::{Package, builder::TextBox};
        use tempfile::NamedTempFile;

        const PNG_HEADER: &[u8] = &[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

        let file = NamedTempFile::with_suffix(".docx")
            .unwrap()
            .into_temp_path();
        let mut builder = crate::Builder::new().unwrap();
        {
            let document = builder.document().unwrap();

            let mut text_box = TextBox::new("Companion Box", 914_400, 457200).unwrap();
            text_box.add_run("box story").unwrap();
            document.add_text_box(text_box);

            document
                .add_paragraph()
                .add_picture_from_bytes(PNG_HEADER.to_vec(), Some(914_400), Some(914_400))
                .unwrap();

            let mut object = OleObject::new("Package", b"coexist payload".to_vec()).unwrap();
            object.set_preview(PNG_HEADER.to_vec()).unwrap();
            document.add_ole_object(object).unwrap();
        }
        let package = builder.build().unwrap();
        package.save(&file).unwrap();

        let reopened = Package::open(&file).unwrap();
        let document = reopened.document().unwrap();

        let entries = reopened.embedded().unwrap();
        assert_eq!(entries.len(), 1);
        let Target::Internal(discovered) = entries[0].target() else {
            panic!("expected an internal embedded payload")
        };
        assert_eq!(discovered.bytes(), b"coexist payload");

        let text_boxes = document.text_boxes().unwrap();
        assert_eq!(text_boxes.len(), 1);
        assert_eq!(text_boxes[0].anchor, TextBoxAnchor::Inline);
        assert_eq!(text_boxes[0].text(), "box story");

        let picture_count = document
            .paragraphs()
            .unwrap()
            .iter()
            .map(|paragraph| {
                paragraph
                    .drawing_objects()
                    .unwrap()
                    .iter()
                    .filter(|drawing| drawing.name() == "Picture")
                    .count()
            })
            .sum::<usize>();
        assert_eq!(picture_count, 1);
    }
}
