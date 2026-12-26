//! Embedded objects of any program: a document, workbook, presentation or
//! other file held in a paragraph as an OLE object.
//!
//! An object is an embedded part and a preview image, both related from the
//! part of its story, and the `w:object` markup in a run that names them.
//! Office Open XML files are stored as they are, with a `package`
//! relationship; a compound file (an older Office file, or a compound file
//! that wraps any other file) has an `oleObject` relationship
//! ([MS-OI29500] 2.1.1641, ECMA-376 Part 1 §15.2.13).
//!
//! New content always goes to a new part, since its name and content type
//! follow the content; the old part goes with its relationship once nothing
//! names it.

use litchi_core::Position;
use litchi_core::unit::EMUS_PER_PT;

use super::super::transaction::{DECIMALS, EmbeddedRewrite, ObjectMarkup};
use super::super::{ElementPath, Refusal, Result};
use super::equation_object::{Owner, refused};
use super::{Edit, StoryTarget};
use crate::object::is_prog_id;
use crate::{ImageFormat, Package};

const PACKAGE_RELATIONSHIP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
/// The preview of an object without one: a frame with a page in it, which
/// Word replaces when the object is opened.
const PLACEHOLDER: &[u8] = include_bytes!("embedded_object/placeholder.png");

/// What an embedded object holds: the bytes of its part, and how the part
/// is named and typed.
#[derive(Debug, Clone)]
pub struct ObjectContent {
    payload: Vec<u8>,
    package: bool,
    content_type: String,
    stem: String,
    extension: String,
}

impl ObjectContent {
    /// An Office Open XML file, such as a workbook, stored as it is.
    #[must_use]
    pub fn package(payload: Vec<u8>, content_type: &str, extension: &str) -> Self {
        Self {
            payload,
            package: true,
            content_type: content_type.to_owned(),
            stem: "package".to_owned(),
            extension: extension.to_owned(),
        }
    }

    /// A compound file: an older Office file, or the storage of an object.
    #[must_use]
    pub fn compound_file(payload: Vec<u8>, content_type: &str, extension: &str) -> Self {
        Self {
            package: false,
            stem: "oleObject".to_owned(),
            ..Self::package(payload, content_type, extension)
        }
    }

    /// Name the part `stem` (`Microsoft_Excel_Worksheet`), with a number
    /// when the name is taken.
    #[must_use]
    pub fn with_stem(mut self, stem: &str) -> Self {
        stem.clone_into(&mut self.stem);
        self
    }

    /// Whether an embedded part can have this content type.
    ///
    /// ```
    /// use litchi_docx::document::ObjectContent;
    ///
    /// assert!(ObjectContent::accepts_content_type("application/vnd.ms-excel"));
    /// assert!(!ObjectContent::accepts_content_type("spreadsheet"));
    /// ```
    #[must_use]
    pub fn accepts_content_type(content_type: &str) -> bool {
        // The XML parts of a document are typed so; an embedded file must
        // not be read as one.
        !content_type.ends_with("+xml")
            && content_type
                .split_once('/')
                .is_some_and(|(kind, subtype)| word(kind, "-+.") && word(subtype, "-+._"))
    }

    /// Whether an embedded part can have this file name extension (`xlsx`).
    ///
    /// ```
    /// use litchi_docx::document::ObjectContent;
    ///
    /// assert!(ObjectContent::accepts_extension("xls"));
    /// assert!(!ObjectContent::accepts_extension("../xls"));
    /// ```
    #[must_use]
    pub fn accepts_extension(extension: &str) -> bool {
        // A `.rels` part holds relationships.
        word(extension, "") && !extension.eq_ignore_ascii_case("rels")
    }

    fn is_valid(&self) -> bool {
        Self::accepts_content_type(&self.content_type)
            && Self::accepts_extension(&self.extension)
            && word(&self.stem, "-_")
    }
}

/// Whether `text` is made of 1 to 127 letters, digits and `extra`.
fn word(text: &str, extra: &str) -> bool {
    (1..128).contains(&text.len())
        && text
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || extra.contains(c))
}

/// An embedded object to insert.
///
/// ```
/// use litchi_core::Position;
/// use litchi_docx::Package;
/// use litchi_docx::document::{ElementPath, ElementStep, NewEmbeddedObject, ObjectContent};
///
/// let workbook = b"PK\x03\x04 a workbook".to_vec();
/// let content = ObjectContent::package(
///     workbook.clone(),
///     "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
///     "xlsx",
/// );
/// let mut builder = litchi_docx::Builder::new()?;
/// builder.document()?.add_paragraph_with_text("Figures: ");
/// let package = builder.build()?;
/// let mut edit = package.edit()?;
/// let paragraph = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
/// let object = NewEmbeddedObject::new("Excel.Sheet.12", content);
/// edit.insert_embedded_object_at(None, &paragraph, None, &object)?;
/// let mut next = edit.commit()?.into_package();
/// let reopened = Package::from_bytes(&next.to_bytes()?)?;
/// let objects = reopened.document()?.paragraphs()?[0].embedded_objects()?;
/// assert_eq!(objects[0].prog_id(), Some("Excel.Sheet.12"));
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
#[derive(Debug, Clone)]
pub struct NewEmbeddedObject {
    prog_id: String,
    content: ObjectContent,
    preview: Option<Vec<u8>>,
    size: (i64, i64),
}

impl NewEmbeddedObject {
    /// An object that the program `prog_id` (`Excel.Sheet.12`) opens, shown
    /// as an icon of 2 by 0.75 inches.
    #[must_use]
    pub fn new(prog_id: &str, content: ObjectContent) -> Self {
        Self {
            prog_id: prog_id.to_owned(),
            content,
            preview: None,
            size: (1_828_800, 685_800),
        }
    }

    /// Show the image `data` in place of the object.
    #[must_use]
    pub fn with_preview(mut self, data: Vec<u8>) -> Self {
        self.preview = Some(data);
        self
    }

    /// Set the shown width and height in EMUs; `None` keeps a side.
    #[must_use]
    pub fn with_size(mut self, width: Option<i64>, height: Option<i64>) -> Self {
        self.size = (width.unwrap_or(self.size.0), height.unwrap_or(self.size.1));
        self
    }
}

/// A change of an embedded object; what is not set stays as it is.
#[derive(Debug, Clone, Default)]
pub struct EmbeddedObjectChange {
    prog_id: Option<String>,
    content: Option<ObjectContent>,
    size: (Option<i64>, Option<i64>),
}

impl EmbeddedObjectChange {
    /// No change.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Name the program that opens the object.
    #[must_use]
    pub fn with_prog_id(mut self, prog_id: &str) -> Self {
        self.prog_id = Some(prog_id.to_owned());
        self
    }

    /// Put `content` in place of the embedded file. The preview stays.
    #[must_use]
    pub fn with_content(mut self, content: ObjectContent) -> Self {
        self.content = Some(content);
        self
    }

    /// Set the shown width and height in EMUs; `None` keeps a side.
    #[must_use]
    pub const fn with_size(mut self, width: Option<i64>, height: Option<i64>) -> Self {
        self.size = (width, height);
        self
    }
}

/// A shown length in points.
#[expect(
    clippy::cast_precision_loss,
    reason = "a length on a page is far below the range where this loses a unit"
)]
fn points(emu: i64) -> Result<f64> {
    // Word shows objects of up to 22 inches.
    if (1..=27_273_042_316_900).contains(&emu) {
        Ok(emu as f64 / EMUS_PER_PT as f64)
    } else {
        Err(refused(Refusal::InvalidPropertyValue))
    }
}

impl Edit<Package> {
    /// Stage the part of `content` and return its relationship.
    fn add_object_part(&mut self, owner: &Owner<'_>, content: &ObjectContent) -> Result<String> {
        let relationship = if content.package {
            PACKAGE_RELATIONSHIP
        } else {
            super::equation_object::OLE_OBJECT_RELATIONSHIP
        };
        let extension = format!(".{}", content.extension);
        self.stage_part_of(
            owner,
            relationship,
            ("embeddings/", &content.stem, &extension),
            content.stem.starts_with("Microsoft"),
            &content.content_type,
            content.payload.clone(),
        )
        .map(|(_, id)| id)
    }

    /// Insert `object` into the paragraph at `paragraph` of `story` (the
    /// main document for `None`), before its direct run `at` (after its last
    /// child for `None`), and return its position in
    /// [`crate::Paragraph::embedded_objects`].
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::InvalidPropertyValue`] for a ProgID, content type,
    /// extension, size or preview that is not valid,
    /// [`Refusal::TransitionalValue`] in a Strict document (which has no
    /// VML), [`Refusal::RunNotFound`] for a run position past the end,
    /// [`Refusal::BlockNotFound`] for a missing paragraph or story, or a
    /// resource-limit error.
    pub fn insert_embedded_object_at(
        &mut self,
        story: Option<StoryTarget<'_>>,
        paragraph: &ElementPath,
        at: Option<Position>,
        object: &NewEmbeddedObject,
    ) -> Result<Position> {
        if self.is_strict()? {
            return Err(refused(Refusal::TransitionalValue));
        }
        let invalid = || refused(Refusal::InvalidPropertyValue);
        let size_pt = (points(object.size.0)?, points(object.size.1)?);
        let preview = object.preview.as_deref().unwrap_or(PLACEHOLDER);
        let format = ImageFormat::detect_from_bytes(preview).ok_or_else(invalid)?;
        if !is_prog_id(&object.prog_id) || !object.content.is_valid() {
            return Err(invalid());
        }
        // The paragraph first, so a missing one stages no part.
        self.equation_objects_at(story, paragraph)?;
        let owner = self.owner(story)?;
        let (shape, number) = self.next_object_numbers()?;
        let object_relationship = self.add_object_part(&owner, &object.content)?;
        let preview_relationship = self.add_owner_part(
            &owner,
            (
                super::equation_object::IMAGE_RELATIONSHIP,
                "media/",
                "image",
                &format!(".{}", format.extension()),
            ),
            format.mime_type(),
            preview.to_vec(),
        )?;
        let markup = ObjectMarkup {
            prog_id: &object.prog_id,
            icon: true,
            shape,
            object: number,
            object_relationship: &object_relationship,
            preview_relationship: &preview_relationship,
            size_pt,
            decimals: DECIMALS,
            lowering: 0,
        };
        self.on_owner(&owner, |tree| {
            tree.insert_embedded_object_markup_at(paragraph, at, &markup)
        })
    }

    /// Change the embedded object at `index` of
    /// [`crate::Paragraph::embedded_objects`], and return whether anything
    /// changed. Content equal to the embedded file changes nothing.
    ///
    /// # Errors
    ///
    /// As [`Self::insert_embedded_object_at`]; [`Refusal::RunNotFound`] for a
    /// missing object, and [`Refusal::ComplexContent`] for one in alternate
    /// content, new content of an object that is linked, not embedded, and
    /// a size of an object without a shape.
    pub fn set_embedded_object_at(
        &mut self,
        story: Option<StoryTarget<'_>>,
        paragraph: &ElementPath,
        index: Position,
        change: &EmbeddedObjectChange,
    ) -> Result<bool> {
        let invalid = || refused(Refusal::InvalidPropertyValue);
        let size_pt = (
            change.size.0.map(points).transpose()?,
            change.size.1.map(points).transpose()?,
        );
        if change.prog_id.as_deref().is_some_and(|id| !is_prog_id(id))
            || change.content.as_ref().is_some_and(|new| !new.is_valid())
        {
            return Err(invalid());
        }
        let owner = self.owner(story)?;
        let (_, span) =
            self.on_owner(&owner, |tree| tree.embedded_object_span(paragraph, index))?;
        let before = self.owner_referenced(&owner)?;
        let mut relationship = None;
        if let Some(content) = &change.content {
            let linked = span
                .object_type
                .as_deref()
                .is_some_and(|kind| kind.eq_ignore_ascii_case("Link"));
            let id = span
                .object_relationship_id
                .as_deref()
                .filter(|_| !linked)
                .ok_or_else(|| refused(Refusal::ComplexContent))?;
            if !self.holds(&owner, id, content)? {
                relationship = Some(self.add_object_part(&owner, content)?);
            }
        }
        let rewrite = EmbeddedRewrite {
            size_pt,
            prog_id: change.prog_id.as_deref(),
            relationship: relationship.as_deref(),
        };
        let changed = self.on_owner(&owner, |tree| {
            tree.rewrite_embedded_object_at(paragraph, index, &rewrite)
        })?;
        self.drop_released(&owner, &before)?;
        Ok(changed)
    }

    /// Whether the part of relationship `id` already is `content`.
    fn holds(&self, owner: &Owner<'_>, id: &str, content: &ObjectContent) -> Result<bool> {
        let Some((_, relationship, Some(name))) = self
            .owner_relationships(owner)?
            .into_iter()
            .find(|(existing, ..)| existing == id)
        else {
            return Ok(false);
        };
        let extension = name.rsplit_once('.').map_or("", |(_, extension)| extension);
        Ok(relationship.ends_with("/package") == content.package
            && extension.eq_ignore_ascii_case(&content.extension)
            && self
                .part_payload(&name)?
                .is_some_and(|payload| *payload == content.payload))
    }

    /// Remove the embedded object at `index` of
    /// [`crate::Paragraph::embedded_objects`]: its run when the run holds
    /// nothing else, its `w:object` otherwise. The embedded file and the
    /// preview go with their relationships once nothing else names them.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::RunNotFound`] for a missing object,
    /// [`Refusal::ComplexContent`] for one in alternate content, or
    /// [`Refusal::BlockNotFound`] for a missing paragraph or story.
    pub fn remove_embedded_object_at(
        &mut self,
        story: Option<StoryTarget<'_>>,
        paragraph: &ElementPath,
        index: Position,
    ) -> Result<()> {
        let owner = self.owner(story)?;
        let before = self.owner_referenced(&owner)?;
        self.on_owner(&owner, |tree| {
            tree.remove_embedded_object_at(paragraph, index)
        })?;
        self.drop_released(&owner, &before)
    }
}
