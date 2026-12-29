//! Embedded objects of any program: a document, workbook, presentation or
//! other file held in a paragraph as an OLE object.
//!
//! An object is an embedded part and a preview image, both related from the
//! part of its story, and the `w:object` markup in a run that names them.
//! Office Open XML ZIP files use a `package` relationship. Compound files
//! use an `oleObject` relationship. Compound files with an Office Open XML
//! type are wrapped in a named `Package` so Word keeps them when saving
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

pub use litchi_ooxml_common::embedded::ObjectContent;
use litchi_ooxml_common::embedded::PLACEHOLDER;

/// An embedded object to insert. A compound file identified as an Office
/// Open XML document is stored as a named Windows `Package` so Word retains
/// it on save. See [`crate::object::package_compound_file`] to supply a name.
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

    /// Replace the file and retain its preview. A compound file identified
    /// as Office Open XML gets a Windows `Package` and the matching ProgID.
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
        let extension = format!(".{}", content.extension());
        self.stage_part_of(
            owner,
            content.relationship_type(),
            ("embeddings/", content.stem(), &extension),
            content.stem().starts_with("Microsoft"),
            content.content_type(),
            content.bytes().to_vec(),
        )
        .map(|(_, id)| id)
    }

    /// Insert `object` into the paragraph at `paragraph` of `story` (the
    /// main document for `None`), before its direct run `at` (after its last
    /// child for `None`), and return its position in
    /// [`crate::Paragraph::embedded_objects`]. Compound Office Open XML
    /// attachments are packaged as described on [`NewEmbeddedObject`].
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
        let wrapped = crate::object::package::prepare(&object.content, &object.prog_id)?;
        let object_relationship =
            self.add_object_part(&owner, wrapped.as_ref().unwrap_or(&object.content))?;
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
            prog_id: if wrapped.is_some() {
                "Package"
            } else {
                &object.prog_id
            },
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
    /// changed. Equal content keeps the original part when its relationship,
    /// extension and media type agree with the file. Replacement uses the
    /// new ProgID, or the current one if omitted, to decide whether Word
    /// needs a Windows `Package` as described on [`NewEmbeddedObject`].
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
        let mut prog_id = change.prog_id.as_deref();
        let linked = span
            .object_type
            .as_deref()
            .is_some_and(|kind| kind.eq_ignore_ascii_case("Link"));
        let id = span.object_relationship_id.as_deref().filter(|_| !linked);
        let wrapped = match (&change.content, prog_id, id) {
            (Some(_), _, None) => return Err(refused(Refusal::ComplexContent)),
            (Some(content), _, _) => {
                crate::object::package::prepare(content, prog_id.unwrap_or(&span.prog_id))?
            },
            (None, Some(program), Some(id)) => {
                self.package_for_program(&owner, id, &span.prog_id, program)?
            },
            _ => None,
        };
        if wrapped.is_some() {
            prog_id = Some("Package");
        }
        if let (Some(content), Some(id)) = (wrapped.as_ref().or(change.content.as_ref()), id)
            && !self.holds(&owner, id, content)?
        {
            relationship = Some(self.add_object_part(&owner, content)?);
        }
        let rewrite = EmbeddedRewrite {
            size_pt,
            prog_id,
            relationship: relationship.as_deref(),
        };
        let changed = self.on_owner(&owner, |tree| {
            tree.rewrite_embedded_object_at(paragraph, index, &rewrite)
        })?;
        self.drop_released(&owner, &before)?;
        Ok(changed)
    }

    // A change of program can require wrapping even without a new file.
    // Resolve the part after earlier edits in this batch.
    fn package_for_program(
        &self,
        owner: &Owner<'_>,
        id: &str,
        current: &str,
        program: &str,
    ) -> Result<Option<ObjectContent>> {
        if !current.eq_ignore_ascii_case("Package")
            && !program.eq_ignore_ascii_case("Package")
            && !litchi_ooxml_common::embedded::OFFICE
                .iter()
                .any(|o| o.1.eq_ignore_ascii_case(program))
        {
            return Ok(None);
        }
        let Some((_, _, Some(name))) = self
            .owner_relationships(owner)?
            .into_iter()
            .find(|(existing, ..)| existing == id)
        else {
            return Ok(None);
        };
        let Some(bytes) = self.part_payload(&name)? else {
            return Ok(None);
        };
        let ext = name.rsplit_once('.').map_or("", |(_, ext)| ext);
        Ok(crate::object::package_compound_file(
            &bytes, None, ext, "", program,
        )?)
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
        if relationship != content.relationship_type()
            || !extension.eq_ignore_ascii_case(content.extension())
        {
            return Ok(false);
        }
        let uri = litchi_opc::PackURI::new(&name).map_err(crate::Error::Uri)?;
        let mut same_type = self
            .package
            .opc_package()
            .part_metadata(&uri)
            .is_some_and(|part| {
                part.content_type()
                    .eq_ignore_ascii_case(content.content_type())
            });
        self.inner_ref(|inner| {
            for (change, forward) in inner.staged_graph_changes() {
                if let Some(part) = change.parts.iter().find(|part| part.name == name) {
                    same_type = forward
                        && part
                            .content_type
                            .eq_ignore_ascii_case(content.content_type());
                }
            }
        })?;
        Ok(same_type
            && self
                .part_payload(&name)?
                .is_some_and(|payload| payload.as_slice() == content.bytes()))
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
