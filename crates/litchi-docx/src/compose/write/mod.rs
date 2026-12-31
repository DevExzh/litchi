//! Model to DOCX: writes the WordprocessingML parts of a [`Document`] and
//! assembles them into a `litchi_docx` package.

mod body;
mod parts;
mod props;
mod xml;

use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part};

use crate::Result;
use crate::compose::model::{CompositionResources, Document, ImageKind};
use crate::compose::notice::{Notice, Place, Recorder};

/// Default per-part XML attribute ceiling used by [`write()`].
pub const MAX_PART_ATTRIBUTES: usize = 250_000;

/// Typed options for composing a DOCX package.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Options {
    /// Maximum aggregate XML attributes allowed in one generated part.
    max_xml_attributes: usize,
}

impl Options {
    /// The default compose options.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            max_xml_attributes: MAX_PART_ATTRIBUTES,
        }
    }

    /// Set the aggregate XML attribute budget.
    ///
    /// The budget may be lowered to zero, but cannot exceed the immutable
    /// parser ceiling.
    pub fn max_xml_attributes(mut self, maximum: usize) -> Result<Self> {
        if maximum > xml_minifier::audit::Limits::ATTRIBUTE_CEILING {
            return Err(crate::Error::ComposeOptionLimit {
                maximum: xml_minifier::audit::Limits::ATTRIBUTE_CEILING,
                actual: maximum,
            });
        }
        self.max_xml_attributes = maximum;
        Ok(self)
    }

    /// Return the configured aggregate XML attribute budget.
    #[must_use]
    pub const fn xml_attribute_limit(&self) -> usize {
        self.max_xml_attributes
    }
}

impl Default for Options {
    fn default() -> Self {
        Self::new()
    }
}

/// A package built by [`write()`], with what it could not hold.
pub struct Written {
    /// The package.
    pub package: crate::Package,
    /// Constructs written approximately or left out.
    pub notices: Vec<Notice>,
}

/// Builds a DOCX package from `model`.
///
/// Pictures must already be in an encoding a DOCX package holds; any other
/// picture is left out with a notice.
///
/// # Errors
///
/// [`crate::Error::ComposeLimit`] when a part would hold more than
/// [`MAX_PART_ATTRIBUTES`] attributes, and the package graph's errors.
pub fn write(model: &Document) -> Result<Written> {
    write_with_options(model, Options::new())
}

/// Builds a DOCX package with an explicit XML attribute ceiling per part.
///
/// The default [`write()`] entry point keeps the standard package-reader
/// ceiling. Conversion callers that have a larger, explicitly authorized
/// XML budget can use this entry point without weakening the default.
pub fn write_with_options(model: &Document, options: Options) -> Result<Written> {
    write_with_resources(model, options, &CompositionResources::default())
}

/// Builds a package with optional font definitions, latent styles, picture titles and crops.
///
/// # Errors
/// Returns the same serialization and resource errors as [write_with_options].
pub fn write_with_resources(
    model: &Document,
    options: Options,
    resources: &CompositionResources,
) -> Result<Written> {
    let mut recorder = Recorder::default();
    let package = write_package(model, &mut recorder, options, resources)?;
    Ok(Written {
        package,
        notices: recorder.notices,
    })
}

impl std::fmt::Debug for Written {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Written")
            .field("notices", &self.notices)
            .finish_non_exhaustive()
    }
}

fn write_package(
    model: &Document,
    recorder: &mut Recorder,
    options: Options,
    resources: &CompositionResources,
) -> Result<crate::Package> {
    let mut writer = Writer {
        model,
        resources,
        recorder: &mut *recorder,
        parts: Vec::new(),
        media: vec![None; model.images.len()],
        table_cells: 0,
        default_paragraph: model.styles.iter().position(|style| {
            style.kind == crate::compose::model::StyleKind::Paragraph && style.is_default
        }),
        drawing_id: 0,
        headers: 0,
        footers: 0,
    };
    writer.write_parts()?;
    // A cell produces paragraph and run markup in addition to the cell and
    // its properties. Allow the generated structure while preserving the
    // hard per-part ceiling and the caller's independent attribute budget.
    let events = xml_minifier::audit::Limits::default()
        .max_events()
        .saturating_add(writer.table_cells.saturating_mul(20))
        .min(xml_minifier::audit::Limits::EVENT_CEILING);
    let audit_limits = xml_minifier::audit::Limits::builder()
        .attributes(options.xml_attribute_limit())
        .and_then(|b| b.events(events))
        .map_err(|e| crate::Error::ComposeOptionLimit {
            maximum: e.ceiling(),
            actual: e.requested(),
        })?
        .build();
    let package = writer.assemble(audit_limits.max_attributes())?;
    let mut package =
        crate::Package::from_opc_package(package.with_xml_audit_limits(audit_limits))?;
    #[cfg(feature = "vba-inspection")]
    if let Some(bytes) = &model.vba_project {
        let payload = litchi_vba::Payload::read(bytes.clone(), &litchi_vba::Limits::default())
            .map_err(crate::Error::Vba)?;
        let mut edit = package.edit_vba();
        edit.put(payload, &crate::vba_project::VbaSupplementalData::new())?;
        package = edit
            .commit()
            .map_err(|error| crate::Error::InvalidFormat(error.to_string()))?
            .into_package();
    }
    if let Some(custom) = &model.custom_props {
        let mut edit = package.edit_metadata();
        edit.set_custom_props(custom.clone());
        package = edit
            .commit()
            .map_err(|error| crate::Error::InvalidFormat(error.to_string()))?
            .into_package();
    }
    let core = core_metadata(&model.metadata);
    let mut unstored = content_metadata(&model.metadata);
    unstored.template = None;
    unstored.manager = None;
    unstored.company = None;
    unstored.hyperlink_base = None;
    if core != unstored {
        recorder.degraded(
            crate::compose::Aspect::Metadata,
            Place::Document,
            crate::compose::Cause::NotSupported,
        )?;
    }
    if content_metadata(&model.metadata) == litchi_core::Metadata::default() {
        return Ok(package);
    }
    let mut edit = package.edit_metadata();
    edit.set(core);
    let mut application = content_metadata(&model.metadata);
    application.category = None;
    // The replaced extended properties still name litchi as the producer.
    application.application = Some(litchi_core::producer::NAME.to_owned());
    if let Ok(props) = litchi_ooxml_common::properties::app::Props::merged(None, &application) {
        edit.set_app_props(Some(props));
    }
    match edit.commit() {
        Ok(commit) => Ok(commit.into_package()),
        Err(_) => {
            recorder.degraded(
                crate::compose::Aspect::Metadata,
                Place::Document,
                crate::compose::Cause::NotRepresentable,
            )?;
            Ok(package)
        },
    }
}

/// The core-properties share of `metadata`. Statistics and the producing
/// application are regenerated by whatever saves the package next.
fn core_metadata(metadata: &litchi_core::Metadata) -> litchi_core::Metadata {
    let mut core = litchi_core::Metadata::default();
    core.title.clone_from(&metadata.title);
    core.subject.clone_from(&metadata.subject);
    core.author.clone_from(&metadata.author);
    core.keywords.clone_from(&metadata.keywords);
    core.description.clone_from(&metadata.description);
    core.identifier.clone_from(&metadata.identifier);
    core.language.clone_from(&metadata.language);
    core.last_modified_by.clone_from(&metadata.last_modified_by);
    core.revision.clone_from(&metadata.revision);
    core.category.clone_from(&metadata.category);
    core.content_status.clone_from(&metadata.content_status);
    core.version.clone_from(&metadata.version);
    core.created = metadata.created;
    core.modified = metadata.modified;
    core.last_printed = metadata.last_printed;
    core
}

/// `metadata` without the statistics and producer fields any writer
/// regenerates.
fn content_metadata(metadata: &litchi_core::Metadata) -> litchi_core::Metadata {
    let mut rest = metadata.clone();
    rest.page_count = None;
    rest.word_count = None;
    rest.character_count = None;
    rest.character_count_with_spaces = None;
    rest.editing_time_minutes = None;
    rest.application = None;
    rest.security = None;
    rest.codepage = None;
    rest
}

/// The relationships of one part, with identifiers assigned in order.
#[derive(Debug, Default)]
pub(super) struct Rels {
    entries: Vec<(String, &'static str, String, bool)>,
}

impl Rels {
    /// Adds a relationship and returns its identifier, reusing an identical
    /// one.
    pub(super) fn add(&mut self, reltype: &'static str, target: &str, external: bool) -> String {
        if let Some((id, ..)) = self.entries.iter().find(|(_, kind, existing, ext)| {
            *kind == reltype && existing == target && *ext == external
        }) {
            return id.clone();
        }
        let id = format!("rId{}", self.entries.len() + 1);
        self.entries
            .push((id.clone(), reltype, target.to_owned(), external));
        id
    }
}

/// A part ready to add to the package.
struct PendingPart {
    name: String,
    content_type: String,
    blob: Vec<u8>,
    rels: Rels,
}

pub(super) struct Writer<'m, 'r> {
    table_cells: usize,
    default_paragraph: Option<usize>,
    pub(super) model: &'m Document,
    resources: &'m CompositionResources,
    pub(super) recorder: &'r mut Recorder,
    parts: Vec<PendingPart>,
    /// The `word/`-relative target of each image, once written; `Some("")`
    /// marks an image that was dropped.
    media: Vec<Option<String>>,
    drawing_id: u32,
    headers: usize,
    footers: usize,
}

impl Writer<'_, '_> {
    pub(super) fn next_drawing_id(&mut self) -> u32 {
        self.drawing_id += 1;
        self.drawing_id
    }

    /// The `word/`-relative target of image `index`, writing it on first
    /// use, or `None` when it cannot be stored.
    pub(super) fn media(&mut self, index: usize, location: Place) -> Result<Option<String>> {
        if let Some(Some(target)) = self.media.get(index) {
            return Ok((!target.is_empty()).then(|| target.clone()));
        }
        let Some(data) = self.model.images.get(index) else {
            return Ok(None);
        };
        let (extension, content_type) = match data.kind {
            ImageKind::Png => ("png", ct::PNG),
            ImageKind::Jpeg => ("jpeg", ct::JPEG),
            ImageKind::Gif => ("gif", ct::GIF),
            ImageKind::Bmp => ("bmp", ct::BMP),
            ImageKind::Tiff => ("tiff", ct::TIFF),
            ImageKind::Emf => ("emf", ct::X_EMF),
            ImageKind::Wmf => ("wmf", ct::X_WMF),
            ImageKind::Svg => ("svg", "image/svg+xml"),
            ImageKind::Pict | ImageKind::Other => {
                self.recorder.dropped(
                    crate::compose::Aspect::Images,
                    location,
                    crate::compose::Cause::NotRepresentable,
                )?;
                self.media[index] = Some(String::new());
                return Ok(None);
            },
        };
        let number = self.resources.picture_crops.media_index(index) + 1;
        let target = format!("media/image{number}.{extension}");
        self.parts.push(PendingPart {
            name: format!("/word/{target}"),
            content_type: content_type.to_owned(),
            blob: data.bytes.clone(),
            rels: Rels::default(),
        });
        self.media[index] = Some(target.clone());
        Ok(Some(target))
    }

    fn add_part(&mut self, name: String, content_type: &str, blob: Vec<u8>, rels: Rels) {
        self.parts.push(PendingPart {
            name,
            content_type: content_type.to_owned(),
            blob,
            rels,
        });
    }

    fn assemble(&mut self, max_part_attributes: usize) -> Result<OpcPackage> {
        let mut opc = OpcPackage::new();
        opc.relate_to("word/document.xml", rt::OFFICE_DOCUMENT);
        for part in std::mem::take(&mut self.parts) {
            if part.name.ends_with(".xml") {
                let attributes = count_attributes(&part.blob);
                if attributes > max_part_attributes {
                    return Err(crate::Error::ComposeLimit {
                        part: part.name,
                        actual: attributes,
                        maximum: max_part_attributes,
                    });
                }
            }
            let name = PackURI::new(&part.name).map_err(crate::Error::InvalidUri)?;
            let mut blob_part = BlobPart::new(name, part.content_type, part.blob);
            for (id, reltype, target, external) in part.rels.entries {
                blob_part
                    .rels_mut()
                    .add_relationship(reltype.to_owned(), target, id, external);
            }
            opc.add_part(Box::new(blob_part));
        }
        Ok(opc)
    }
}

/// The number of attributes in an XML part written by this module, which
/// quotes every value with `"` and escapes `"` inside values.
fn count_attributes(xml: &[u8]) -> usize {
    xml.windows(2).filter(|pair| pair == b"=\"").count()
}
