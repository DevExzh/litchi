//! Handle for PowerPoint OOXML (`.pptx`) inputs.
//!
//! [`Pptx`] is one `Arc` over the opened presentation. The
//! state holds one of two owners:
//!
//! - the source-backed [`SourceBackedPresentation`](litchi_pptx::SourceBackedPresentation),
//!   which every path, byte and prepared route builds today. It keeps the
//!   positional source, the indexed OPC catalog and the validated slide graph,
//!   and defers slide and media payloads until a read selects them;
//! - the eager [`Package`](litchi_pptx::Package), which the eager detection
//!   route ([`DetectedFormat::Pptx`](crate::detect::DetectedFormat)) builds
//!   from an already parsed OPC package.
//!
//! Core-properties metadata is a lazily filled sidecar for the source owner
//! and is read at open for the eager owner, as the facade does today.
//!
//! # Routes
//!
//! The constructors take what detection already produced, so an open does
//! one detection pass and one container index:
//!
//! | Open route | Detection result | Constructor |
//! |---|---|---|
//! | `open` (path) on `unix`/`windows`, `open_bytes`, `open_prepared` | source-backed OPC package | `Pptx::from_source_package` |
//! | [`SourceMode::Eager`](crate::SourceMode::Eager), and paths elsewhere | eager `OpcPackage` | `Pptx::from_opc_package` |
//! | `Locked::unlock` | decrypted package | `Pptx::from_package` |
//!
//! # Source freshness
//!
//! Every source-backed read first checks the exact source revision and the
//! caller's execution policy (`PptxOwner::check_source`, the facade's
//! up-front `check_source` calls), and the leaf checks the revision again
//! after each payload read. A source changed after open is therefore reported
//! as a typed [`Code::IoError`](crate::Code::IoError) whose leaf error is the
//! OPC `SourceChanged` (the facade flattened these to a string
//! in `text`, `slide_count`, `slides`, `slide`, `metadata` and
//! `tolerance_report`).

use std::fmt;
use std::io::Write;
use std::sync::{Arc, Mutex, OnceLock};

use litchi_core::Metadata;
use litchi_core::detection::FileFormat;
use litchi_opc::PackURI;

use super::signature::{self, Opened, Signature};
use crate::error::{Error, Result};
use crate::options::OpenOptions;
use crate::{opc, pptx};

mod advance;
pub(crate) mod animation;
pub(in crate::format) mod background;
mod borders;
mod chart;
mod children;
mod columns;
mod comments;
mod copy;
pub(crate) mod create;
mod drawing;
mod effective;
mod elements;
mod equations;
mod frame;
pub(crate) use frame::ole::ALIASES as OLE_ALIASES;
pub(crate) use frame::{attribute_bytes, fits_attribute, fits_property};
mod group;
mod links;
pub(crate) use links::parse_link;
mod design;
mod masters;
mod media;
mod metadata;
mod nav;
mod node;
mod order;
mod owner;
mod picture;
pub(crate) use picture::Pictures;
mod properties;
mod publish;
mod remove;
mod rows;
pub(crate) use rows::{TextLoss, least as has_least_height, paragraph_props, run_props};
pub(crate) use spec::RUN_FIELDS;
pub(crate) mod model3d;
mod scenes;
mod settings;
mod shape_add;
mod slide_text;
mod smartart;
mod spec;
pub(crate) mod stacking;
mod steps;
mod structure;
mod style;
mod text;
mod text_structure;
mod theme;
mod views;
pub(crate) mod write;
pub(crate) mod zoom;

pub(crate) use children::Children;
pub(crate) use nav::Nav;
pub use node::Node;
pub(crate) use node::Props;
pub(crate) use spec::{
    AXIS_CAPABILITY_PROPS, CELL_CAPABILITY_PROPS, CELL_PROP_ALIASES, CHART_CAPABILITY_PROPS,
    COMMENT_CAPABILITY_PROPS, GROUP_CAPABILITY_PROPS, NOTES_CAPABILITY_PROPS,
    PARAGRAPH_CAPABILITY_PROPS, PARAGRAPH_PROP_ALIASES, PICTURE_CAPABILITY_PROPS,
    RUN_CAPABILITY_PROPS, RUN_PROP_ALIASES, SERIES_CAPABILITY_PROPS, SETTINGS_ALIASES,
    SHAPE_PROP_ALIASES, SLIDE_CAPABILITY_PROPS, SPEC,
};
pub(crate) use spec::{
    COLUMN_CAPABILITY_PROPS, HYPERLINK_CAPABILITY_PROPS, LAYOUT_CAPABILITY_PROPS,
    MASTER_CAPABILITY_PROPS, MEDIA_CAPABILITY_PROPS, NODE_CAPABILITY_PROPS, ROW_CAPABILITY_PROPS,
    SMARTART_CAPABILITY_PROPS, TABLE_CAPABILITY_PROPS, THEME_CAPABILITY_PROPS,
};
pub(crate) use views::{Json as ViewJson, view_json, view_to};

/// Materialize a source-backed presentation under the owner's retained OPC
/// policy. Native edits need an owning package, but reopening the published
/// bytes must not widen the source admission bound.
pub(super) fn eager_package_from_source(
    bytes: Vec<u8>,
    limits: opc::SourceLimits,
) -> Result<Arc<litchi_pptx::Package>> {
    Ok(Arc::new(litchi_pptx::Package::from_reader_with_options(
        std::io::Cursor::new(bytes),
        litchi_pptx::OpenOptions::default().source_limits(limits),
    )?))
}

/// The elements `set` writes (the capability report's `set` flag).
pub(crate) const SETTABLE: &[&str] = &[
    "animation",
    "zoom",
    "model3d",
    "slide",
    "shape",
    "placeholder",
    "chart",
    "series",
    "axis",
    "smartart",
    "node",
    "theme",
    "slideMaster",
    "slideLayout",
    "col",
    "hyperlink",
    // Their click action.
    "picture",
    "group",
    "connector",
    "ole",
    "media",
    "video",
    "audio",
    // Text and rich formatting through the native text edits,
    // speaker-notes text, and legacy comments.
    "tc",
    "paragraph",
    "run",
    "notes",
    "comment",
    // Modern comment threads and replies.
    "modernComment",
    "reply",
    // Table row height.
    "tr",
    // Table name and style switches.
    "table",
    // Document properties on the root, through the metadata writer.
    "presentation",
    // Equation content, with its picture fallback.
    "equation",
];

/// The non-slide elements `add` creates when the owner admits shape adds.
pub(crate) const SHAPE_ADDABLE: &[&str] = &[
    "animation",
    "zoom",
    "model3d",
    "shape",
    "group",
    "connector",
    "ole",
    "chart",
    "smartart",
    "node",
    "col",
    "hyperlink",
    "video",
    "audio",
    "media",
    // Pictures (`src`) and legacy comments.
    "picture",
    "comment",
    // Modern comment threads and replies (`parent`), speaker notes and
    // placeholders.
    "modernComment",
    "notes",
    "placeholder",
    // Paragraphs and runs of shape, cell and notes bodies, tables and table
    // rows.
    "paragraph",
    "run",
    "tr",
    "table",
    // Equation text boxes with their picture fallback.
    #[cfg(feature = "pptx-math")]
    "equation",
];

/// The non-slide elements `remove` deletes when the owner admits shape
/// removal.
pub(crate) const REMOVABLE: &[&str] = &[
    "animation",
    "zoom",
    "model3d",
    "shape",
    "placeholder",
    "picture",
    "table",
    "chart",
    "group",
    "connector",
    "smartart",
    "node",
    "ole",
    "col",
    "hyperlink",
    "video",
    "audio",
    "media",
    // Paragraphs, runs and line breaks of text bodies, and table rows.
    "paragraph",
    "run",
    "linebreak",
    "tr",
    // Legacy and modern comments and replies.
    "comment",
    "modernComment",
    "reply",
    // Equations with their shape and picture.
    #[cfg(feature = "pptx-math")]
    "equation",
];

/// The capability property table of an element whose writable keys extend
/// its read table; `None` keeps the spec's.
pub(crate) fn capability_props(element: &str) -> Option<&'static [crate::node::spec::PropSpec]> {
    Some(match element {
        "presentation" => spec::ROOT_READ,
        "shape" => &spec::SHAPE_CAPABILITY_PROPS,
        "placeholder" => &spec::PLACEHOLDER_CAPABILITY_PROPS,
        "slide" => SLIDE_CAPABILITY_PROPS,
        "paragraph" => PARAGRAPH_CAPABILITY_PROPS,
        "run" => RUN_CAPABILITY_PROPS,
        "tc" => CELL_CAPABILITY_PROPS,
        "notes" => NOTES_CAPABILITY_PROPS,
        "comment" => COMMENT_CAPABILITY_PROPS,
        // Modern comment add and set, reply set.
        "modernComment" => spec::MODERN_COMMENT_CAPABILITY_PROPS,
        "reply" => spec::REPLY_CAPABILITY_PROPS,
        "picture" => PICTURE_CAPABILITY_PROPS,
        "group" => GROUP_CAPABILITY_PROPS,
        "chart" => CHART_CAPABILITY_PROPS,
        "series" => SERIES_CAPABILITY_PROPS,
        "axis" => AXIS_CAPABILITY_PROPS,
        "smartart" => {
            const {
                &frame::properties::<{ SMARTART_CAPABILITY_PROPS.len() }>(
                    spec::Kind::SmartArt,
                    SMARTART_CAPABILITY_PROPS,
                )
            }
        },
        "node" => NODE_CAPABILITY_PROPS,
        "theme" => THEME_CAPABILITY_PROPS,
        "slideMaster" => MASTER_CAPABILITY_PROPS,
        "slideLayout" => LAYOUT_CAPABILITY_PROPS,
        "col" => COLUMN_CAPABILITY_PROPS,
        "tr" => ROW_CAPABILITY_PROPS,
        "table" => TABLE_CAPABILITY_PROPS,
        "hyperlink" => HYPERLINK_CAPABILITY_PROPS,
        "video" | "audio" | "media" => {
            const {
                &frame::properties::<{ MEDIA_CAPABILITY_PROPS.len() }>(
                    spec::Kind::Media,
                    MEDIA_CAPABILITY_PROPS,
                )
            }
        },
        "equation" => spec::EQUATION_CAPABILITY_PROPS,
        "connector" => spec::CONNECTOR_PROPS,
        "ole" => frame::ole::PROPS,
        _ => return None,
    })
}

/// An opened PowerPoint OOXML presentation.
///
/// Cloning is one reference-count increment; clones share the opened source,
/// its indexed catalog and the cached metadata.
#[derive(Clone)]
pub struct Pptx(Arc<Opened<PptxState>>);

const _: () = {
    const fn assert_handle<T: Send + Sync + Clone>() {}
    assert_handle::<Pptx>();
    assert!(size_of::<Pptx>() == size_of::<usize>());
};

#[derive(Clone, Copy)]
enum Resume {
    SlideLimit,
    LastBlockRemoved,
}

struct PptxState {
    owner: PptxOwner,
    source_guard: Option<pptx::SourceBackedPresentation>,
    /// Core-properties metadata. Filled at open for the eager owner and on
    /// the first successful [`Pptx::metadata`] call for the source owner; a
    /// failed read leaves it unset so a later call can retry.
    metadata: OnceLock<Option<Metadata>>,
    theme: OnceLock<Result<Option<Arc<litchi_drawingml::theme::Theme>>>>,
    /// Whether the opened source stays available for an editor
    /// ([`OpenOptions::retain_source`]).
    retain_source: bool,
    one_shot: Option<Arc<crate::options::one_shot::Revision>>,
    /// Physical OPC limits retained with immutable facade revisions.
    /// Source promotion reuses the native package's admitted limits.
    ooxml_limits: opc::SourceLimits,
    /// The validated eager presentation catalog, retaining each ordered slide
    /// ID and its resolved physical target.  Selection can therefore build a
    /// borrowed leaf slide directly from the OPC graph without reparsing the
    /// presentation root for every node read.
    eager_catalog: OnceLock<Box<[EagerSlide]>>,
    /// The number of slide masters, read once: every query from the root
    /// asks for it, and reading it parses the presentation part, whose cost
    /// grows with the deck.
    masters: OnceLock<usize>,
    /// Master and layout scenes and layout counts.
    related: owner::Related,
    /// Eager slide scenes, shared with every handle a write derives from
    /// this one (see [`scenes`]).
    scenes: Arc<scenes::Scenes>,
    /// The eager package a source-backed handle commits metadata on,
    /// materialized by the first metadata set (see
    /// `metadata::Pptx::metadata_owner`).
    metadata_package: OnceLock<Arc<pptx::Package>>,
    /// Successful native source promotion, shared by readers and editors.
    promotion: OnceLock<Mutex<Option<pptx::source::Package>>>,
    /// Current native revision, including slide topology, order and text overlays.
    revision: Option<pptx::source::Package>,
    /// Why a source operation continued on an opened package. Used to detect
    /// edits that cancel across the two owners and preserve slide XML.
    resumed: Option<Resume>,
    /// Explicit signature removal never replaces the original source cache.
    unsigned_promotion: OnceLock<Mutex<Option<Arc<pptx::Package>>>>,
    /// Office Math of the last slide selected on this immutable revision.
    equations: Mutex<Option<Arc<equations::Index>>>,
    zoom_targets: OnceLock<Vec<SlideDescriptor>>,
    /// The last table a coalesced cell batch read on this handle: its slide,
    /// scene position and cells, so a batch's first plan and
    /// its run read the table once.
    cells: Mutex<Option<(usize, usize, Arc<write::coalesce::Cells>)>>,
    /// The notes body the last coalesced notes batch read on this handle:
    /// its slide and the body placeholder's notes-scene position and body,
    /// `None` when the slide has none, so a batch's first plan
    /// and its run read the notes page once.
    notes: Mutex<Option<(usize, write::coalesce::NotesBody)>>,
}

struct EagerSlide {
    id: u32,
    target: PackURI,
}

/// The two states of the PPTX owner.
enum PptxOwner {
    /// Source-backed, read-only. Its package is the retained source an editor
    /// is built from.
    Source(pptx::SourceBackedPresentation),
    /// Eager, editable through `edit`.
    Eager(Arc<pptx::Package>),
}

impl PptxOwner {
    /// The TOCTOU guard: verifies the caller's execution policy and that the
    /// positional source still has the revision captured at open. Eager
    /// package checks are supplemented by `Pptx::check_owner` when promotion
    /// retains an original source guard.
    fn check_source(&self) -> Result<()> {
        match self {
            Self::Source(presentation) => presentation.check_source().map_err(Error::from),
            Self::Eager(_) => Ok(()),
        }
    }
}

/// A point-in-time descriptor of one slide in the presentation's catalog.
///
/// The position is zero-based and the slide ID is the producer-visible
/// `p:sldId@id` value. Building a descriptor reads no slide XML.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SlideDescriptor {
    position: usize,
    slide_id: u32,
}

impl SlideDescriptor {
    const fn new(position: usize, slide_id: u32) -> Self {
        Self { position, slide_id }
    }

    /// Zero-based position in the presentation's ordered slide list.
    #[must_use]
    pub const fn position(&self) -> usize {
        self.position
    }

    /// Stable producer-visible `p:sldId@id` value.
    #[must_use]
    pub const fn slide_id(&self) -> u32 {
        self.slide_id
    }
}

/// The text and name of one slide, as the facade's `Slide::Pptx` carries them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Slide {
    content: pptx::parts::SlideText,
}

impl Slide {
    fn from_text(content: pptx::parts::SlideText) -> Self {
        Self { content }
    }

    /// The slide's text, in reading order.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.content.text
    }

    /// The slide's name (`p:cSld@name`), empty when the slide has none.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.content.name
    }

    /// The slide's text and name, moved out without a copy.
    pub(crate) fn into_parts(self) -> pptx::parts::SlideText {
        self.content
    }
}

/// An immutable native owner shared by facade edit operations.
#[derive(Clone)]
pub(crate) enum Editable {
    Source(pptx::source::Package),
    Eager(Arc<pptx::Package>),
}

impl Pptx {
    #[cfg(feature = "conversion")]
    pub(crate) fn conversion_package(&self) -> Option<&litchi_pptx::Package> {
        if let PptxOwner::Eager(package) = &self.0.owner
            && self.0.ooxml_limits == Default::default()
        {
            Some(package)
        } else {
            None
        }
    }

    #[cfg(feature = "conversion")]
    pub(crate) fn conversion_input(&self) -> &OnceLock<Arc<Vec<u8>>> {
        &self.0.conversion_input
    }

    /// Stream the leaf's canonical slide text without materializing the
    /// complete presentation string. The leaf owns the source-backed and
    /// eager traversal differences, including its historical separators.
    pub(crate) fn write_text_to<W: Write + ?Sized>(
        &self,
        output: &mut W,
        options: litchi_core::TextOutputOptions<'_>,
    ) -> std::result::Result<litchi_core::TextOutputReport, litchi_core::TextOutputError<Error>>
    {
        // The leaf's canonical `text()` projection is defined by each slide
        // reader. Read one slide at a time and pass that exact value to the
        // bounded sink, retaining the historical single-newline slide join.
        let options = options
            .with_slide_separator("\n\n")
            .with_empty_objects(false);
        let mut writer = litchi_core::SequentialTextWriter::new(output, options);
        match &self.0.owner {
            PptxOwner::Source(presentation) => {
                for slide in presentation.slides() {
                    let text = slide
                        .text()
                        .map_err(|source| writer.document_error(Error::from(source)))?;
                    writer.write_object::<Error>(litchi_core::TextObjectKind::Slide, &text)?;
                }
            },
            PptxOwner::Eager(package) => {
                let count = self
                    .eager_catalog(package)
                    .map_err(|source| writer.document_error(source))?
                    .len();
                for position in 0..count {
                    let slide = eager_slide(self, package, position)
                        .map_err(|source| writer.document_error(source))?
                        .ok_or_else(|| {
                            writer.document_error(Error::from(pptx::Error::Invalid(
                                "validated eager slide catalog lost its selected part".into(),
                            )))
                        })?;
                    let text = slide
                        .text()
                        .map_err(|source| writer.document_error(Error::from(source)))?;
                    writer.write_object::<Error>(litchi_core::TextObjectKind::Slide, &text)?;
                }
            },
        }
        Ok(writer.finish())
    }

    pub(crate) fn origin(&self) -> Option<Arc<std::path::Path>> {
        self.0.origin()
    }
    pub(crate) fn with_origin(&self, origin: Option<Arc<std::path::Path>>) -> Self {
        Self(self.0.with_origin(origin))
    }
    #[cfg(feature = "encryption")]
    pub(crate) fn requires_reencryption(&self) -> bool {
        matches!(&self.0.owner, PptxOwner::Eager(package) if package.encryption().is_some())
    }
    pub(crate) fn check_source(&self) -> Result<()> {
        if self.signature() == Signature::Signed {
            return Err(signature::refusal(FileFormat::Pptx));
        }
        self.check_source_for_replay()
    }

    /// Check the owner for a mutation that may still prove an exact signed
    /// no-op.  The native editor is allowed to stage that proof, while its
    /// changed result remains refused at the commit fence.
    pub(crate) fn check_source_for_write(&self) -> Result<()> {
        if self.signature() == Signature::Signed {
            self.check_source_for_replay()
        } else {
            self.check_source()
        }
    }

    /// Check retained source freshness and the protection policy that is
    /// independent of the signature disposition. Exact no-op patch replay
    /// uses this after proving the recipient bytes match the patch base.
    pub(crate) fn check_source_for_replay(&self) -> Result<()> {
        #[cfg(feature = "encryption")]
        if self.requires_reencryption() {
            return Err(Error::new(
                crate::Code::DocumentProtected,
                "the encrypted PPTX owner refuses native edits",
            )
            .with_format(FileFormat::Pptx));
        }
        self.check_owner()
    }
    pub(crate) fn same_snapshot(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }

    /// This handle's key for [`crate::path::fence::Scope`].
    pub(crate) fn fence_key(&self) -> usize {
        Arc::as_ptr(&self.0).addr()
    }

    /// The source-freshness check of a nested read: skipped inside a
    /// resolver or query step, whose bracket ([`Self::check_source_now`])
    /// already checks around the whole step.
    fn check_owner(&self) -> Result<()> {
        if crate::path::fence::is_active(self.fence_key()) {
            return Ok(());
        }
        self.check_source_now()
    }

    /// The source-freshness check itself.
    pub(crate) fn check_source_now(&self) -> Result<()> {
        if let Some(source) = &self.0.source_guard {
            source.check_source()?;
        }
        self.0.owner.check_source()
    }

    fn eager_source_guard(&self) -> Option<pptx::SourceBackedPresentation> {
        match &self.0.owner {
            // The promoted path owner has all its bytes, including after unsigning.
            PptxOwner::Source(_) if self.origin().is_some() => None,
            PptxOwner::Source(source) => Some(source.clone()),
            PptxOwner::Eager(_) => self.0.source_guard.clone(),
        }
    }

    fn adopt_eager(&self, package: Arc<pptx::Package>) -> Self {
        self.adopt_opened(package, self.0.resumed)
    }

    fn adopt_opened(&self, package: Arc<pptx::Package>, resumed: Option<Resume>) -> Self {
        self.adopt_owner(PptxOwner::Eager(package), resumed)
    }

    fn adopt_owner(&self, owner: PptxOwner, resumed: Option<Resume>) -> Self {
        let source_guard = self.eager_source_guard();
        Self(Opened::new(PptxState {
            owner,
            resumed,
            source_guard,
            metadata: self.0.metadata.clone(),
            retain_source: self.0.retain_source,
            one_shot: self.0.one_shot.clone(),
            ooxml_limits: self.0.ooxml_limits,
            eager_catalog: OnceLock::new(),
            masters: OnceLock::new(),
            related: owner::Related::default(),
            scenes: Arc::clone(&self.0.scenes),
            theme: OnceLock::new(),
            metadata_package: OnceLock::new(),
            promotion: OnceLock::new(),
            revision: None,
            unsigned_promotion: OnceLock::new(),
            equations: Mutex::new(None),
            zoom_targets: OnceLock::new(),
            cells: Mutex::new(None),
            notes: Mutex::new(None),
        }))
        .with_origin(self.origin())
    }

    pub(crate) fn write_to(&self, mut writer: impl Write) -> Result<()> {
        self.write_body(&mut writer)
    }

    fn write_body(&self, writer: &mut dyn Write) -> Result<()> {
        self.finish(|| {
            if self.signature() == Signature::RemovalAuthorized {
                return Ok(self.promote_unsigned()?.write_to(writer)?);
            }
            if let Some(revision) = &self.0.revision {
                return Ok(revision.write_to(writer)?);
            }
            match &self.0.owner {
                PptxOwner::Source(source) => Ok(source
                    .source_backed_package()
                    .source_artifact()
                    .write_to(writer)?),
                PptxOwner::Eager(package) => Ok(package.write_to(writer)?),
            }
        })
    }

    /// Whether this handle retains an edit source, without reading any payload.
    pub(crate) fn retains_source(&self) -> bool {
        self.0.retain_source
    }

    /// The OPC ingress policy retained by this handle for raw re-admission.
    pub(crate) fn ooxml_read_limits(&self) -> opc::SourceLimits {
        self.0.ooxml_limits
    }

    fn new(
        owner: PptxOwner,
        metadata: OnceLock<Option<Metadata>>,
        options: &OpenOptions,
        ooxml_limits: opc::SourceLimits,
    ) -> Self {
        Self(Opened::new(PptxState {
            owner,
            source_guard: None,
            resumed: None,
            metadata,
            retain_source: options.retain_source,
            one_shot: options.one_shot.clone(),
            ooxml_limits,
            eager_catalog: OnceLock::new(),
            masters: OnceLock::new(),
            related: owner::Related::default(),
            scenes: Arc::default(),
            theme: OnceLock::new(),
            metadata_package: OnceLock::new(),
            promotion: OnceLock::new(),
            revision: None,
            unsigned_promotion: OnceLock::new(),
            equations: Mutex::new(None),
            zoom_targets: OnceLock::new(),
            cells: Mutex::new(None),
            notes: Mutex::new(None),
        }))
    }

    /// The same presentation, marked signed by the opener.
    pub(crate) fn signed(&self) -> Self {
        Self(self.0.signed())
    }

    /// The same presentation after [`crate::Signed::unsign`]: its first committed
    /// write removes the signature.
    pub(crate) fn removal_authorized(&self) -> Self {
        Self(self.0.removal_authorized())
    }

    /// Adopt a native source commit without serializing or reopening.
    /// Callers must supply a committed revision of this handle's native owner.
    pub(crate) fn adopt_source(&self, revision: pptx::source::Package) -> Result<Self> {
        self.check_owner()?;
        let PptxOwner::Source(_) = &self.0.owner else {
            return Err(Error::from(pptx::Error::Invalid(
                "source revision requires a source owner".into(),
            )));
        };
        let Editable::Source(current) = self.editable()? else {
            return Err(Error::from(pptx::Error::Invalid(
                "source revision requires a retained source editor".into(),
            )));
        };
        if !current.same_source_owner(&revision) {
            return Err(Error::from(pptx::Error::PatchConflict));
        }
        // Check the candidate's own freshness and execution fence before adoption.
        revision.presentation()?;
        let handle = Self(self.0.revised(PptxState {
            owner: PptxOwner::Source(revision.source_presentation()),
            source_guard: self.0.source_guard.clone(),
            metadata: self.0.metadata.clone(),
            retain_source: self.0.retain_source,
            one_shot: self.0.one_shot.clone(),
            ooxml_limits: self.0.ooxml_limits,
            eager_catalog: OnceLock::new(),
            masters: OnceLock::new(),
            related: owner::Related::default(),
            scenes: Arc::clone(&self.0.scenes),
            theme: OnceLock::new(),
            metadata_package: OnceLock::new(),
            promotion: OnceLock::new(),
            revision: Some(revision),
            resumed: None,
            unsigned_promotion: OnceLock::new(),
            equations: Mutex::new(None),
            zoom_targets: OnceLock::new(),
            cells: Mutex::new(None),
            notes: Mutex::new(None),
        }));
        self.check_owner()?;
        Ok(handle)
    }

    /// This handle's signature disposition.
    pub(crate) fn signature(&self) -> Signature {
        self.0.signature()
    }

    /// Adopts the source-backed presentation built by the path route
    /// (`PptxSourcePathDetection::Pptx`) or the byte route
    /// (`PresentationSourceBytesDetection::Pptx`). Nothing is read: metadata
    /// stays deferred until [`Self::metadata`].
    pub(crate) fn from_source(
        presentation: pptx::SourceBackedPresentation,
        options: &OpenOptions,
    ) -> Self {
        let ooxml_limits = presentation.source_backed_package().read_limits();
        Self::new(
            PptxOwner::Source(presentation),
            OnceLock::new(),
            options,
            ooxml_limits,
        )
    }

    /// Builds the source-backed presentation over the OPC package indexed by
    /// the unified detector, without a second catalog pass.
    pub(crate) fn from_source_package(
        package: opc::SourceBackedPackage,
        options: &OpenOptions,
    ) -> Result<Self> {
        let presentation = pptx::SourceBackedPresentation::from_source_backed_package(package)?;
        Ok(Self::from_source(presentation, options))
    }

    /// Adopts the OPC package the eager detector already parsed
    /// (`DetectedFormat::Pptx`). The core properties are read now, as the
    /// facade does, and a properties part the reader rejects fails the open.
    pub(crate) fn from_opc_package(
        package: opc::OpcPackage,
        options: &OpenOptions,
    ) -> Result<Self> {
        let ooxml_limits = package.read_limits();
        // `Package::from_opc_package` reads the same core properties and
        // folds their repairs into its own report, so this read's report is
        // not kept.
        let metadata = litchi_ooxml_common::properties::read_with_report(
            &package,
            &mut litchi_ooxml_common::leniency::ToleranceReport::default(),
        )
        .map_err(pptx::Error::from)?
        .unwrap_or_default();
        let metadata = Some(crate::format::metadata::with_app_props(metadata, &package))
            .filter(Metadata::has_data);
        let package = pptx::Package::from_opc_package(package)?;
        Ok(Self::new(
            PptxOwner::Eager(Arc::new(package)),
            OnceLock::from(metadata),
            options,
            ooxml_limits,
        ))
    }

    /// Adopts an owning package another route built, reading its core
    /// properties now as [`Self::from_opc_package`] does.
    /// Creation adopts its canonical native graph here. `Locked::unlock`
    /// also uses this route, retaining the leaf's encryption provenance.
    pub(crate) fn from_package(package: pptx::Package, options: &OpenOptions) -> Result<Self> {
        let ooxml_limits = package.opc()?.read_limits();
        let metadata = litchi_ooxml_common::properties::read_with_report(
            package.opc()?,
            &mut litchi_ooxml_common::leniency::ToleranceReport::default(),
        )
        .map_err(pptx::Error::from)?
        .unwrap_or_default();
        let metadata = Some(crate::format::metadata::with_app_props(
            metadata,
            package.opc()?,
        ))
        .filter(Metadata::has_data);
        Ok(Self::new(
            PptxOwner::Eager(Arc::new(package)),
            OnceLock::from(metadata),
            options,
            ooxml_limits,
        ))
    }
}

impl Pptx {
    /// Whether the presentation is source-backed (`true`) or was read
    /// eagerly into memory (`false`).
    #[must_use]
    pub fn is_source_backed(&self) -> bool {
        matches!(self.0.owner, PptxOwner::Source(_))
    }

    /// The source owner's cold payload loads so far, for the tests that
    /// prove a read stays catalog-only; `None` for the eager owner.
    #[cfg(test)]
    pub(crate) fn cold_loads(&self) -> Option<u64> {
        match &self.0.owner {
            PptxOwner::Source(presentation) => Some(presentation.cache_diagnostics().cold_loads),
            PptxOwner::Eager(_) => None,
        }
    }

    /// All slide text, slides in presentation order, separated by a blank
    /// line. Slides without text are skipped.
    ///
    /// # Errors
    ///
    /// A source change since open, cancellation, or a slide the reader
    /// rejects.
    pub fn text(&self) -> Result<String> {
        self.finish(|| {
            let mut output = String::new();
            let mut append = |text: String| {
                if output.is_empty() {
                    output = text;
                } else if !text.is_empty() {
                    output.push_str("\n\n");
                    output.push_str(&text);
                }
            };
            if let Some(revision) = &self.0.revision {
                let presentation = revision.presentation()?;
                for position in 0..presentation.slide_count()? {
                    append(presentation.slide(position)?.text()?);
                }
            } else {
                match &self.0.owner {
                    PptxOwner::Source(presentation) => {
                        self.check_owner()?;
                        for slide in presentation.slides() {
                            append(slide.text()?);
                        }
                    },
                    PptxOwner::Eager(package) => {
                        let count = self.eager_catalog(package)?.len();
                        for position in 0..count {
                            let slide = eager_slide(self, package, position)?.ok_or_else(|| {
                                Error::from(pptx::Error::Invalid(
                                    "validated eager slide catalog lost its selected part".into(),
                                ))
                            })?;
                            append(slide.text()?);
                        }
                    },
                }
            }
            Ok(output)
        })
    }

    /// The number of slides.
    ///
    /// # Errors
    ///
    /// A source change since open, cancellation, or (eager owner) a slide
    /// list the reader rejects.
    pub fn slide_count(&self) -> Result<usize> {
        self.finish(|| {
            if let Some(revision) = &self.0.revision {
                return Ok(revision.presentation()?.slide_count()?);
            }
            match &self.0.owner {
                PptxOwner::Source(presentation) => Ok(presentation.slide_count()),
                PptxOwner::Eager(package) => Ok(self.eager_catalog(package)?.len()),
            }
        })
    }

    /// Visit one slide at a time so table positions live only as long as
    /// the text that owns them, including for a pending revision.
    #[cfg(feature = "markdown")]
    pub(crate) fn visit_markdown_slides(
        &self,
        mut visit: impl FnMut(pptx::parts::SlideText, Vec<pptx::parts::TextTable>) -> Result<()>,
    ) -> Result<()> {
        self.finish(|| {
            if let Some(revision) = &self.0.revision {
                let presentation = revision.presentation()?;
                for position in 0..presentation.slide_count()? {
                    let (text, tables) = presentation.slide(position)?.text_with_tables()?;
                    visit(text, tables)?;
                }
            } else {
                match &self.0.owner {
                    PptxOwner::Source(presentation) => {
                        self.check_owner()?;
                        for slide in presentation.slides() {
                            let (text, tables) = slide.text_with_tables()?;
                            visit(text, tables)?;
                        }
                    },
                    PptxOwner::Eager(package) => {
                        for position in 0..self.eager_catalog(package)?.len() {
                            let slide = eager_slide(self, package, position)?.ok_or_else(|| {
                                Error::from(pptx::Error::Invalid(
                                    "validated eager slide catalog lost its selected part".into(),
                                ))
                            })?;
                            let (text, tables) = slide.part().text_with_tables()?;
                            visit(text, tables)?;
                        }
                    },
                }
            }
            Ok(())
        })
    }

    /// The text and name of every slide, in presentation order.
    ///
    /// # Errors
    ///
    /// As [`Self::text`].
    pub fn slides(&self) -> Result<Vec<Slide>> {
        self.finish(|| {
            if self.0.revision.is_some() {
                return (0..self.slide_count()?)
                    .map(|position| {
                        self.slide(position)?
                            .ok_or_else(|| Error::from(pptx::Error::PatchConflict))
                    })
                    .collect();
            }
            match &self.0.owner {
                PptxOwner::Source(presentation) => {
                    self.check_owner()?;
                    presentation
                        .slides()
                        .map(|slide| Ok(Slide::from_text(slide.text_with_line_breaks()?)))
                        .collect()
                },
                PptxOwner::Eager(package) => {
                    let count = self.eager_catalog(package)?.len();
                    (0..count)
                        .map(|position| {
                            let slide = eager_slide(self, package, position)?.ok_or_else(|| {
                                Error::from(pptx::Error::Invalid(
                                    "validated eager slide catalog lost its selected part".into(),
                                ))
                            })?;
                            Ok(Slide::from_text(slide.part().text_with_line_breaks()?))
                        })
                        .collect()
                },
            }
        })
    }

    /// The text and name of the slide at zero-based `position`, or `None`
    /// past the last slide.
    ///
    /// # Errors
    ///
    /// As [`Self::text`], for the selected slide only.
    pub fn slide(&self, position: impl Into<litchi_core::Position>) -> Result<Option<Slide>> {
        let position = position.into().get();
        self.finish(|| {
            if let Some(revision) = &self.0.revision {
                return self.finish(|| {
                    let presentation = revision.presentation()?;
                    if position >= presentation.slide_count()? {
                        return Ok(None);
                    }
                    Ok(Some(Slide::from_text(
                        presentation.slide(position)?.text_with_line_breaks()?,
                    )))
                });
            }
            match &self.0.owner {
                PptxOwner::Source(presentation) => {
                    self.check_owner()?;
                    let Some(slide) = presentation.slide(position) else {
                        return Ok(None);
                    };
                    Ok(Some(Slide::from_text(slide.text_with_line_breaks()?)))
                },
                PptxOwner::Eager(package) => {
                    let Some(slide) = eager_slide(self, package, position)? else {
                        return Ok(None);
                    };
                    Ok(Some(Slide::from_text(
                        slide.part().text_with_line_breaks()?,
                    )))
                },
            }
        })
    }

    /// The ordered slide catalog. No slide XML is read.
    ///
    /// # Errors
    ///
    /// A source change or cancellation observed before, during or after the
    /// walk; an allocation failure.
    pub fn slide_catalog(&self) -> Result<Vec<SlideDescriptor>> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                let count = self.slide_count()?;
                let mut descriptors = reserve_slide_catalog(count)?;
                let revised = self
                    .0
                    .revision
                    .as_ref()
                    .map(|revision| revision.presentation())
                    .transpose()?;
                for position in 0..count {
                    self.check_owner()?;
                    let id = if let Some(revised) = &revised {
                        revised.slide_id(position)?
                    } else {
                        presentation
                            .slide(position)
                            .ok_or_else(|| {
                                Error::from(pptx::Error::Invalid(
                                    "source slide binding is missing".into(),
                                ))
                            })?
                            .slide_id()
                    };
                    descriptors.push(SlideDescriptor::new(position, id));
                }
                self.check_owner()?;
                Ok(descriptors)
            },
            PptxOwner::Eager(package) => {
                let catalog = self.eager_catalog(package)?;
                let mut descriptors = reserve_slide_catalog(catalog.len())?;
                for (position, slide) in catalog.iter().enumerate() {
                    descriptors.push(SlideDescriptor::new(position, slide.id));
                }
                Ok(descriptors)
            },
        })
    }

    /// The slide size `(width, height)` in EMUs, from the presentation root.
    ///
    /// # Errors
    ///
    /// A source change or cancellation, or a malformed `p:sldSz`.
    pub fn slide_size(&self) -> Result<(i64, i64)> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => Ok(presentation.slide_size()?),
            PptxOwner::Eager(package) => Ok(package.presentation()?.slide_size()?),
        })
    }

    /// The core-properties metadata, or `None` when the package has no core
    /// properties or they carry no data.
    ///
    /// For a source-backed presentation the first successful call reads the
    /// core-properties part and caches the result; every call, cached or not,
    /// first checks that the source is unchanged.
    ///
    /// # Errors
    ///
    /// A source change since open, cancellation, or a core-properties part
    /// the reader rejects.
    pub fn metadata(&self) -> Result<Option<Metadata>> {
        self.finish(|| {
            self.check_owner()?;
            if let Some(cached) = self.0.metadata.get() {
                return Ok(cached.clone());
            }
            let PptxOwner::Source(presentation) = &self.0.owner else {
                // The eager owner filled the cell at open.
                return Ok(None);
            };
            // A failed read is not cached, so a caller can retry. The repairs
            // this read applies are reported by `tolerance_report`.
            let metadata = presentation
                .properties_with_tolerance(&mut pptx::ToleranceReport::default())?
                .unwrap_or_default();
            let metadata = crate::format::metadata::with_source_app_props(
                metadata,
                presentation.source_backed_package(),
            );
            let metadata = Some(metadata).filter(Metadata::has_data);
            let _ = self.0.metadata.set(metadata.clone());
            Ok(metadata)
        })
    }

    /// Every defect the reader repaired: the open-time report, plus (source
    /// owner) the core-properties repairs, plus the repairs of reading every
    /// slide's text.
    ///
    /// # Errors
    ///
    /// A source change since open, cancellation, or a part the reader
    /// rejects.
    pub fn tolerance_report(&self) -> Result<pptx::ToleranceReport> {
        self.finish(|| match &self.0.owner {
            PptxOwner::Source(presentation) => {
                self.check_owner()?;
                let mut report = presentation.tolerance_report().clone();
                presentation.properties_with_tolerance(&mut report)?;
                if let Some(revision) = &self.0.revision {
                    let revised = revision.presentation()?;
                    for position in 0..revised.slide_count()? {
                        revised.slide(position)?.text_with_tolerance(&mut report)?;
                    }
                } else {
                    for slide in presentation.slides() {
                        slide.text_with_tolerance(&mut report)?;
                    }
                }
                self.check_owner()?;
                Ok(report)
            },
            PptxOwner::Eager(package) => {
                let mut report = package.tolerance_report().clone();
                for slide in package.presentation()?.slides()? {
                    slide.text_with_tolerance(&mut report)?;
                }
                Ok(report)
            },
        })
    }

    /// Share an immutable native owner for editing without consuming readers.
    /// Successful source promotion reuses the validated OPC catalog. Failures
    /// are retryable; cached results still enforce freshness and execution.
    pub(crate) fn editable(&self) -> Result<Editable> {
        self.editable_owner()
    }

    /// The cells of the table at scene position `frame` of slide `slide`,
    /// read once per handle.
    fn table_cells(
        &self,
        slide: usize,
        frame: usize,
        read: impl FnOnce() -> Result<Option<Arc<write::coalesce::Cells>>>,
    ) -> Result<Option<Arc<write::coalesce::Cells>>> {
        let mut cached = self
            .0
            .cells
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        if let Some((at_slide, at_frame, cells)) = cached.as_ref()
            && (*at_slide, *at_frame) == (slide, frame)
        {
            return Ok(Some(Arc::clone(cells)));
        }
        let cells = read()?;
        *cached = cells
            .as_ref()
            .map(|cells| (slide, frame, Arc::clone(cells)));
        Ok(cells)
    }

    /// The notes body of slide `slide` for coalesced notes plans, read once
    /// per handle.
    fn notes_body(
        &self,
        slide: usize,
        read: impl FnOnce() -> Result<write::coalesce::NotesBody>,
    ) -> Result<write::coalesce::NotesBody> {
        let mut cached = self
            .0
            .notes
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        if let Some((at_slide, body)) = cached.as_ref()
            && *at_slide == slide
        {
            return Ok(body.clone());
        }
        let body = read()?;
        *cached = Some((slide, body.clone()));
        Ok(body)
    }

    /// Whether [`Self::editable_owner`] hands out the eager package:
    /// coalesced notes formatting needs the eager editor.
    fn edits_eagerly(&self) -> bool {
        self.0.revision.is_none()
            && (matches!(self.0.owner, PptxOwner::Eager(_))
                || self.0.signature() == Signature::RemovalAuthorized)
    }

    /// Acquire the retained owner for an immediately following native edit.
    /// The caller must construct that edit even for an empty/no-op request:
    /// it performs encryption and strict graph admission exactly once.
    fn editable_owner(&self) -> Result<Editable> {
        if self.0.signature() == Signature::Signed {
            return Err(signature::refusal(FileFormat::Pptx));
        }
        self.editable_owner_after_source_check(false)
    }

    /// Acquire the retained owner for a setter that may prove an exact
    /// signed no-op. A changed result is rejected by the setter commit fence;
    /// this helper only lets the native editor establish whether the request
    /// changed the package at all.
    pub(crate) fn editable_owner_for_write(&self) -> Result<Editable> {
        if self.0.signature() == Signature::Signed && !self.0.retain_source {
            return Err(source_not_retained());
        }
        self.editable_owner_after_source_check(self.0.signature() == Signature::Signed)
    }

    /// Return the original native owner for a canonical signed no-op patch.
    /// Changed writes use the unsigned promotion above; the identity patch
    /// must retain the signature parts and exact source binding.
    pub(crate) fn original_owner_for_noop(&self) -> Result<Editable> {
        if !self.0.retain_source {
            return Err(source_not_retained());
        }
        self.check_source_for_replay()?;
        match &self.0.owner {
            PptxOwner::Source(presentation) => {
                pptx::source::Package::from_presentation(presentation)
                    .map(Editable::Source)
                    .map_err(Error::from)
            },
            PptxOwner::Eager(package) => Ok(Editable::Eager(Arc::clone(package))),
        }
    }

    fn editable_owner_after_source_check(&self, allow_signed: bool) -> Result<Editable> {
        if !self.0.retain_source {
            return Err(source_not_retained());
        }
        if allow_signed {
            self.check_source_for_replay()?;
        } else {
            self.check_source()?;
        }
        // Signed writes are staged on a private unsigned package so a
        // transaction can prove a cancellation (change, then restore) before
        // the publication fence decides whether the final result is allowed.
        // The canonical exact no-op path still calls
        // `original_owner_for_noop`, which is rooted in the signed source;
        // a genuinely changed result is rejected by the caller's signature
        // fence and can never publish this staging copy as signed output.
        if matches!(
            self.0.signature(),
            Signature::Signed | Signature::RemovalAuthorized
        ) {
            return self.promote_unsigned().map(Editable::Eager);
        }
        if let Some(revision) = &self.0.revision {
            return self.finish(|| Ok(Editable::Source(revision.clone())));
        }
        match &self.0.owner {
            PptxOwner::Source(presentation) => {
                let cache = self.0.promotion.get_or_init(|| Mutex::new(None));
                let mut cached = cache
                    .lock()
                    .unwrap_or_else(std::sync::PoisonError::into_inner);
                if let Some(package) = cached.as_ref() {
                    return self.finish(|| Ok(Editable::Source(package.clone())));
                }
                let package = self.finish(|| {
                    if self.0.one_shot.is_none() && self.origin().is_some() {
                        return Ok(pptx::source::Package::from_retained_presentation(
                            presentation,
                        )?);
                    }
                    pptx::source::Package::from_presentation(presentation).map_err(Error::from)
                })?;
                *cached = Some(package.clone());
                if let Err(error) = self.check_owner() {
                    *cached = None;
                    return Err(error);
                }
                Ok(Editable::Source(package))
            },
            PptxOwner::Eager(package) => Ok(Editable::Eager(Arc::clone(package))),
        }
    }

    fn promote_unsigned(&self) -> Result<Arc<pptx::Package>> {
        let cache = self.0.unsigned_promotion.get_or_init(|| Mutex::new(None));
        let mut cached = cache
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        if let Some(package) = cached.as_ref() {
            return self.finish(|| Ok(Arc::clone(package)));
        }
        let package = self.finish(|| self.unsigned_package()).map(Arc::new)?;
        *cached = Some(Arc::clone(&package));
        if let Err(error) = self.check_owner() {
            *cached = None;
            return Err(error);
        }
        Ok(package)
    }

    /// Return the validated eager catalog, filling the shared cache once.
    fn eager_catalog(&self, package: &pptx::Package) -> Result<&[EagerSlide]> {
        if let Some(catalog) = self.0.eager_catalog.get() {
            return Ok(catalog);
        }
        let presentation = package.presentation()?;
        let references = presentation.slide_references()?;
        let relationships = presentation.part().part().rels();
        let mut catalog = Vec::new();
        catalog
            .try_reserve_exact(references.len())
            .map_err(|source| {
                Error::from(litchi_core::Error::Allocation {
                    resource: "PPTX eager slide catalog",
                    source,
                })
                .with_format(FileFormat::Pptx)
            })?;
        for reference in references {
            let relationship = relationships
                .get(reference.relationship_id())
                .ok_or_else(|| {
                    Error::from(pptx::Error::Relationship(
                        "validated eager slide catalog lost its relationship".into(),
                    ))
                })?;
            let target = relationship
                .target_partname()
                .map_err(pptx::Error::from)
                .map_err(Error::from)?;
            catalog.push(EagerSlide {
                id: reference.id(),
                target,
            });
        }
        Ok(self.0.eager_catalog.get_or_init(|| catalog.into()))
    }

    /// An owning copy of the presentation whose signature the leaf removed
    /// explicitly ([`pptx::Package::unsign`]).
    fn unsigned_package(&self) -> Result<pptx::Package> {
        let mut package = match &self.0.owner {
            PptxOwner::Source(presentation) => pptx::Package::from_opc_package(
                presentation
                    .source_backed_package()
                    .to_opc_package_preserving_source()?,
            )?,
            PptxOwner::Eager(package) => {
                // A copy of the graph would drop the encryption profile the
                // eager owner keeps, and the leaf refuses to mutate a package
                // it decrypted; refuse rather than publish it in the clear.
                #[cfg(feature = "encryption")]
                if package.encryption().is_some() {
                    return Err(Error::new(
                        crate::Code::UnsupportedCapability,
                        "an unlocked encrypted PPTX presentation cannot be edited, signed or not",
                    )
                    .with_format(FileFormat::Pptx));
                }
                pptx::Package::from_opc_package(package.opc()?.clone())?
            },
        };
        package = package.unsign()?;
        Ok(package)
    }
}

impl fmt::Debug for Pptx {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Pptx")
            .field("source_backed", &self.is_source_backed())
            .field("retain_source", &self.0.retain_source)
            .finish_non_exhaustive()
    }
}

fn eager_slide<'a>(
    owner: &Pptx,
    package: &'a pptx::Package,
    position: usize,
) -> Result<Option<pptx::slide::Slide<'a>>> {
    let Some(part) = eager_slide_part(owner, package, position)? else {
        return Ok(None);
    };
    part.slide().map(Some)
}

/// The slide part at `position` of an eager package, not yet read as a
/// slide: its decoded payload, whose identity keys the eager scene cache,
/// is known first, so a cached scene is found without reading the part.
pub(super) struct EagerSlidePart<'a> {
    opc: &'a litchi_opc::OpcPackage,
    part: &'a dyn litchi_opc::part::Part,
    /// `None` for a payload that is not decoded and shared (the slide is
    /// then read as before, without the cache).
    pub(super) payload: Option<Arc<Vec<u8>>>,
}

impl<'a> EagerSlidePart<'a> {
    /// Reads the part as a slide.
    pub(super) fn slide(self) -> Result<pptx::slide::Slide<'a>> {
        let part = pptx::parts::SlidePart::from_part(self.part)?;
        Ok(pptx::slide::Slide::new(self.opc, part))
    }
}

/// The slide part at `position`, or `None` past the catalog end.
fn eager_slide_part<'a>(
    owner: &Pptx,
    package: &'a pptx::Package,
    position: usize,
) -> Result<Option<EagerSlidePart<'a>>> {
    let Some(target) = owner
        .eager_catalog(package)?
        .get(position)
        .map(|slide| &slide.target)
    else {
        return Ok(None);
    };
    let opc = package.opc()?;
    let part = opc.get_part(target).map_err(pptx::Error::from)?;
    let payload = part.ensure_payload().ok().and_then(|()| {
        let payload = part.blob_arc();
        std::ptr::eq(payload.as_slice(), part.blob()).then_some(payload)
    });
    Ok(Some(EagerSlidePart { opc, part, payload }))
}

fn reserve_slide_catalog(capacity: usize) -> Result<Vec<SlideDescriptor>> {
    let mut descriptors = Vec::new();
    descriptors.try_reserve_exact(capacity).map_err(|source| {
        Error::from(litchi_core::Error::Allocation {
            resource: "PPTX slide descriptors",
            source,
        })
        .with_format(FileFormat::Pptx)
    })?;
    Ok(descriptors)
}

fn source_not_retained() -> Error {
    Error::new(
        crate::Code::UnsupportedCapability,
        "the presentation was opened without retaining its source, so it cannot be edited",
    )
    .with_format(FileFormat::Pptx)
    .with_suggestion("open it again with `OpenOptions::retain_source(true)`")
}

#[cfg(test)]
mod table_batch_tests;
#[cfg(test)]
mod tests;
