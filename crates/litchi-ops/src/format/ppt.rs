//! Handle for PowerPoint binary (`.ppt`) inputs.
//!
//! The facade reaches the PPT reader by two routes, and the handle has one
//! crate-internal constructor for each:
//!
//! - the filesystem route, where detection opened a positional
//!   [`SourceBackedPackage`] over the file (`Ppt::from_source_package`);
//! - the byte route, where detection parsed the input into an in-memory
//!   [`OleFile`] (`Ppt::from_ole_file`).
//!
//! Both retain the canonical immutable PPT owner and its owned presentation
//! projection. The native owner preserves the original CFB index and source,
//! so the first edit starts from it without reopening it.
//!
//! Paragraph paths follow native paragraph marks. In a shape containing
//! `\rFirst\rSecond`, `paragraph[1]` is empty and `paragraph[2]` contains
//! `First`. This rule also applies to runs, formatting and replacement.
//! Aggregate text remains trimmed. Without a leading blank, existing
//! addresses stay unchanged, including any suppressed trailing marks.
//! Replacing a paragraph retains the unselected marks in the text atom.

use std::io::{Cursor, Write};
use std::mem::size_of;
use std::sync::Arc;

use litchi_cfb::OleFile;
use litchi_core::{FileFormat, Metadata};
use litchi_ppt::{Package, SourceBackedPackage, SourceLimits};

use super::LegacyOpen;
use super::signature::{self, Opened, Signature};
use crate::Code;
use crate::node::spec::{GapSpec, PropSpec, Subject};
use crate::{OpenOptions, Result};

mod animation;
mod chart;
mod children;
mod elements;
pub(crate) mod layout;
mod legacy;
mod metadata;
mod nav;
pub(crate) mod node;
mod spec;
pub(crate) mod styles;
mod views;
pub(crate) mod write;

pub(crate) use children::{Children, is_connector};
pub(crate) use nav::Nav;
pub use node::Node;
pub(crate) use node::Props;
use spec::{
    CELL_CAPABILITY_PROPS, COMMENT_CAPABILITY_PROPS, EQUATION_CAPABILITY_PROPS,
    HYPERLINK_CAPABILITY_PROPS, NOTES_CAPABILITY_PROPS, PARAGRAPH_CAPABILITY_PROPS,
    PLACEHOLDER_CAPABILITY_PROPS, RUN_CAPABILITY_PROPS, SHAPE_CAPABILITY_PROPS,
    SLIDE_CAPABILITY_PROPS,
};
pub(crate) use spec::{SPEC, legacy_props};

pub(crate) static CONNECTOR_ALIASES: &[crate::registry::PropAlias] =
    &spec::CONNECTOR_FRAME.prop_aliases();
pub(crate) static PICTURE_ALIASES: &[crate::registry::PropAlias] =
    &spec::PICTURE_WRITE_TABLE.prop_aliases();
pub(crate) static TABLE_ALIASES: &[crate::registry::PropAlias] = &spec::TABLE_FRAME.prop_aliases();
pub(crate) static CHART_ALIASES: &[crate::registry::PropAlias] = &spec::CHART_FRAME.prop_aliases();

/// PPT elements the unified `set` verb writes.
pub(crate) const SETTABLE: &[&str] = &[
    "presentation",
    "theme",
    "slideMaster",
    "table",
    "group",
    "connector",
    "chart",
    "ole",
    "video",
    "audio",
    "media",
    "slide",
    "shape",
    "placeholder",
    "picture",
    "notes",
    "paragraph",
    "comment",
    "tr",
    "tc",
    "hyperlink",
    "run",
    // Equation content, with its preview picture.
    #[cfg(feature = "equation")]
    "equation",
];

/// PPT elements the unified `add` verb creates.
pub(crate) const ADDABLE: &[&str] = &[
    "table",
    "paragraph",
    "run",
    "connector",
    "slide",
    "shape",
    "comment",
    "hyperlink",
    #[cfg(feature = "equation")]
    "equation",
    "tr",
    "col",
    "notes",
];

/// PPT elements the unified `remove` verb deletes.
pub(crate) const REMOVABLE: &[&str] = &[
    "connector",
    "ole",
    "chart",
    "audio",
    "video",
    "media",
    "shape",
    "slide",
    "comment",
    "hyperlink",
    #[cfg(feature = "equation")]
    "equation",
    "tr",
    "col",
    "notes",
];

/// The capability property table of one PPT element, where its write
/// registry differs from its read table.
pub(crate) fn capability_props(name: &str) -> Option<&'static [PropSpec]> {
    Some(match name {
        "table" => const { &spec::TABLE_FRAME.readable() },
        "group" => spec::GROUP_CAPABILITY_PROPS,
        "connector" => const { &spec::CONNECTOR_FRAME.readable() },
        "chart" => const { &spec::CHART_FRAME.readable() },
        "ole" => const { &spec::OLE_FRAME.readable() },
        "video" => const { &spec::MEDIA_FRAME.readable() },
        "audio" => const { &spec::MEDIA_FRAME.readable() },
        "media" => const { &spec::MEDIA_FRAME.readable() },
        "shape" => SHAPE_CAPABILITY_PROPS,
        "picture" => spec::PICTURE_CAPABILITY_PROPS,
        "placeholder" => PLACEHOLDER_CAPABILITY_PROPS,
        "slide" => SLIDE_CAPABILITY_PROPS,
        "notes" => NOTES_CAPABILITY_PROPS,
        "paragraph" => PARAGRAPH_CAPABILITY_PROPS,
        "comment" => COMMENT_CAPABILITY_PROPS,
        "tr" => const { &spec::ROW_WRITE_TABLE.readable() },
        "col" => const { &spec::COLUMN_WRITE_TABLE.readable() },
        "tc" => CELL_CAPABILITY_PROPS,
        "hyperlink" => HYPERLINK_CAPABILITY_PROPS,
        "run" => RUN_CAPABILITY_PROPS,
        "equation" => EQUATION_CAPABILITY_PROPS,
        _ => return None,
    })
}

const fn stacking_gap(element: &'static str) -> GapSpec {
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element,
            context: "stacking-order",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Set zorder separately on one top-level drawing object",
        reason: "The stacking position counts all top-level shapes, starting at one at the back. Moving a shape can change its path. Missing picture previews or ambiguous drawing records prevent safe positioning.",
    }
}

/// Operation gaps of the PPT write surface, listed in `capabilities()`.
pub(crate) const WRITE_GAPS: &[GapSpec] = &[
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "slide",
            context: "title-placeholder",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Set title separately using one nonempty line without outer whitespace",
        reason: "Changing the title requires an exclusive first outline body matching its placeholder, layout, master and text role. Inline titles return unsupported_property. Title text must fit 65,534 encoded bytes or 32,767 UTF-16 units.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "slide",
            context: "background-fill",
        },
        code: Code::UnsupportedProperty,
        follow_up: "Use a direct fill on a page with a unique background rectangle",
        reason: "Reads show the local paint. A change to the visible fill overrides master background inheritance. Use none to follow the master again.",
    },
    stacking_gap("shape"),
    stacking_gap("placeholder"),
    stacking_gap("picture"),
    stacking_gap("table"),
    stacking_gap("chart"),
    stacking_gap("group"),
    stacking_gap("connector"),
    stacking_gap("ole"),
    stacking_gap("video"),
    stacking_gap("audio"),
    stacking_gap("media"),
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "notes",
            context: "notes-page",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Supply one nonempty text line without surrounding whitespace",
        reason: "A new notes page needs an existing notes master, an unused notes identifier and at most 32,767 UTF-16 units. Use set for an existing page. A newly attached notes page supports in-memory undo only.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "notes",
            context: "notes-page",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Select one notes page",
        reason: "A page with a shared or unresolved slide reference cannot be detached. Removing the reference retains the original revision history.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "slide",
            context: "layout-inheritance",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Use a compatible layout and a masterId from this presentation",
        reason: "Layout changes keep existing shapes in place. Positioned placeholders must fit the new layout and inherited shapes need matching master placeholders. Slides with a PowerPoint 2007 layout binding require editing in PowerPoint.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "slide",
            context: "layout-placeholders",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Use a binary layout name, type or number with matching master placeholders",
        reason: "Title and text default to Title and Content. A slide without content defaults to Blank. Use duplicateFrom alone to copy a self-contained slide.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "paragraph",
            context: "shared-text-ruler",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Set marginLeft and indent on the containing shape to update all paragraphs",
        reason: "A ruler edit requires a nonempty text body. A PPT text ruler stores one margin and first-line position per level. A paragraph cannot change offsets shared with unselected paragraphs. Both the margin and the resulting first-line position must fit nonnegative native coordinates.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "presentation",
            context: "print-options-creation",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Set all five properties together to create print settings",
        reason: "A presentation without a PrintOptionsAtom needs print.what, print.colorMode, print.hiddenSlides, print.scaleToFitPaper and print.frameSlides in one set. Existing settings accept individual changes.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "presentation",
            context: "metadata-and-preferences",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Use separate set operations in one transaction",
        reason: "OLE metadata and slide dimensions, print or slide show preferences have separate native owners and cannot be set in the same operation.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "picture",
            context: "media-frame-name",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Set the description with alt",
        reason: "Media frame names are replaced on import, including when selected as pictures.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "ole",
            context: "object-storage",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT OLE object writes",
        reason: "embedding an OLE object needs a new ExOleObjStg storage, an ExOleEmbedContainer and a picture frame with its preview; existing OLE frame bounds can be edited separately",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "ole",
            context: "object-storage",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT OLE object writes",
        reason: "the native writer can move the OLE picture frame but cannot replace its embedded object",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "media",
            context: "media-objects",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT media writes",
        reason: "a movie or sound needs an external-media object, its sound collection entry and a media picture frame; the native writer can move existing media frames",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "media",
            context: "media-objects",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT media writes",
        reason: "the media element edits frame bounds; playback settings require the external media record",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "theme",
            context: "theme-package",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT theme writes",
        reason: "editing legacy colors requires a deck without embedded round-trip themes or color mappings",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "chart",
            context: "graph-object",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT chart series and axes",
        reason: "Only standalone Microsoft Graph chart settings can change. The slide preview stays unchanged until the object is refreshed. Excel and package charts, shared objects and series data cannot be edited.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "run",
            context: "text-positions",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT run and line-break insertion and removal",
        reason: "removing a run changes the text length that the body's position-dependent records hold",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "linebreak",
            context: "text-positions",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT run and line-break insertion and removal",
        reason: "a line break is a vertical-tab character of the text atom; inserting one changes the text length that the body's position-dependent records hold",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "tr",
            context: "table-layout",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Insert at a grid edge outside merged cells",
        reason: "The table needs a top-level rectangular grid, independent shapes and room in its drawing cluster. Insertion cannot split a merged cell.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "col",
            context: "table-layout",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Insert at a grid edge outside merged cells",
        reason: "The table needs a top-level rectangular grid, independent shapes and room in its drawing cluster. Insertion cannot split a merged cell.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "tr",
            context: "table-layout",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Select a single row or column that leaves a visible grid",
        reason: "Each remaining row and column needs a visible cell origin. Dependent records and ambiguous merges prevent removal.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "col",
            context: "table-layout",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Select a single row or column that leaves a visible grid",
        reason: "Each remaining row and column needs a visible cell origin. Dependent records and ambiguous merges prevent removal.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "tc",
            context: "table-merge",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Set rowspan and colspan on one top-left cell",
        reason: "Merging requires empty covered cells in a plain rectangular table. Each grid edge must remain identifiable. Set content and formatting separately.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "tc",
            context: "native-cell-text",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT nested tables and rich cell text",
        reason: "cell text follows the shape-text closure rules (formatting runs follow the minimal edit of the text, and a changed length refuses where it would cut a field, bookmark or hyperlink range); tables inside groups and merged-away cells are refused",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "get",
            element: "metadata",
            context: "path-read",
        },
        code: Code::UnsupportedCapability,
        follow_up: "File::metadata(); /metadata node reads with the shared metadata vocabulary",
        reason: "`set(\"/metadata\", ..)` writes the OLE document properties (root-metadata keys and custom.<name>); the path is set-only, and reads go through File::metadata()",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "slide",
            context: "native-slide-dependencies",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT dependency-preserving slide removal",
        reason: "slide removal requires native closure admission; unsupported dependent records refuse atomically",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "slide",
            context: "native-visibility-record",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Use one valid timing record per slide",
        reason: "Missing slide timing is created when needed. Duplicate or malformed timing records cannot be edited. A speed requires a transition effect.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "shape",
            context: "native-shape-preservation",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT nested shape and dependent text edits",
        reason: "Text and character formatting require an editable top-level text body. A text replacement that would cut a field, bookmark or interaction range is refused. Frame bounds require an editable client anchor.",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "batch",
            element: "presentation",
            context: "native-write-coalescing",
        },
        code: Code::UnsupportedCapability,
        follow_up: "PPT broader native edit runs and performance qualification",
        reason: "distinct direct shape text/geometry sets share native transactions; selectors, repeated shapes, reads and structural edits close the run; broader coalescing and frozen-harness qualification remain open",
    },
];

pub(crate) use views::{Json as ViewJson, view_json, view_to};
pub(crate) use write::WriteCommit;

/// An opened legacy PowerPoint (`.ppt`) presentation.
///
/// One `Arc` wide: cloning is one atomic increment, and the handle is
/// `Send + Sync`. Reads go to the presentation reader built at open. The
/// handle retains an edit source unless [`OpenOptions::retain_source`] is false.
/// Positional reads retain their source for lazy payloads and freshness checks
/// even when editing is disabled.
#[derive(Clone)]
pub struct Ppt(Arc<Opened<PptState>>);

struct PptState {
    theme: std::sync::OnceLock<Result<Option<Arc<litchi_ppt::theme::Theme>>>>,
    styles: node::visual::SlideStyles,
    /// The reader every read goes through, built at open exactly as the
    /// facade builds it.
    presentation: PptReader,
    /// The OLE property-set projection, read at open as the facade reads it:
    /// `None` when the streams are absent or empty, and the native error when
    /// a stream cannot be read; see [`Ppt::metadata`].
    metadata: Result<Option<Metadata>>,
    /// The source limits the reader was built under, inherited by editors.
    source_limits: SourceLimits,
    /// Whether the opened package carries password-to-open encryption.  This
    /// survives an explicit source release so capabilities and publication
    /// keep the protection policy visible without retaining the source owner.
    encrypted: bool,
    /// The source an editor is built from.
    owner: PptOwner,
}

/// The two readers of [`Ppt`].
enum PptReader {
    /// A `PowerPoint` 97 or later presentation.
    Native(litchi_ppt::Presentation),
    /// A read-only `PowerPoint` 95 or `PowerPoint` 4.0 presentation, which
    /// retains its exact source for byte-identical publication.
    PowerPoint95(litchi_ppt::powerpoint95::Presentation),
}

/// The source states of [`Ppt`].
enum PptOwner {
    /// Filesystem route: the positional package detection opened.
    Source(Package),
    /// Byte route: the input bytes and the CFB index detection built, sealed
    /// together.
    Eager(Package),
    /// Edit ownership was released after open (`retain_source(false)`).
    Released,
    /// A `PowerPoint` 95 presentation: no editor exists, and publication
    /// writes the exact source the reader retains.
    PowerPoint95,
}

const _: () = {
    const fn assert_handle<T: Send + Sync + Clone>() {}
    assert_handle::<Ppt>();
    assert!(size_of::<Ppt>() == size_of::<usize>());
};

/// The typed refusal of `operation` when `file`, or the file a signature
/// wraps, is a read-only `PowerPoint` 95 presentation.
pub(crate) fn powerpoint95_refusal(file: &crate::File, operation: &str) -> Option<crate::Error> {
    let file = match file {
        crate::File::Signed(signed) => signed.file(),
        file => file,
    };
    match file {
        crate::File::Ppt(handle) if handle.powerpoint95().is_some() => {
            Some(handle.powerpoint95_refusal(operation))
        },
        _ => None,
    }
}

/// Whether the PowerPoint reader refused an encrypted presentation for want
/// of a password, which makes the input a [`Locked`](crate::Locked) file.
///
/// PowerPoint's only password-to-open scheme is RC4 `CryptoAPI` ([MS-PPT]
/// 2.3.7). A reader built without its `encryption` feature cannot decrypt,
/// and reports that scheme as an unsupported encryption rather than asking
/// for a password; in a build without this crate's `encryption` feature that
/// refusal also means "encrypted". With the feature, the reader asks for the
/// password, and an unsupported encryption is a scheme it cannot decrypt.
pub(crate) fn password_required(error: &litchi_ppt::Error) -> bool {
    match error {
        litchi_ppt::Error::PasswordRequired => true,
        #[cfg(not(feature = "encryption"))]
        litchi_ppt::Error::UnsupportedEncryption(litchi_ppt::EncryptionKind::CryptoApi) => true,
        _ => false,
    }
}

/// The OLE property-set projection a handle reports: `None` when the
/// streams are absent or empty, and the native error, typed, when a stream
/// cannot be read.
fn native_metadata(package: &Package) -> Result<Option<Metadata>> {
    package
        .metadata()
        .map(|metadata| Some(metadata).filter(Metadata::has_data))
        .map_err(|error| crate::Error::from(error).with_format(FileFormat::Ppt))
}

impl Ppt {
    /// Create and adopt a blank legacy PowerPoint package directly through
    /// the native builder. The facade does not serialize and reopen the
    /// package, so the returned handle owns the same canonical package that
    /// the builder produced.
    pub(crate) fn create(options: &crate::CreateOptions) -> Result<Self> {
        use crate::create::{Conformance, Flavor};
        use crate::error::{Code, Error};

        let refusal = if options.flavor_value() != Flavor::Document {
            Some((
                "the PPT creator does not author template presentations",
                "use Flavor::Document; template authoring is not integrated",
            ))
        } else if options.conformance_value() == Conformance::Strict {
            Some((
                "legacy PPT does not support OOXML Strict conformance",
                "use Conformance::Transitional; Strict authoring is not integrated",
            ))
        } else {
            None
        };
        if let Some((message, suggestion)) = refusal {
            return Err(Error::new(Code::UnsupportedCapability, message)
                .with_format(FileFormat::Ppt)
                .with_suggestion(suggestion));
        }

        let package = match options.metadata_value() {
            Some(metadata) => metadata::create(metadata)?,
            None => Package::new()?,
        };
        Self::from_package(package)
    }

    /// Adopt a newly built canonical package as an eager, editable handle.
    fn from_package(package: Package) -> Result<Self> {
        Ok(Self(Opened::new(Self::eager_state(package)?)))
    }

    fn eager_state(package: Package) -> Result<PptState> {
        let presentation = package.presentation()?;
        let metadata = native_metadata(&package);
        let source_limits = package.source_limits();
        let encrypted = package.is_encrypted();
        Ok(PptState {
            theme: Default::default(),
            styles: Default::default(),
            presentation: PptReader::Native(presentation),
            metadata,
            source_limits,
            encrypted,
            owner: PptOwner::Eager(package),
        })
    }

    /// Whether this handle retains an edit source, without reading any payload.
    pub(crate) fn retains_source(&self) -> bool {
        !matches!(self.0.owner, PptOwner::Released)
    }

    /// Whether two handles retain the same immutable source snapshot.
    pub(crate) fn same_snapshot(&self, other: &Self) -> bool {
        Arc::ptr_eq(&self.0, &other.0)
    }

    #[cfg(feature = "conversion")]
    pub(crate) fn conversion_package(&self) -> Option<litchi_convert::opened::Package<'_>> {
        if self.signature() != Signature::Unsigned
            || self.is_encrypted()
            || self.0.source_limits != Default::default()
        {
            return None;
        }
        match &self.0.owner {
            PptOwner::Source(p) | PptOwner::Eager(p)
                if p.leniency() == litchi_ppt::Leniency::default() =>
            {
                Some(litchi_convert::opened::Package::Ppt(p))
            },
            PptOwner::PowerPoint95 => self
                .powerpoint95()
                .map(litchi_convert::opened::Package::PowerPoint95),
            _ => None,
        }
    }

    /// The retained compound-file length, when an edit owner exists. This
    /// O(1) lower bound is checked before private native-editor allocation;
    /// the exact before/after patch remains the hard post-commit charge.
    pub(crate) fn retained_source_len(&self) -> Option<usize> {
        match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => {
                Some(usize::try_from(package.shared_ole_file().file_size()).unwrap_or(usize::MAX))
            },
            PptOwner::Released => None,
            PptOwner::PowerPoint95 => self.powerpoint95().map(|presentation| {
                usize::try_from(presentation.shared_ole_file().file_size()).unwrap_or(usize::MAX)
            }),
        }
    }

    /// Check the retained source and native edit handoff before a PPT edit
    /// copies the CFB source or builds its immutable slide snapshot. The
    /// exact patch charge remains authoritative after commit.
    pub(crate) fn preflight_snapshot_bytes(&self, maximum: usize, additional: usize) -> Result<()> {
        let source = self.retained_source_len().unwrap_or(0);
        let observed = source
            .saturating_mul(2)
            .saturating_add(size_of::<litchi_ppt::Patch>())
            .saturating_add(size_of::<litchi_ppt::package::edit::Edit>())
            .saturating_add(additional);
        if observed > maximum {
            return Err(crate::transaction::Error::Limit {
                kind: crate::transaction::LimitKind::SnapshotBytes,
                observed,
                maximum,
            }
            .into());
        }
        Ok(())
    }

    /// Admit a primary native PPT edit under the signature, encryption and
    /// source-retention policy shared by the other native formats.
    pub(crate) fn admit_edit(&self) -> Result<()> {
        self.check_source()?;
        self.refuse_powerpoint95("editing")?;
        if self.is_encrypted() {
            return Err(litchi_ppt::Error::EncryptionPolicy.into());
        }
        if self.signature() == Signature::Signed {
            return Err(signature::refusal(FileFormat::Ppt));
        }
        if !self.retains_source() {
            return Err(crate::Error::new(
                Code::UnsupportedCapability,
                "the PPT source was released before editing",
            )
            .with_format(FileFormat::Ppt)
            .with_suggestion(
                "reopen the presentation without `OpenOptions::retain_source(false)`",
            ));
        }
        Ok(())
    }

    /// Admit a native edit that may still prove an exact signed no-op. A
    /// changed package is rejected by the publication fence, while encrypted
    /// and released owners remain protected before staging.
    pub(crate) fn admit_edit_for_write(&self) -> Result<()> {
        self.check_source_for_write()?;
        if self.is_encrypted() {
            return Err(litchi_ppt::Error::EncryptionPolicy.into());
        }
        if !self.retains_source() {
            return Err(crate::Error::new(
                Code::UnsupportedCapability,
                "the PPT source was released before editing",
            )
            .with_format(FileFormat::Ppt)
            .with_suggestion(
                "reopen the presentation without `OpenOptions::retain_source(false)`",
            ));
        }
        Ok(())
    }

    /// Return the native package that may receive one immutable edit.
    /// Authorized signature removal starts from an unsigned copy of the exact
    /// retained CFB artifact.
    pub(crate) fn editable_package(&self) -> Result<Package> {
        self.admit_edit()?;
        let package = match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => package,
            PptOwner::Released | PptOwner::PowerPoint95 => {
                unreachable!("admit_edit checks source retention and the reader")
            },
        };
        if self.signature() == Signature::RemovalAuthorized {
            let bytes = signature::unsign_compound_file(
                package.to_encrypted_bytes()?,
                litchi_sign::cfb::Format::Ppt,
            )?;
            return Ok(Package::from_bytes_with_options(
                &bytes,
                litchi_ppt::OpenOptions::new()
                    .source_limits(self.0.source_limits)
                    .leniency(package.leniency()),
            )?);
        }
        Ok(package.clone())
    }

    /// Return the retained package for a setter that may prove an exact
    /// signed no-op. Removal-authorized handles use the explicit unsigned
    /// copy; signed handles retain the original package until publication
    /// proves that the native patch is unchanged.
    pub(crate) fn editable_package_for_write(&self) -> Result<Package> {
        self.admit_edit_for_write()?;
        let package = match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => package,
            PptOwner::Released | PptOwner::PowerPoint95 => {
                unreachable!("admit_edit_for_write checks source retention and the reader")
            },
        };
        if matches!(
            self.signature(),
            Signature::Signed | Signature::RemovalAuthorized
        ) {
            let bytes = signature::unsign_compound_file(
                package.to_encrypted_bytes()?,
                litchi_sign::cfb::Format::Ppt,
            )?;
            return Ok(Package::from_bytes_with_options(
                &bytes,
                litchi_ppt::OpenOptions::new()
                    .source_limits(self.0.source_limits)
                    .leniency(package.leniency()),
            )?);
        }
        Ok(package.clone())
    }

    /// Admit the writable package against the remaining snapshot budget
    /// before signature removal or native edit capture can allocate.
    pub(crate) fn editable_package_for_write_with_snapshot_limit(
        &self,
        maximum: usize,
    ) -> Result<Package> {
        self.preflight_snapshot_bytes(maximum, 0)?;
        self.editable_package_for_write()
    }

    /// Admit an ordinary unsigned package against the remaining snapshot
    /// budget before native edit capture can allocate.
    pub(crate) fn editable_package_with_snapshot_limit(&self, maximum: usize) -> Result<Package> {
        self.preflight_snapshot_bytes(maximum, 0)?;
        self.editable_package()
    }

    /// Return the original native package for a canonical signed no-op edit.
    /// Changed writes use [`Self::editable_package_for_write`] so signature
    /// storages are removed before publication; the empty patch used for an
    /// exact cancellation must remain bound to the signed CFB bytes.
    pub(crate) fn original_package_for_noop(&self) -> Result<Package> {
        self.admit_edit_for_write()?;
        match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => Ok(package.clone()),
            PptOwner::PowerPoint95 => Err(self.powerpoint95_refusal("editing")),
            PptOwner::Released => Err(crate::Error::new(
                Code::UnsupportedCapability,
                "the PPT source was released before signed no-op replay",
            )
            .with_format(FileFormat::Ppt)
            .with_suggestion("reopen the presentation with source retention enabled")),
        }
    }

    /// Adopt a committed native package as an eager immutable handle while
    /// retaining the origin and the explicit signature transition.
    pub(crate) fn with_package(&self, package: Package) -> Result<Self> {
        Ok(Self(self.0.committed(Self::eager_state(package)?)))
    }

    /// One-shot unified PPT setter.
    pub(crate) fn set<'p, 'v>(
        &self,
        target: crate::target::TargetArg<'p>,
        props: impl crate::props::IntoProps<'v>,
    ) -> Result<WriteCommit> {
        self.set_with_limits(
            target,
            props,
            &crate::transaction::SemanticLimits::default(),
        )
    }

    /// Set PPT shape or slide properties under an explicit semantic budget.
    pub(crate) fn set_with_limits<'p, 'v>(
        &self,
        target: crate::target::TargetArg<'p>,
        props: impl crate::props::IntoProps<'v>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<WriteCommit> {
        self.set_with_snapshot_budget(target, props, limits, limits.max_snapshot_bytes(), None)
    }

    /// Set through the native writer with a caller-owned remaining snapshot
    /// budget. Transactions use this after earlier leaf commits have already
    /// consumed part of their aggregate limit.
    pub(crate) fn set_with_snapshot_budget<'p, 'v>(
        &self,
        target: crate::target::TargetArg<'p>,
        props: impl crate::props::IntoProps<'v>,
        limits: &crate::transaction::SemanticLimits,
        snapshot_budget: usize,
        pending: Option<&litchi_ppt::package::edit::SlideRemovals>,
    ) -> Result<WriteCommit> {
        self.check_source_for_write()?;
        let props = crate::Props::from_props(props)?;
        if let Some(commit) =
            write::coalesce::single_text_set(self, &target, &props, limits, snapshot_budget)
        {
            self.check_source_for_write()?;
            return self.enforce_signed_noop(Ok(commit));
        }
        let result =
            write::set_with_snapshot_budget(self, target, props, limits, snapshot_budget, pending);
        self.check_source_for_write()?;
        self.enforce_signed_noop(result)
    }

    /// Admit one direct shape path for a transaction coalescer.
    ///
    /// The coalescer deliberately accepts only an absolute ordinal path to a
    /// top-level shape or placeholder. Queries, slide targets, raw paths and
    /// every structural or content selector remain on the ordinary writer so
    /// their resolution and diagnostics retain the one-shot contract.
    pub(crate) fn shape_plan(
        &self,
        target: &crate::target::TargetArg<'_>,
        props: &crate::Props<'_>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<Option<write::coalesce::Plan>> {
        let mut scene = None;
        self.shape_plan_cached(target, props, limits, &mut scene)
            .map(|plan| plan.map(|plan| plan.with_scene(scene)))
    }

    /// Resolve one direct shape path using a caller-owned slide scene cache.
    /// A transaction run uses this form to avoid reparsing one slide for each
    /// ordinal shape in a homogeneous batch.
    pub(crate) fn shape_plan_cached(
        &self,
        target: &crate::target::TargetArg<'_>,
        props: &crate::Props<'_>,
        limits: &crate::transaction::SemanticLimits,
        scene: &mut Option<write::coalesce::SceneCache>,
    ) -> Result<Option<write::coalesce::Plan>> {
        self.check_source_for_write()?;
        let result = write::coalesce::shape_plan(self, target, props, limits, scene);
        self.check_source_for_write().and(result)
    }

    /// Insert one blank slide under the presentation root.
    pub(crate) fn add<'p, 'n>(
        &self,
        parent: crate::path::PathArg<'p>,
        node: crate::NewNode<'n>,
    ) -> Result<(WriteCommit, crate::path::Path<'static>)> {
        self.add_with_limits(parent, node, &crate::transaction::SemanticLimits::default())
    }

    /// Insert one blank slide under an explicit semantic budget.
    pub(crate) fn add_with_limits<'p, 'n>(
        &self,
        parent: crate::path::PathArg<'p>,
        node: crate::NewNode<'n>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<(WriteCommit, crate::path::Path<'static>)> {
        self.check_source_for_write()?;
        let result = write::add_with_limits(self, parent, node, limits);
        self.check_source_for_write()?;
        result.and_then(|(commit, path)| {
            self.enforce_signed_noop(Ok(commit))
                .map(|commit| (commit, path))
        })
    }

    /// Remove slides selected by a path or a scoped query through the native
    /// primary PPT transaction.
    pub(crate) fn remove<'p>(&self, target: crate::target::TargetArg<'p>) -> Result<WriteCommit> {
        self.remove_with_limits(target, &crate::transaction::SemanticLimits::default())
    }

    /// Remove slides under an explicit semantic expansion and snapshot budget.
    pub(crate) fn remove_with_limits<'p>(
        &self,
        target: crate::target::TargetArg<'p>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<WriteCommit> {
        self.remove_in_batch(target, limits, None)
    }

    pub(crate) fn remove_in_batch(
        &self,
        target: crate::TargetArg<'_>,
        limits: &crate::transaction::SemanticLimits,
        removals: Option<(&mut litchi_ppt::package::edit::SlideRemovals, usize)>,
    ) -> Result<WriteCommit> {
        self.check_source_for_write()?;
        let result = write::remove_with_limits(self, target, limits, removals);
        self.check_source_for_write()?;
        self.enforce_signed_noop(result)
    }

    /// Move one slide to a final sibling position or relative placement.
    pub(crate) fn move_to<'p, 'q>(
        &self,
        path: crate::path::PathArg<'p>,
        placement: crate::placement::Placement<'q>,
    ) -> Result<WriteCommit> {
        self.move_to_with_limits(
            path,
            placement,
            &crate::transaction::SemanticLimits::default(),
        )
    }

    /// Move one slide under an explicit semantic expansion and snapshot budget.
    pub(crate) fn move_to_with_limits<'p, 'q>(
        &self,
        path: crate::path::PathArg<'p>,
        placement: crate::placement::Placement<'q>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source_for_write()?;
        let result = write::move_to_with_limits(self, path, placement, limits);
        self.check_source_for_write()?;
        self.enforce_signed_noop(result)
    }

    /// Exchange two slides through one native primary PPT transaction.
    pub(crate) fn swap<'p, 'q>(
        &self,
        left: crate::path::PathArg<'p>,
        right: crate::path::PathArg<'q>,
    ) -> Result<WriteCommit> {
        self.swap_with_limits(left, right, &crate::transaction::SemanticLimits::default())
    }

    /// Exchange two slides under an explicit semantic expansion and snapshot budget.
    pub(crate) fn swap_with_limits<'p, 'q>(
        &self,
        left: crate::path::PathArg<'p>,
        right: crate::path::PathArg<'q>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<WriteCommit> {
        self.check_source_for_write()?;
        let result = write::swap_with_limits(self, left, right, limits);
        self.check_source_for_write()?;
        self.enforce_signed_noop(result)
    }

    fn enforce_signed_noop(&self, result: Result<WriteCommit>) -> Result<WriteCommit> {
        result.and_then(|commit| {
            if self.signature() != Signature::Signed || commit.after.same_snapshot(self) {
                Ok(commit)
            } else {
                Err(signature::refusal(FileFormat::Ppt))
            }
        })
    }

    /// Opens the presentation over the positional package filesystem
    /// detection opened (the facade's `from_native_ppt_package`).
    ///
    /// The metadata is projected through the package's shared CFB view, the
    /// reader is built, and the package is kept as the source state.
    pub(crate) fn from_source_package(
        package: SourceBackedPackage,
        options: &OpenOptions,
    ) -> Result<Self> {
        let shared = package.shared_ole_file_arc();
        if litchi_ppt::powerpoint95::Presentation::is_powerpoint95(&shared)
            || litchi_ppt::powerpoint95::Presentation::is_powerpoint40(&shared)
        {
            let native = native_options(options, None);
            return Self::from_powerpoint95(
                litchi_ppt::powerpoint95::Presentation::from_shared(shared, native)?,
                native.source_limits_value(),
            );
        }
        let package = Package::from_source(package, native_options(options, None))?;
        let presentation = package.presentation()?;
        let source_limits = package.source_limits();
        let metadata = native_metadata(&package);
        let encrypted = package.is_encrypted();
        let owner = if options.retain_source {
            PptOwner::Source(package)
        } else {
            PptOwner::Released
        };
        Ok(Self(Opened::new(PptState {
            theme: Default::default(),
            styles: Default::default(),
            presentation: PptReader::Native(presentation),
            metadata,
            source_limits,
            encrypted,
            owner,
        })))
    }

    /// Adopt a read-only `PowerPoint` 95 or `PowerPoint` 4.0 presentation
    /// (the `PowerPoint` 95 reader reads both). It keeps its source
    /// whatever [`OpenOptions::retain_source`] says: an unedited save writes
    /// those exact bytes.
    fn from_powerpoint95(
        presentation: litchi_ppt::powerpoint95::Presentation,
        source_limits: SourceLimits,
    ) -> Result<Self> {
        Ok(Self(Opened::new(PptState {
            theme: Default::default(),
            styles: Default::default(),
            presentation: PptReader::PowerPoint95(presentation),
            metadata: Ok(None),
            source_limits,
            encrypted: false,
            owner: PptOwner::PowerPoint95,
        })))
    }

    /// The `PowerPoint` 95 reader, for a `PowerPoint` 95 or `PowerPoint` 4.0
    /// presentation.
    pub(crate) fn powerpoint95(&self) -> Option<&litchi_ppt::powerpoint95::Presentation> {
        match &self.0.presentation {
            PptReader::PowerPoint95(presentation) => Some(presentation),
            PptReader::Native(_) => None,
        }
    }

    /// The typed refusal of `operation` on a `PowerPoint` 95 presentation.
    pub(crate) fn powerpoint95_refusal(&self, operation: &str) -> crate::Error {
        let version = self.powerpoint95().map_or("PowerPoint 95", |presentation| {
            presentation.version().name()
        });
        crate::Error::new(
            Code::UnsupportedCapability,
            format!("{operation} a {version} presentation is not supported; it is read-only"),
        )
        .with_format(FileFormat::Ppt)
        .with_conversion_remedy(FileFormat::Pptx)
    }

    /// Removing the signature of a `PowerPoint` 95 presentation would
    /// rewrite it, so a removal-authorized handle refuses publication; a
    /// signed handle still publishes its exact bytes.
    fn refuse_powerpoint95_signature_removal(&self) -> Result<()> {
        if self.signature() == Signature::RemovalAuthorized {
            return self.refuse_powerpoint95("removing the signature of");
        }
        Ok(())
    }

    /// Refuse `operation` on a `PowerPoint` 95 presentation.
    pub(crate) fn refuse_powerpoint95(&self, operation: &str) -> Result<()> {
        match self.powerpoint95() {
            Some(_) => Err(self.powerpoint95_refusal(operation)),
            None => Ok(()),
        }
    }

    /// Opens the presentation from the OLE file byte detection already parsed
    /// (the facade's `DetectedFormat::Ppt` arm).
    ///
    /// The PPT package adopts the parse, the metadata streams are projected,
    /// and the reader is built (with `password` when [`Locked::unlock`]
    /// supplies one). Then the parse moves into the retained source; no byte
    /// is copied and the container is not indexed again. This keeps the
    /// input alive for as long as the handle;
    /// [`OpenOptions::retain_source`]`(false)` releases it instead.
    ///
    /// An encrypted presentation opened without a password comes back as
    /// [`LegacyOpen::PasswordRequired`] with the container unchanged.
    ///
    /// [`Locked::unlock`]: crate::Locked
    pub(crate) fn from_ole_file(
        ole: OleFile<Cursor<Vec<u8>>>,
        options: &OpenOptions,
        password: Option<&str>,
    ) -> Result<LegacyOpen<Self>> {
        let native = native_options(options, password);
        let ole = match litchi_ppt::powerpoint95::Presentation::from_ole_file_if_powerpoint95(
            ole, native,
        )? {
            Ok(presentation) => {
                return Self::from_powerpoint95(presentation, native.source_limits_value())
                    .map(LegacyOpen::Opened);
            },
            Err(ole) => ole,
        };
        let ole = match litchi_ppt::powerpoint95::Presentation::from_ole_file_if_powerpoint40(
            ole, native,
        )? {
            Ok(presentation) => {
                return Self::from_powerpoint95(presentation, native.source_limits_value())
                    .map(LegacyOpen::Opened);
            },
            Err(ole) => ole,
        };
        let package = match Package::from_ole_file_or_password_required(
            ole,
            native.defer_pictures(options.retain_source),
        )? {
            Ok(package) => package,
            Err(ole) => return Ok(LegacyOpen::PasswordRequired(Box::new(ole))),
        };
        let presentation = package.presentation()?;
        let metadata = native_metadata(&package);
        let source_limits = package.source_limits();
        let encrypted = package.is_encrypted();
        let owner = if options.retain_source {
            PptOwner::Eager(package)
        } else {
            PptOwner::Released
        };
        Ok(LegacyOpen::Opened(Self(Opened::new(PptState {
            theme: Default::default(),
            styles: Default::default(),
            presentation: PptReader::Native(presentation),
            metadata,
            source_limits,
            encrypted,
            owner,
        }))))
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

    /// This handle's signature disposition.
    pub(crate) fn signature(&self) -> Signature {
        self.0.signature()
    }

    /// Attach the stable path used by `File::save` without changing the
    /// immutable presentation owner.
    pub(crate) fn with_origin(&self, origin: Option<Arc<std::path::Path>>) -> Self {
        Self(self.0.with_origin(origin))
    }

    /// Return the stable path retained by a path-backed open.
    pub(crate) fn origin(&self) -> Option<Arc<std::path::Path>> {
        self.0.origin()
    }

    /// Whether ordinary publication must preserve an encryption profile.
    pub(crate) fn is_encrypted(&self) -> bool {
        self.0.encrypted
    }

    /// Fence a source-backed owner before publication.  Eager owners use an
    /// immutable owned source and therefore have a stable revision too;
    /// released read projections deliberately have no publication owner.
    pub(crate) fn check_source(&self) -> Result<()> {
        // Every constructor obtains this presentation from the retained
        // package. They share one source identity; checking both would probe
        // the same positional source twice. A released handle retains only
        // the presentation, which remains responsible for its lazy reads.
        match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => {
                package.source_version().map(drop).map_err(Into::into)
            },
            PptOwner::Released | PptOwner::PowerPoint95 => match &self.0.presentation {
                PptReader::Native(presentation) => presentation.check_source().map_err(Into::into),
                PptReader::PowerPoint95(presentation) => {
                    presentation.check_source().map_err(Into::into)
                },
            },
        }
    }

    /// Source freshness for a mutation that may still prove an exact signed
    /// no-op. Changed native results are rejected at publication.
    pub(crate) fn check_source_for_write(&self) -> Result<()> {
        self.check_source()?;
        // Every PPT mutation starts with this fence, so it also refuses
        // every edit of a read-only PowerPoint 95 presentation.
        self.refuse_powerpoint95("editing")
    }

    /// Stream the exact native package.  A signed handle preserves the
    /// signature; only `Signed::unsign` reaches the explicit signature
    /// removal adapter.  A released source cannot publish because its edit
    /// owner was intentionally discarded at open.
    /// [`Self::write_to`] into an owned buffer: the leaf's single sized
    /// copy of the retained compound file.
    pub(crate) fn to_bytes(&self) -> Result<Vec<u8>> {
        if let Some(presentation) = self.powerpoint95() {
            self.refuse_powerpoint95_signature_removal()?;
            return Ok(presentation.to_bytes()?);
        }
        let package = match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => package,
            PptOwner::Released | PptOwner::PowerPoint95 => {
                return Err(crate::Error::new(
                    Code::UnsupportedCapability,
                    "the PPT source was released before publication",
                )
                .with_format(FileFormat::Ppt)
                .with_suggestion(
                    "reopen the presentation without `OpenOptions::retain_source(false)`",
                ));
            },
        };
        self.check_source()?;
        if self.is_encrypted() {
            return Err(litchi_ppt::Error::EncryptionPolicy.into());
        }
        let bytes = if self.signature() == Signature::RemovalAuthorized {
            signature::unsign_compound_file(
                package.to_encrypted_bytes()?,
                litchi_sign::cfb::Format::Ppt,
            )?
        } else {
            package.to_bytes()?
        };
        self.check_source()?;
        Ok(bytes)
    }

    pub(crate) fn write_to<W: Write>(&self, sink: &mut W) -> Result<()> {
        if let Some(presentation) = self.powerpoint95() {
            self.refuse_powerpoint95_signature_removal()?;
            return Ok(presentation.write_to(sink)?);
        }
        let package = match &self.0.owner {
            PptOwner::Source(package) | PptOwner::Eager(package) => package,
            PptOwner::Released | PptOwner::PowerPoint95 => {
                return Err(crate::Error::new(
                    Code::UnsupportedCapability,
                    "the PPT source was released before publication",
                )
                .with_format(FileFormat::Ppt)
                .with_suggestion(
                    "reopen the presentation without `OpenOptions::retain_source(false)`",
                ));
            },
        };
        self.check_source()?;
        if self.is_encrypted() {
            return Err(litchi_ppt::Error::EncryptionPolicy.into());
        }
        if self.signature() == Signature::RemovalAuthorized {
            let bytes = signature::unsign_compound_file(
                package.to_encrypted_bytes()?,
                litchi_sign::cfb::Format::Ppt,
            )?;
            sink.write_all(&bytes)?;
            self.check_source()?;
        } else {
            package.write_to(sink)?;
        }
        Ok(())
    }

    /// All text of the presentation, as the facade's `Presentation::text`
    /// returns it.
    ///
    /// # Errors
    ///
    /// Returns a typed PPT error when a slide cannot be decoded.
    pub fn text(&self) -> Result<String> {
        match &self.0.presentation {
            PptReader::Native(presentation) => Ok(presentation.text()?),
            PptReader::PowerPoint95(presentation) => {
                presentation.check_source()?;
                Ok(presentation.text())
            },
        }
    }

    /// The number of slides.
    ///
    /// # Errors
    ///
    /// Never fails today; the `Result` matches the unified read surface.
    pub fn slide_count(&self) -> Result<usize> {
        Ok(match &self.0.presentation {
            PptReader::Native(presentation) => presentation.slide_count(),
            PptReader::PowerPoint95(presentation) => presentation.slide_count(),
        })
    }

    /// The presentation's OLE property-set metadata, read at open; `None`
    /// when the presentation carries none.
    ///
    /// # Errors
    ///
    /// Returns a [`Code::CorruptFile`] error naming the stream when a
    /// property-set stream is in the container but its sector chain is
    /// broken, and the native error when the streams cannot be read
    /// otherwise; empty metadata is never returned for an unreadable stream.
    pub fn metadata(&self) -> Result<Option<Metadata>> {
        if let Some(deck) = self.powerpoint95() {
            let metadata = deck.metadata();
            return Ok(metadata.has_data().then(|| metadata.clone()));
        }
        self.0.metadata.clone()
    }

    /// Everything the reader repaired: the open, then every main master's,
    /// slide's and notes page's shapes, which this call parses.
    ///
    /// # Errors
    ///
    /// Returns a typed PPT error when a slide, notes page or shape tree
    /// cannot be parsed.
    pub fn tolerance_report(&self) -> Result<litchi_ppt::ToleranceReport> {
        match &self.0.presentation {
            PptReader::Native(presentation) => Ok(presentation.collect_tolerance_report()?),
            PptReader::PowerPoint95(presentation) => Ok(presentation.tolerance_report().clone()),
        }
    }

    fn slide_dimensions(&self) -> Result<Option<litchi_ppt::DocumentDimensions>> {
        if let Some(legacy) = self.powerpoint95() {
            let size = legacy.slide_size();
            return Ok(litchi_ppt::DocumentDimensions::new(size.width, size.height).ok());
        }
        Ok(self.reader()?.slide_dimensions()?)
    }

    /// The PowerPoint 97 reader for nodes backed by OfficeArt records.
    pub(crate) fn reader(&self) -> Result<&litchi_ppt::Presentation> {
        match &self.0.presentation {
            PptReader::Native(presentation) => Ok(presentation),
            PptReader::PowerPoint95(_) => Err(self.powerpoint95_refusal("navigating the nodes of")),
        }
    }

    /// The length of the retained in-memory input, if the byte route
    /// retained one.
    #[cfg(test)]
    fn retained_input_len(&self) -> Option<u64> {
        match &self.0.owner {
            PptOwner::Eager(package) => Some(package.shared_ole_file().file_size()),
            PptOwner::Source(_) | PptOwner::Released | PptOwner::PowerPoint95 => None,
        }
    }
}

impl std::fmt::Debug for Ppt {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let owner = match &self.0.owner {
            PptOwner::Source(_) => "source",
            PptOwner::Eager(_) => "eager",
            PptOwner::Released => "released",
            PptOwner::PowerPoint95 => "powerpoint95",
        };
        formatter
            .debug_struct("Ppt")
            .field("owner", &owner)
            .finish_non_exhaustive()
    }
}

fn native_options<'a>(
    options: &OpenOptions,
    password: Option<&'a str>,
) -> litchi_ppt::OpenOptions<'a> {
    let native = litchi_ppt::OpenOptions::new().password(password);
    match options.ppt_source_limits {
        Some(limits) => native.source_limits(limits),
        None => native,
    }
}

#[cfg(test)]
mod tests {
    #![allow(
        clippy::expect_used,
        clippy::unwrap_used,
        reason = "test assertions panic by design"
    )]

    use super::*;
    use crate::detect::{DetectedFormat, detect_format_smart};
    use litchi_ole_common::property_set::PropertySetReader;
    use litchi_ppt::raw::Reader;
    use std::path::PathBuf;

    fn fixture_path(name: &str) -> PathBuf {
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/ppt")
            .join(name)
    }

    fn fixture(name: &str) -> Vec<u8> {
        std::fs::read(fixture_path(name)).expect("PPT fixture")
    }

    /// The facade's byte route: detect, then hand the parse to the handle.
    /// A password-protected presentation reports the leaf's refusal, as the
    /// facade did; the unified opener turns it into `File::Locked`.
    fn open_bytes(bytes: Vec<u8>, options: &OpenOptions) -> Result<Ppt> {
        match detect_format_smart(bytes, &crate::detect::SourceLimits::default()) {
            Some(DetectedFormat::Ppt(ole)) => match Ppt::from_ole_file(ole, options, None)? {
                LegacyOpen::Opened(ppt) => Ok(ppt),
                LegacyOpen::PasswordRequired(_) => Err(litchi_ppt::Error::PasswordRequired.into()),
            },
            other => panic!("detected {other:?}, not PPT"),
        }
    }

    /// The filesystem route: [`crate::open_with`] opens the positional
    /// PowerPoint package.
    #[cfg(any(unix, windows))]
    fn open_path(name: &str, options: &OpenOptions) -> Result<Ppt> {
        open_file(&fixture_path(name), options)
    }

    #[cfg(any(unix, windows))]
    fn open_file(path: &std::path::Path, options: &OpenOptions) -> Result<Ppt> {
        match crate::open_with(path, options)? {
            crate::File::Ppt(ppt) => Ok(ppt),
            other => panic!("{} was not opened as PPT: {other:?}", path.display()),
        }
    }

    /// The leaf pipeline the facade wraps, as an independent oracle.
    fn leaf(name: &str) -> (litchi_ppt::Presentation, Option<Metadata>) {
        let mut package = Reader::from_reader(Cursor::new(fixture(name))).unwrap();
        let metadata = package
            .ole_file()
            .get_metadata()
            .ok()
            .map(Metadata::from)
            .filter(Metadata::has_data);
        (package.presentation().unwrap(), metadata)
    }

    const FIXTURES: &[&str] = &[
        "SampleShow.ppt",
        "empty.ppt",
        "empty_textbox.ppt",
        "text_shapes.ppt",
        "text-margins.ppt",
        "ppt_with_png.ppt",
    ];

    fn assert_matches_leaf(ppt: &Ppt, name: &str) {
        let (presentation, metadata) = leaf(name);
        assert_eq!(ppt.text().unwrap(), presentation.text().unwrap(), "{name}");
        assert_eq!(
            ppt.slide_count().unwrap(),
            presentation.slide_count(),
            "{name}"
        );
        assert_eq!(
            format!("{:?}", ppt.metadata().unwrap()),
            format!("{metadata:?}"),
            "{name}"
        );
        assert_eq!(
            ppt.tolerance_report().unwrap(),
            presentation.collect_tolerance_report().unwrap(),
            "{name}"
        );
        let slides = presentation.slides().unwrap();
        for (index, slide) in slides.iter().enumerate() {
            let selected = ppt
                .reader()
                .unwrap()
                .slide_at(index)
                .unwrap()
                .expect("slide");
            assert_eq!(selected.text().unwrap(), slide.text().unwrap(), "{name}");
        }
    }

    #[test]
    fn byte_route_matches_the_leaf_reader() {
        for name in FIXTURES {
            let ppt = open_bytes(fixture(name), &OpenOptions::default()).unwrap();
            assert_matches_leaf(&ppt, name);
        }
    }

    #[cfg(any(unix, windows))]
    #[test]
    fn filesystem_route_matches_the_leaf_reader() {
        for name in FIXTURES {
            let ppt = open_path(name, &OpenOptions::default()).unwrap();
            assert!(matches!(ppt.0.owner, PptOwner::Source(_)));
            assert_matches_leaf(&ppt, name);
        }
    }

    #[test]
    #[cfg(any(unix, windows))]
    fn positional_admission_preserves_larger_selected_limits() {
        let limits = SourceLimits::builder()
            .max_input_bytes(1024 * 1024 * 1024)
            .unwrap()
            .max_aggregate_payload_bytes(2 * 1024 * 1024 * 1024)
            .unwrap()
            .build()
            .unwrap();
        let ppt = open_path(
            "SampleShow.ppt",
            &OpenOptions::new().ppt_source_limits(limits),
        )
        .unwrap();
        assert_eq!(ppt.0.source_limits, limits);
    }

    #[test]
    fn source_limits_reach_the_reader() {
        let limits = SourceLimits::builder()
            .max_entry_bytes(16)
            .expect("a finite entry limit is valid")
            .build()
            .expect("a checked PPT source limit is valid");
        let options = OpenOptions::default().ppt_source_limits(limits);
        let error = match open_bytes(fixture("SampleShow.ppt"), &options) {
            Ok(_) => panic!("a PPT larger than the package limit opened"),
            Err(error) => error,
        };
        assert_eq!(error.code(), Code::LimitExceeded);

        #[cfg(any(unix, windows))]
        {
            let error = match open_path("SampleShow.ppt", &options) {
                Ok(_) => panic!("a PPT larger than the stream limit opened"),
                Err(error) => error,
            };
            assert_eq!(error.code(), Code::LimitExceeded);
        }
    }

    #[test]
    fn byte_route_retains_the_input_without_a_copy_and_releases_on_request() {
        let bytes = fixture("SampleShow.ppt");
        let length = u64::try_from(bytes.len()).unwrap();
        let retained = open_bytes(bytes.clone(), &OpenOptions::default()).unwrap();
        // The byte route now keeps exactly the input alive.
        assert_eq!(retained.retained_input_len(), Some(length));

        let released = open_bytes(bytes, &OpenOptions::default().retain_source(false)).unwrap();
        assert_eq!(released.retained_input_len(), None);
        assert_eq!(
            released.editable_package().unwrap_err().code(),
            Code::UnsupportedCapability
        );
        assert_eq!(released.text().unwrap(), retained.text().unwrap());
    }

    /// Every shape text of the editable package equals the leaf's fresh
    /// open; returns how many shapes carry text.
    fn assert_package_reads_like(package: &Package, oracle: &[u8]) -> usize {
        let texts = |package: &Package| -> Vec<Vec<String>> {
            package
                .presentation()
                .unwrap()
                .slides()
                .unwrap()
                .iter()
                .map(|slide| {
                    slide
                        .shapes()
                        .unwrap()
                        .iter()
                        .map(|shape| shape.text().unwrap_or_default())
                        .collect()
                })
                .collect()
        };
        let expected = texts(&Package::from_bytes(oracle).unwrap());
        let read = texts(package);
        assert_eq!(read, expected);
        read.iter()
            .flatten()
            .filter(|text| !text.is_empty())
            .count()
    }

    /// A presentation with three text boxes on each of two slides.
    fn editable_presentation() -> Vec<u8> {
        let mut writer = litchi_ppt::writer::Builder::new();
        for slide_index in 0..2 {
            let slide = writer.add_slide().unwrap();
            for shape_index in 0..3 {
                let x = 10 + shape_index * 260;
                let text = format!("slide-{slide_index}-shape-{shape_index}");
                writer.add_textbox(slide, x, 10, 240, 40, &text).unwrap();
            }
        }
        let mut output = Cursor::new(Vec::new());
        litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
        output.into_inner()
    }

    #[test]
    fn editable_packages_are_the_retained_source() {
        let bytes = editable_presentation();

        let from_bytes = open_bytes(bytes.clone(), &OpenOptions::default()).unwrap();
        let package = from_bytes.editable_package().unwrap();
        assert_eq!(assert_package_reads_like(&package, &bytes), 6);
        // The retained owner itself, not a copy: the sealed source's
        // process-unique identity carries over.
        let PptOwner::Eager(shared) = &from_bytes.0.owner else {
            panic!("byte route did not retain its source");
        };
        assert_eq!(
            package.source_version().unwrap(),
            shared.shared_ole_file().captured_source_version()
        );

        #[cfg(any(unix, windows))]
        {
            let file = tempfile::NamedTempFile::new().unwrap();
            std::fs::write(file.path(), &bytes).unwrap();
            let from_path = open_file(file.path(), &OpenOptions::default()).unwrap();
            let package = from_path.editable_package().unwrap();
            assert_eq!(assert_package_reads_like(&package, &bytes), 6);
            let PptOwner::Source(retained) = &from_path.0.owner else {
                panic!("filesystem route did not retain its package");
            };
            assert_eq!(
                package.source_version().unwrap(),
                retained.source_version().unwrap()
            );
            let released =
                open_file(file.path(), &OpenOptions::default().retain_source(false)).unwrap();
            assert!(released.editable_package().is_err());
        }
    }

    #[test]
    fn one_source_probe_fences_retained_and_released_presentations() {
        use litchi_core::{ReadAt, SourceVersion};
        use std::io;
        use std::sync::atomic::{AtomicUsize, Ordering};

        struct Source {
            bytes: Vec<u8>,
            probes: AtomicUsize,
            revision: AtomicUsize,
        }
        impl ReadAt for Source {
            fn len(&self) -> io::Result<u64> {
                u64::try_from(self.bytes.len()).map_err(io::Error::other)
            }
            fn version(&self) -> io::Result<SourceVersion> {
                self.probes.fetch_add(1, Ordering::Relaxed);
                Ok(SourceVersion::new(
                    221,
                    self.revision.load(Ordering::Relaxed) as u64,
                ))
            }
            fn read_at(&self, offset: u64, output: &mut [u8]) -> io::Result<usize> {
                let offset = usize::try_from(offset).map_err(io::Error::other)?;
                let input = self.bytes.get(offset..).unwrap_or_default();
                let count = input.len().min(output.len());
                output[..count].copy_from_slice(&input[..count]);
                Ok(count)
            }
        }
        let source = Arc::new(Source {
            bytes: Package::new().unwrap().to_bytes().unwrap(),
            probes: AtomicUsize::new(0),
            revision: AtomicUsize::new(0),
        });
        let package = Package::from_read_at(source.clone()).unwrap();
        let retained = Ppt::from_package(package.clone()).unwrap();
        let released = Ppt(Opened::new(PptState {
            theme: Default::default(),
            styles: Default::default(),
            presentation: PptReader::Native(package.presentation().unwrap()),
            metadata: Ok(None),
            source_limits: package.source_limits(),
            encrypted: false,
            owner: PptOwner::Released,
        }));
        for handle in [&retained, &released] {
            source.probes.store(0, Ordering::Relaxed);
            handle.check_source().unwrap();
            assert_eq!(source.probes.load(Ordering::Relaxed), 1);
        }
        source.revision.store(1, Ordering::Relaxed);
        for handle in [&retained, &released] {
            source.probes.store(0, Ordering::Relaxed);
            assert_eq!(handle.check_source().unwrap_err().code(), Code::IoError);
            assert_eq!(source.probes.load(Ordering::Relaxed), 1);
        }
    }

    #[test]
    fn handles_are_cheap_shared_clones() {
        let ppt = open_bytes(fixture("SampleShow.ppt"), &OpenOptions::default()).unwrap();
        let clone = ppt.clone();
        assert!(Arc::ptr_eq(&ppt.0, &clone.0));
        std::thread::scope(|scope| {
            scope.spawn(|| assert_eq!(clone.text().unwrap(), ppt.text().unwrap()));
        });
    }
}
