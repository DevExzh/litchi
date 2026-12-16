//! Read-only reader for `PowerPoint` 95 presentations.
//!
//! `PowerPoint` 95 (`PowerPoint` for Windows 7.0) saved presentations in a
//! binary format that predates the one [MS-PPT] describes, and
//! [`crate::Package`] refuses them with
//! [`Error::UnsupportedVersion`]. This
//! module reads their text: [`Presentation`] opens one and lists its slides
//! in presentation order, each with the text of its placeholders and text
//! boxes and of its notes page, and projects the OLE document properties.
//! Character runs include font, size, bold, italics and underline.
//! Pictures, embedded objects, drawings without text
//! and slide-show settings are not read. Nothing here writes: the exact
//! source bytes are the only output ([`Presentation::to_bytes`]).
//!
//! The same [`Presentation`] also reads `PowerPoint` 4.0 presentations;
//! [`crate::powerpoint40`] describes their `PP40` stream, and
//! [`Presentation::version`] tells the two releases apart.
//!
//! No published specification describes the format, so this reader decodes
//! only the structure every `PowerPoint` 95 file shares:
//!
//! - The compound file holds a root `PowerPoint Document` stream beside a
//!   `Header` stream, which names the product and its version (major 7),
//!   and a `PersistentStorage Directory` stream. A dual-format file, which
//!   also holds a `PowerPoint` 97 copy in a `PP97_DUALSTORAGE` storage, is
//!   read through [`crate::Package`] instead.
//! - The document stream is one root record spanning the whole stream (see
//!   the `records` module for the 16-byte record header). Its `Document`
//!   record holds a `DocumentAtom` with the slide size, then the slide list:
//!   a `List` with reference 10 whose count atom equals the number of its
//!   `Slide` records, in presentation order.
//! - A slide holds an optional notes page and one drawing: its shapes in
//!   drawing order, groups nesting their own shapes. A placeholder's atom
//!   names its placement (title, body, notes body, ...); a shape's bounds
//!   atom gives its rectangle. Ordinary text runs use the code page of
//!   their font's explicit script charset, falling back to the code page
//!   in `SummaryInformation` or Windows-1252. A sequence the selected page
//!   cannot decode reads as U+FFFD and is recorded as
//!   [`PowerPoint95Defect::MalformedText`].
//! - A field (the slide number or the date) is kept as the `*` character
//!   `PowerPoint` stores in its place; its value is not decoded.
//!
//! Any record that does not frame inside its container, a missing slide
//! list or a slide count that disagrees with its list is
//! [`Error::Corrupted`].
//!
//! ```rust,no_run
//! let presentation = litchi_ppt::powerpoint95::Presentation::open("deck.ppt")?;
//! assert_eq!(presentation.version().name(), "PowerPoint 95");
//! for slide in presentation.slides() {
//!     println!("{}: {}", slide.number(), slide.title().unwrap_or("(untitled)"));
//! }
//! # Ok::<(), litchi_ppt::Error>(())
//! ```

mod records;
pub(crate) use records::{check_aggregate, check_size};
mod runs;
pub use runs::CharacterRun;
pub(crate) use runs::{Layout, RichText};
#[cfg(test)]
mod tests;

use std::io::{Cursor, Write};
#[cfg(any(unix, windows))]
use std::path::Path;
use std::sync::Arc;

use litchi_cfb::{OleFile, SharedOleFile};
#[cfg(any(unix, windows))]
use litchi_core::FileSource;
use litchi_core::{Metadata, ReadAt, SourceVersion};
use litchi_ole_common::property_set::SharedPropertySetReader as _;

use crate::leniency::{Defect, PowerPoint40Defect, PowerPoint95Defect, ToleranceReport};
use crate::package::{Error, OpenOptions, Result, SourceBackedPackage};
use records::{Record, Walk};

/// The document stream.
const DOCUMENT_STREAM: &[&str] = &["PowerPoint Document"];
/// The stream naming the product and version.
const HEADER_STREAM: &[&str] = &["Header"];
/// The stream `PowerPoint` 95 writes beside its document stream.
const PERSISTENT_STORAGE_DIRECTORY: &[&str] = &["PersistentStorage Directory"];
/// The document stream of a dual-format file's `PowerPoint` 97 copy.
const DUAL_DOCUMENT: &[&str] = &["PP97_DUALSTORAGE", "PowerPoint Document"];
/// The product name the `Header` stream opens with.
const HEADER_PRODUCT: &[u8] = b"Microsoft (R) PowerPoint (R) Windows";
/// The offset of the major and minor version bytes in the `Header` stream.
const HEADER_VERSION_OFFSET: usize = 0x27;

/// The `PowerPoint` release that saved a presentation, from its `Header`
/// stream.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Version {
    major: u8,
    minor: u8,
    powerpoint40: bool,
}

impl Version {
    /// The major version: 7 for `PowerPoint` 95, 4 for `PowerPoint` 4.0.
    #[must_use]
    pub const fn major(self) -> u8 {
        self.major
    }

    /// The minor version.
    #[must_use]
    pub const fn minor(self) -> u8 {
        self.minor
    }

    /// Whether the presentation was read from a `PowerPoint` 4.0 `PP40`
    /// stream, whatever version byte a `PowerPoint` 95 `Header` stream
    /// would carry.
    #[must_use]
    pub const fn is_powerpoint40(self) -> bool {
        self.powerpoint40
    }

    /// The release name: `"PowerPoint 4.0"` for a presentation read from a
    /// `PP40` stream; otherwise `"PowerPoint 95"`, or `"PowerPoint 95 or
    /// earlier"` for a `Header` stream that names another major version.
    #[must_use]
    pub const fn name(self) -> &'static str {
        if self.powerpoint40 {
            "PowerPoint 4.0"
        } else if self.major == 7 {
            "PowerPoint 95"
        } else {
            "PowerPoint 95 or earlier"
        }
    }
}

/// What a shape's text is on its slide or notes page.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum TextRole {
    /// A title or centred-title placeholder.
    Title,
    /// Any other placeholder: body, subtitle, object or notes body.
    Body,
    /// A shape that is not a placeholder, such as a text box.
    TextBox,
}

/// A shape's rectangle in master units (576 per inch), measured from the
/// centre of the slide; `left <= right` and `top <= bottom`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Bounds {
    /// The left edge.
    pub left: i32,
    /// The top edge.
    pub top: i32,
    /// The right edge.
    pub right: i32,
    /// The bottom edge.
    pub bottom: i32,
}

impl Bounds {
    /// Whether the rectangle lies within a slide of `size`.
    #[must_use]
    pub fn is_within(&self, size: SlideSize) -> bool {
        let half_width = i64::from(size.width) / 2;
        let half_height = i64::from(size.height) / 2;
        -half_width <= i64::from(self.left)
            && i64::from(self.right) <= half_width
            && -half_height <= i64::from(self.top)
            && i64::from(self.bottom) <= half_height
    }
}

/// The slide size, in master units (576 per inch).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SlideSize {
    /// The slide width.
    pub width: i32,
    /// The slide height.
    pub height: i32,
}

/// The text of one shape.
#[derive(Debug, Clone)]
pub struct ShapeText {
    pub(crate) role: TextRole,
    pub(crate) placement: Option<u8>,
    pub(crate) bounds: Option<Bounds>,
    pub(crate) text: std::ops::Range<u32>,
    pub(crate) runs: runs::Runs,
}

impl PartialEq for ShapeText {
    fn eq(&self, other: &Self) -> bool {
        self.role == other.role
            && self.placement == other.placement
            && self.bounds == other.bounds
            && self.text() == other.text()
            && self.character_runs().eq(other.character_runs())
    }
}

impl Eq for ShapeText {}

impl ShapeText {
    /// What the text is on its page.
    #[must_use]
    pub const fn role(&self) -> TextRole {
        self.role
    }

    /// The placeholder's placement identifier, for a `PowerPoint` 95
    /// placeholder; `PowerPoint` 4.0 text carries none.
    #[must_use]
    pub const fn placement(&self) -> Option<u8> {
        self.placement
    }

    /// The placeholder role as displayed by the presentation adapter.
    /// Text boxes have no placeholder role.
    #[must_use]
    pub const fn placeholder_name(&self) -> Option<&'static str> {
        match (self.role, self.placement) {
            (TextRole::TextBox, _) => None,
            (_, Some(3 | CENTRE_TITLE)) => Some("CenterTitle"),
            (_, Some(10 | 16)) => Some("SubTitle"),
            (_, Some(5 | 14)) => Some("NotesBody"),
            (TextRole::Title, _) => Some("Title"),
            (TextRole::Body, _) => Some("Body"),
        }
    }

    /// The shape's rectangle, when the shape records one.
    #[must_use]
    pub const fn bounds(&self) -> Option<Bounds> {
        self.bounds
    }

    /// The text: paragraphs separated by `\n`, a line break inside a
    /// paragraph as `\u{b}` (vertical tab).
    #[must_use]
    pub fn text(&self) -> &str {
        self.runs.text(&self.text)
    }

    /// Character formatting in text order. A missing font table leaves
    /// the font names unset. Unformatted text may have no runs.
    #[must_use]
    pub fn runs(&self) -> &[CharacterRun] {
        self.runs.get(self.text.len())
    }

    /// Iterate over validated styles without materializing the run slice.
    pub fn character_runs(&self) -> impl Iterator<Item = CharacterRun> + '_ {
        self.runs.iter(self.text.len())
    }

    /// The number of encoded character runs, including paragraph marks.
    #[must_use]
    pub fn run_count(&self) -> usize {
        self.runs.count as usize
    }

    /// The paragraphs of the text.
    pub fn paragraphs(&self) -> impl Iterator<Item = &str> {
        self.text().split('\n')
    }
}

/// A master page. Master prompts and fields are kept separate from slide text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Master {
    pub(crate) kind: crate::master::Kind,
    pub(crate) texts: Vec<ShapeText>,
    pub(crate) shape_count: usize,
}

impl Master {
    /// The page's role in the presentation.
    #[must_use]
    pub const fn kind(&self) -> crate::master::Kind {
        self.kind
    }

    /// The text shapes on this master, including placeholder prompts.
    #[must_use]
    pub fn texts(&self) -> &[ShapeText] {
        &self.texts
    }

    /// Number of shapes, including non-text shapes.
    #[must_use]
    pub const fn shape_count(&self) -> usize {
        self.shape_count
    }
}

/// One slide, with the text of its shapes and of its notes page.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Slide {
    pub(crate) number: usize,
    pub(crate) texts: Vec<ShapeText>,
    pub(crate) notes: Vec<ShapeText>,
    pub(crate) shape_count: usize,
}

impl Slide {
    /// The slide's one-based number in the presentation.
    #[must_use]
    pub const fn number(&self) -> usize {
        self.number
    }

    /// The text of the slide's shapes: for `PowerPoint` 95 in drawing
    /// order, groups flattened; for `PowerPoint` 4.0 the title, the body,
    /// then the other text shapes in stored order. Shapes without text are
    /// not listed.
    #[must_use]
    pub fn texts(&self) -> &[ShapeText] {
        &self.texts
    }

    /// The text of the first title placeholder, if any.
    #[must_use]
    pub fn title(&self) -> Option<&str> {
        self.texts
            .iter()
            .find(|text| text.role == TextRole::Title)
            .map(ShapeText::text)
    }

    /// The text of the notes page's shapes, in the order of
    /// [`Self::texts`]; empty for a slide without notes.
    #[must_use]
    pub fn notes(&self) -> &[ShapeText] {
        &self.notes
    }

    /// The notes page's text as plain text, `None` when it has none.
    #[must_use]
    pub fn notes_text(&self) -> Option<String> {
        let text = plain_text(&self.notes);
        (!text.is_empty()).then_some(text)
    }

    /// The number of shapes on the slide, with or without text; a group
    /// counts once, with each of its shapes.
    #[must_use]
    pub const fn shape_count(&self) -> usize {
        self.shape_count
    }

    /// The slide's text as plain text: one line per paragraph or line,
    /// shapes in drawing order.
    #[must_use]
    pub fn text(&self) -> String {
        plain_text(&self.texts)
    }
}

/// Join non-empty shape texts with line feeds, line breaks as line feeds.
fn plain_text(texts: &[ShapeText]) -> String {
    let mut out = String::with_capacity(texts.iter().map(|t| t.text.len() + 1).sum());
    append_page(&mut out, texts);
    out
}

/// Append without constructing a temporary string for each page.
fn append_page(out: &mut String, texts: &[ShapeText]) {
    let mut first = true;
    for shape in texts {
        let mut rest = shape.text();
        if rest.trim().is_empty() {
            continue;
        }
        if !out.is_empty() {
            out.push_str(if first { "\n\n" } else { "\n" });
        }
        first = false;
        while let Some((before, after)) = rest.split_once('\x0b') {
            out.push_str(before);
            out.push('\n');
            rest = after;
        }
        out.push_str(rest);
    }
}

#[derive(Clone, Copy)]
enum Release {
    PowerPoint95,
    PowerPoint40,
}

struct Inner {
    shared: Arc<SharedOleFile>,
    expected_source: SourceVersion,
    version: Version,
    slide_size: SlideSize,
    slides: Vec<Slide>,
    masters: Vec<Master>,
    pictures: usize,
    embedded_objects: usize,
    metadata: Metadata,
    tolerance: ToleranceReport,
}

/// An opened `PowerPoint` 95 or `PowerPoint` 4.0 presentation; cloning
/// shares it.
#[derive(Clone)]
pub struct Presentation {
    inner: Arc<Inner>,
}

impl std::fmt::Debug for Presentation {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Presentation")
            .field("version", &self.inner.version)
            .field("slides", &self.inner.slides.len())
            .finish_non_exhaustive()
    }
}

impl Presentation {
    /// Open a presentation file under the default policies.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`]; also an I/O error for an unreadable file.
    #[cfg(any(unix, windows))]
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::open_with_options(path, OpenOptions::default())
    }

    /// Open a presentation file under explicit policies.
    ///
    /// # Errors
    ///
    /// As [`Self::open`].
    #[cfg(any(unix, windows))]
    pub fn open_with_options(path: impl AsRef<Path>, options: OpenOptions<'_>) -> Result<Self> {
        let source = FileSource::open(path).map_err(Error::Io)?;
        Self::from_read_at_with_options(Arc::new(source), options)
    }

    /// Adopt a positional source under explicit policies.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`].
    pub fn from_read_at_with_options(
        source: Arc<dyn ReadAt>,
        options: OpenOptions<'_>,
    ) -> Result<Self> {
        let package = SourceBackedPackage::from_read_at_with_options(source, options)?;
        Self::from_shared(package.shared_ole_file_arc(), options)
    }

    /// Open a presentation from a copied byte slice under the default
    /// policies.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`].
    pub fn from_bytes(bytes: &[u8]) -> Result<Self> {
        Self::from_bytes_with_options(bytes, OpenOptions::default())
    }

    /// Open a presentation from a copied byte slice under explicit policies.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`]; also [`Error::Limit`] for an input above the
    /// selected input limit.
    pub fn from_bytes_with_options(bytes: &[u8], options: OpenOptions<'_>) -> Result<Self> {
        let ole = Self::ole_from_bytes(bytes, options)?;
        match Self::from_ole_file_if_powerpoint95(ole, options)? {
            Ok(presentation) => Ok(presentation),
            Err(ole) => Self::from_ole_file_if_powerpoint40(ole, options)?.map_err(|_| {
                Error::InvalidFormat(
                    "the file is not a PowerPoint 95 or PowerPoint 4.0 presentation".to_owned(),
                )
            }),
        }
    }

    /// Read the presentation in `bytes` when it is a `PowerPoint` 95
    /// presentation ([`Self::is_powerpoint95`]), and `None` when it is a
    /// compound file holding something else.
    ///
    /// # Errors
    ///
    /// As [`Self::from_bytes_with_options`], except that a compound file
    /// that is not a `PowerPoint` 95 presentation is `Ok(None)`.
    pub fn from_bytes_if_powerpoint95(
        bytes: &[u8],
        options: OpenOptions<'_>,
    ) -> Result<Option<Self>> {
        let ole = Self::ole_from_bytes(bytes, options)?;
        Ok(Self::from_ole_file_if_powerpoint95(ole, options)?.ok())
    }

    /// Read the presentation in `bytes` when it is a `PowerPoint` 4.0
    /// presentation ([`Self::is_powerpoint40`]), and `None` when it is a
    /// compound file holding something else.
    ///
    /// # Errors
    ///
    /// As [`Self::from_bytes_with_options`], except that a compound file
    /// that is not a `PowerPoint` 4.0 presentation is `Ok(None)`.
    pub fn from_bytes_if_powerpoint40(
        bytes: &[u8],
        options: OpenOptions<'_>,
    ) -> Result<Option<Self>> {
        let ole = Self::ole_from_bytes(bytes, options)?;
        Ok(Self::from_ole_file_if_powerpoint40(ole, options)?.ok())
    }

    /// Parse a copy of `bytes` as a compound file, within the input limit.
    fn ole_from_bytes(bytes: &[u8], options: OpenOptions<'_>) -> Result<OleFile<Cursor<Vec<u8>>>> {
        let limits = options.source_limits_value();
        if bytes.len() > limits.max_input_bytes() {
            return Err(Error::Limit {
                kind: crate::SourceLimitKind::InputBytes,
                observed: bytes.len(),
                maximum: limits.max_input_bytes(),
            });
        }
        let mut owned = Vec::new();
        owned
            .try_reserve_exact(bytes.len())
            .map_err(|_| Error::AllocationFailed("PowerPoint 95 input"))?;
        owned.extend_from_slice(bytes);
        Ok(OleFile::open(
            Cursor::new(owned),
            litchi_cfb::OleFileLimits::default(),
        )?)
    }

    /// Adopt an already-parsed in-memory compound file under explicit
    /// policies, without copying it.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`].
    pub fn from_ole_file(ole: OleFile<Cursor<Vec<u8>>>, options: OpenOptions<'_>) -> Result<Self> {
        Self::from_shared(crate::package::seal_ole_file(ole)?, options)
    }

    /// Read the presentation `ole` holds when it is a `PowerPoint` 95
    /// presentation, and hand `ole` back unchanged when it is not.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`], for a `PowerPoint` 95 presentation.
    pub fn from_ole_file_if_powerpoint95(
        mut ole: OleFile<Cursor<Vec<u8>>>,
        options: OpenOptions<'_>,
    ) -> Result<std::result::Result<Self, OleFile<Cursor<Vec<u8>>>>> {
        if !ole_is_powerpoint95(&mut ole) {
            return Ok(Err(ole));
        }
        let limits = options.source_limits_value();
        crate::package::preflight_ole_file(&ole, limits)?;
        Self::read_admitted(
            crate::package::seal_ole_file(ole)?,
            limits,
            Release::PowerPoint95,
        )
        .map(Ok)
    }

    /// Read the presentation `ole` holds when it is a `PowerPoint` 4.0
    /// presentation, and hand `ole` back unchanged when it is not.
    ///
    /// # Errors
    ///
    /// As [`Self::from_shared`], for a `PowerPoint` 4.0 presentation.
    pub fn from_ole_file_if_powerpoint40(
        mut ole: OleFile<Cursor<Vec<u8>>>,
        options: OpenOptions<'_>,
    ) -> Result<std::result::Result<Self, OleFile<Cursor<Vec<u8>>>>> {
        if !ole_is_powerpoint40(&mut ole) {
            return Ok(Err(ole));
        }
        let limits = options.source_limits_value();
        crate::package::preflight_ole_file(&ole, limits)?;
        Self::read_admitted(
            crate::package::seal_ole_file(ole)?,
            limits,
            Release::PowerPoint40,
        )
        .map(Ok)
    }

    /// Whether `shared` holds a `PowerPoint` 95 presentation: a root
    /// `PowerPoint Document` stream beside `Header` and `PersistentStorage
    /// Directory` streams, no `PP97_DUALSTORAGE` document, and a document
    /// stream that opens with a root record spanning it.
    #[must_use]
    pub fn is_powerpoint95(shared: &SharedOleFile) -> bool {
        let layout = [DOCUMENT_STREAM, HEADER_STREAM, PERSISTENT_STORAGE_DIRECTORY]
            .iter()
            .all(|path| shared.stream_len(path).is_ok())
            && !shared.exists(DUAL_DOCUMENT);
        if !layout {
            return false;
        }
        let Ok(length) = shared.stream_len(DOCUMENT_STREAM) else {
            return false;
        };
        let mut header = [0_u8; records::HEADER_BYTES];
        if length < header.len() as u64 {
            return false;
        }
        shared
            .read_stream_range(DOCUMENT_STREAM, 0, &mut header)
            .is_ok()
            && opens_with_root(&header, length)
    }

    /// Whether `shared` holds a `PowerPoint` 4.0 presentation: a root `PP40`
    /// stream that opens with the `PowerPoint` 4.0 signature and version 4,
    /// and no `PowerPoint Document` stream.
    #[must_use]
    pub fn is_powerpoint40(shared: &SharedOleFile) -> bool {
        if shared.stream_len(DOCUMENT_STREAM).is_ok() {
            return false;
        }
        let mut prefix = [0_u8; 8];
        shared
            .stream_len(crate::powerpoint40::STREAM)
            .is_ok_and(|length| length >= prefix.len() as u64)
            && shared
                .read_stream_range(crate::powerpoint40::STREAM, 0, &mut prefix)
                .is_ok()
            && crate::powerpoint40::Order::sniff(&prefix).is_some()
    }

    /// Read the presentation of an already-indexed compound file under
    /// explicit policies: a `PowerPoint` 95 presentation
    /// ([`Self::is_powerpoint95`]) or a `PowerPoint` 4.0 one
    /// ([`Self::is_powerpoint40`]).
    ///
    /// # Errors
    ///
    /// [`Error::InvalidFormat`] when `shared` holds neither,
    /// [`Error::Corrupted`] for a document stream whose records do not frame
    /// or whose slide list is missing or inconsistent (see
    /// [`crate::powerpoint40`] for a `PowerPoint` 4.0 stream),
    /// [`Error::Limit`] when a stream, the record count or the nesting depth
    /// exceeds the selected source limits, and the compound-file or
    /// property-set error of a stream that cannot be read.
    pub fn from_shared(shared: Arc<SharedOleFile>, options: OpenOptions<'_>) -> Result<Self> {
        let limits = options.source_limits_value();
        crate::package::preflight_shared_ole_file(&shared, limits)?;
        let release = if Self::is_powerpoint95(&shared) {
            Release::PowerPoint95
        } else if Self::is_powerpoint40(&shared) {
            Release::PowerPoint40
        } else {
            return Err(Error::InvalidFormat(
                "the file is not a PowerPoint 95 or PowerPoint 4.0 presentation".to_owned(),
            ));
        };
        Self::read_admitted(shared, limits, release)
    }

    /// The sealed and positional paths both preflight their directory
    /// before reaching this point. The release has already been identified.
    fn read_admitted(
        shared: Arc<SharedOleFile>,
        limits: crate::SourceLimits,
        release: Release,
    ) -> Result<Self> {
        let expected_source = shared.source_version()?;
        let (metadata, properties) = shared.metadata_with_report()?;
        let ansi = metadata
            .codepage
            .and_then(litchi_codepage::Ansi::new)
            .unwrap_or(litchi_codepage::Ansi::WINDOWS_1252);
        let (version, deck, report) = match release {
            Release::PowerPoint95 => {
                let version = read_version(&shared.open_stream(HEADER_STREAM)?)?;
                let mut decoder = Decoder::new(ansi.mbcs(), PowerPoint95Defect::MalformedText);
                let length =
                    usize::try_from(shared.stream_len(DOCUMENT_STREAM)?).unwrap_or(usize::MAX);
                let payload = length.saturating_sub(records::HEADER_BYTES);
                check_size(limits, payload, records::HEADER_BYTES)?;
                check_aggregate(limits, payload)?;
                let source = shared.contiguous_stream(DOCUMENT_STREAM)?;
                let owned;
                let mut walk = if let Some(view) = &source {
                    decoder.stream_start = view.as_ref().as_ptr() as usize;
                    Walk::new(view.as_ref(), limits)
                } else if let Some(parts) = shared.stream_slices(DOCUMENT_STREAM, 256)? {
                    Walk::fragmented(parts, limits)
                } else {
                    owned = shared.open_stream(DOCUMENT_STREAM)?;
                    Walk::new(&owned, limits)
                };
                let deck = read_deck(&mut walk, &mut decoder)?;
                (version, deck, decoder.seal(source))
            },
            Release::PowerPoint40 => {
                let source = shared.contiguous_stream(crate::powerpoint40::STREAM)?;
                let owned;
                let stream = if let Some(view) = &source {
                    view.as_ref()
                } else {
                    owned = shared.open_stream(crate::powerpoint40::STREAM)?;
                    owned.as_slice()
                };
                // A Macintosh file stores its text in a Mac code page: the
                // property set's when it names one, Mac OS Roman otherwise.
                let code_page = match crate::powerpoint40::Order::sniff(stream) {
                    Some(crate::powerpoint40::Order::Big) => metadata
                        .codepage
                        .filter(|id| MAC_CODE_PAGES.contains(id))
                        .and_then(litchi_codepage::Mbcs::new)
                        .unwrap_or(litchi_codepage::Mbcs::MACINTOSH),
                    _ => ansi.mbcs(),
                };
                let mut decoder = Decoder::new(code_page, PowerPoint40Defect::MalformedText);
                if source.is_some() {
                    decoder.stream_start = stream.as_ptr() as usize;
                }
                let deck = crate::powerpoint40::read_deck(stream, limits, &mut decoder)?;
                (
                    Version {
                        major: 4,
                        minor: 0,
                        powerpoint40: true,
                    },
                    deck,
                    decoder.seal(source),
                )
            },
        };
        let mut tolerance = ToleranceReport::default();
        tolerance.append_container(shared.tolerance_report());
        tolerance.append(&report);
        tolerance.append_properties(&properties);
        let metadata = Metadata::from(metadata);
        let embedded_objects = count_root_storages(&shared);
        let observed = shared.source_version()?;
        if observed != expected_source {
            return Err(Error::Ole(litchi_cfb::OleError::SourceChanged {
                expected: expected_source,
                observed,
            }));
        }
        Ok(Self {
            inner: Arc::new(Inner {
                shared,
                expected_source,
                version,
                slide_size: deck.slide_size,
                slides: deck.slides,
                masters: deck.masters,
                pictures: deck.pictures,
                embedded_objects,
                metadata,
                tolerance,
            }),
        })
    }

    /// The release that saved the presentation.
    #[must_use]
    pub fn version(&self) -> Version {
        self.inner.version
    }

    /// The slide size.
    #[must_use]
    pub fn slide_size(&self) -> SlideSize {
        self.inner.slide_size
    }

    /// The slides, in presentation order.
    #[must_use]
    pub fn slides(&self) -> &[Slide] {
        &self.inner.slides
    }

    /// Master pages, kept apart from the slides in presentation order.
    #[must_use]
    pub fn masters(&self) -> &[Master] {
        &self.inner.masters
    }

    /// The number of slides.
    #[must_use]
    pub fn slide_count(&self) -> usize {
        self.inner.slides.len()
    }

    /// The number of pictures in the presentation's picture collection (for
    /// `PowerPoint` 4.0, the picture objects of its `PP40` stream); this
    /// reader does not read them.
    #[must_use]
    pub fn picture_count(&self) -> usize {
        self.inner.pictures
    }

    /// The number of embedded or linked objects the file stores in their own
    /// storages; this reader does not read them.
    #[must_use]
    pub fn embedded_object_count(&self) -> usize {
        self.inner.embedded_objects
    }

    /// The OLE document properties, read at open.
    #[must_use]
    pub fn metadata(&self) -> &Metadata {
        &self.inner.metadata
    }

    /// What the read repaired: the compound-file and property-set repairs.
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.inner.tolerance
    }

    /// The text of every slide, slides separated by a blank line, then the
    /// text of every notes page in the same way.
    #[must_use]
    pub fn text(&self) -> String {
        let mut out = String::new();
        for slide in self.slides() {
            append_page(&mut out, &slide.texts);
        }
        for slide in self.slides() {
            append_page(&mut out, &slide.notes);
        }
        out
    }

    /// Check that the retained source has not changed since the open.
    ///
    /// # Errors
    ///
    /// [`Error::Ole`] when the positional source changed or cannot be read.
    pub fn check_source(&self) -> Result<()> {
        let observed = self.inner.shared.source_version()?;
        if observed != self.inner.expected_source {
            return Err(Error::Ole(litchi_cfb::OleError::SourceChanged {
                expected: self.inner.expected_source,
                observed,
            }));
        }
        Ok(())
    }

    /// The retained compound file.
    #[must_use]
    pub fn shared_ole_file(&self) -> &SharedOleFile {
        &self.inner.shared
    }

    /// The exact bytes the presentation was read from.
    ///
    /// # Errors
    ///
    /// As [`Self::check_source`], and [`Error::AllocationFailed`] when the
    /// copy cannot be allocated.
    pub fn to_bytes(&self) -> Result<Vec<u8>> {
        self.check_source()?;
        if let Some(source) = self.inner.shared.owned_bytes() {
            let mut output = Vec::new();
            output
                .try_reserve_exact(source.len())
                .map_err(|_| Error::AllocationFailed("legacy presentation output"))?;
            output.extend_from_slice(source);
            return Ok(output);
        }
        crate::package::exact_bytes(&self.inner.shared)
    }

    /// Write the exact bytes the presentation was read from to `sink`.
    ///
    /// # Errors
    ///
    /// As [`Self::to_bytes`], and the sink's I/O error.
    pub fn write_to<W: Write>(&self, sink: &mut W) -> Result<()> {
        if let Some(source) = self.inner.shared.owned_bytes() {
            return sink.write_all(source).map_err(Error::Io);
        }
        sink.write_all(&self.to_bytes()?).map_err(Error::Io)
    }
}

/// Whether a parsed compound file holds a `PowerPoint` 4.0 presentation, as
/// [`Presentation::is_powerpoint40`] decides it.
fn ole_is_powerpoint40(ole: &mut OleFile<Cursor<Vec<u8>>>) -> bool {
    if ole.stream_len(DOCUMENT_STREAM).is_ok() {
        return false;
    }
    let mut prefix = [0_u8; 8];
    ole.stream_len(crate::powerpoint40::STREAM)
        .is_ok_and(|length| length >= prefix.len() as u64)
        && ole
            .read_stream_range(crate::powerpoint40::STREAM, 0, &mut prefix)
            .is_ok()
        && crate::powerpoint40::Order::sniff(&prefix).is_some()
}

/// Whether a parsed compound file holds a `PowerPoint` 95 presentation, as
/// [`Presentation::is_powerpoint95`] decides it.
fn ole_is_powerpoint95(ole: &mut OleFile<Cursor<Vec<u8>>>) -> bool {
    let layout = [DOCUMENT_STREAM, HEADER_STREAM, PERSISTENT_STORAGE_DIRECTORY]
        .iter()
        .all(|path| ole.stream_len(path).is_ok())
        && !ole.exists(DUAL_DOCUMENT);
    if !layout {
        return false;
    }
    let Ok(length) = ole.stream_len(DOCUMENT_STREAM) else {
        return false;
    };
    let mut header = [0_u8; records::HEADER_BYTES];
    if length < header.len() as u64 {
        return false;
    }
    ole.read_stream_range(DOCUMENT_STREAM, 0, &mut header)
        .is_ok()
        && opens_with_root(&header, length)
}

/// Whether `header` is the header of a root record spanning a stream of
/// `length` bytes. A `PowerPoint` 97 document stream cannot pass: its first
/// record is a `DocumentContainer` with an 8-byte header.
fn opens_with_root(header: &[u8; records::HEADER_BYTES], length: u64) -> bool {
    let field = |index: usize| {
        let start = index * 4;
        u32::from_le_bytes([
            header[start],
            header[start + 1],
            header[start + 2],
            header[start + 3],
        ])
    };
    field(0) == records::ROOT
        && field(1) == 0xFFFF
        && u64::from(field(2)) + records::HEADER_BYTES as u64 == length
}

/// The version bytes of the `Header` stream.
fn read_version(header: &[u8]) -> Result<Version> {
    if !header.starts_with(HEADER_PRODUCT) {
        return Err(Error::Corrupted(
            "the PowerPoint 95 Header stream does not name the product".to_owned(),
        ));
    }
    match header.get(HEADER_VERSION_OFFSET..HEADER_VERSION_OFFSET + 2) {
        Some([major, minor]) => Ok(Version {
            major: *major,
            minor: *minor,
            powerpoint40: false,
        }),
        _ => Err(Error::Corrupted(
            "the PowerPoint 95 Header stream ends before its version".to_owned(),
        )),
    }
}

/// The Macintosh code pages (Windows identifiers 10000 to 10082: Roman,
/// Japanese, Chinese, Korean, Arabic, Hebrew, Greek, Cyrillic and the
/// others), of which the decoder supports those it can validate.
const MAC_CODE_PAGES: std::ops::RangeInclusive<u32> = 10000..=10082;

/// The storages directly under the root: the embedded and linked objects.
fn count_root_storages(shared: &SharedOleFile) -> usize {
    let mut count = 0_usize;
    let _ = shared.visit_directory_entry_refs::<_, litchi_cfb::OleError>(
        &[],
        shared.directory_entry_count(),
        |entry| {
            if entry.entry_type == litchi_cfb::consts::STGTY_STORAGE
                && !entry.name.eq_ignore_ascii_case("PP97_DUALSTORAGE")
            {
                count += 1;
            }
            Ok(())
        },
    );
    count
}

/// A Windows LOGFONT charset applies to the bytes of each run using this
/// face. Macintosh entries supply a name only.
#[derive(Default)]
struct Font {
    name: Option<Arc<str>>,
    charset: Option<u8>,
    glyphs: Option<fn(u8) -> char>,
}

impl Font {
    fn code_page(&self, document: litchi_codepage::Mbcs) -> litchi_codepage::Mbcs {
        // Only explicit script charsets select a page. ANSI, DEFAULT,
        // SYMBOL, OEM and unknown values retain the document encoding.
        let id = match self.charset {
            Some(0x80) => 932,
            Some(0x81) => 949,
            Some(0x86) => 936,
            Some(0x88) => 950,
            Some(0xa1) => 1253,
            Some(0xa2) => 1254,
            Some(0xa3) => 1258,
            Some(0xb1) => 1255,
            Some(0xb2) => 1256,
            Some(0xba) => 1257,
            Some(0xcc) => 1251,
            Some(0xde) => 874,
            Some(0xee) => 1250,
            _ => return document,
        };
        litchi_codepage::Mbcs::new(id).unwrap_or(document)
    }
}

/// The text decoder of one read: the code page, and the repairs the read
/// records.
pub(crate) struct Decoder {
    code_page: litchi_codepage::Mbcs,
    malformed: Defect,
    fonts: Vec<Font>,
    pool: runs::Pool,
    compact: Vec<runs::Packed>,
    text: String,
    stream_start: usize,
    pub(crate) report: ToleranceReport,
}

impl Decoder {
    pub(crate) fn new(code_page: litchi_codepage::Mbcs, malformed: impl Into<Defect>) -> Self {
        Self {
            code_page,
            malformed: malformed.into(),
            fonts: Vec::new(),
            pool: Arc::default(),
            compact: Vec::new(),
            text: String::new(),
            stream_start: 0,
            report: ToleranceReport::default(),
        }
    }

    pub(crate) fn font(&mut self, index: u16, bytes: &[u8], charset: Option<u8>) {
        let bytes = bytes.split(|b| *b == 0).next().unwrap_or_default();
        let name = (!bytes.is_empty()).then(|| Arc::<str>::from(self.decode(bytes).as_ref()));
        // PowerPoint 95 stores the Symbol face in the document code
        // page. Its dingbat faces and the older release use glyph codes.
        let glyphs = match (&self.malformed, name.as_deref()) {
            (Defect::PowerPoint95(_), Some("Symbol")) | (_, None) => None,
            (_, Some(face)) => crate::powerpoint40::symbols::glyphs(face),
        };
        let index = usize::from(index);
        if self.fonts.len() <= index {
            self.fonts.resize_with(index + 1, Font::default);
        }
        self.fonts[index] = Font {
            name,
            charset,
            glyphs,
        };
    }

    /// Decode `bytes`, a malformed sequence as U+FFFD, recorded.
    pub(crate) fn decode<'b>(&mut self, bytes: &'b [u8]) -> std::borrow::Cow<'b, str> {
        let (text, malformed) = self.code_page.recover(bytes);
        if malformed {
            self.report.record(self.malformed, self.code_page.id());
        }
        text
    }
}

/// The decoded slides and the slide size.
pub(crate) struct Deck {
    pub(crate) slide_size: SlideSize,
    pub(crate) slides: Vec<Slide>,
    pub(crate) masters: Vec<Master>,
    pub(crate) pictures: usize,
}

fn read_deck(walk: &mut Walk<'_>, text: &mut Decoder) -> Result<Deck> {
    let root = walk.root()?;
    let top = walk.children(&root, 1)?;
    let document = top
        .iter()
        .find(|record| record.record_type == records::DOCUMENT && record.is_container())
        .ok_or_else(|| records::corrupt(0, "the root record holds no Document record"))?;
    let children = walk.children(document, 2)?;
    let slide_size = children
        .iter()
        .find(|record| record.record_type == records::DOCUMENT_ATOM)
        .map(|atom| atom.payload(walk))
        .transpose()?
        .and_then(|bytes| read_i32_pair(&bytes))
        .map(|(width, height)| SlideSize { width, height })
        .ok_or_else(|| records::corrupt(document.offset, "the Document holds no DocumentAtom"))?;
    let mut pictures = 0_usize;
    for environment in children
        .iter()
        .filter(|record| record.record_type == records::ENVIRONMENT)
    {
        for collection in walk.children(environment, 3)? {
            if collection.record_type == records::FONT_COLLECTION && collection.reference == 25 {
                let mut face = None;
                for item in walk.children(&collection, 4)? {
                    if item.record_type == records::FONT {
                        face = walk
                            .children(&item, 5)?
                            .into_iter()
                            .find(|atom| atom.record_type == records::FONT_ATOM)
                            .map(|atom| atom.payload(walk))
                            .transpose()?;
                    } else if item.record_type == records::COLLECTION_INDEX
                        && let Some(data) = face.take()
                        && let Some(name) = data.get(28..60)
                        && let Ok(index) = u16::try_from(item.reference)
                    {
                        // lfCharSet precedes the four precision and family fields.
                        text.font(index, name, Some(data[23]));
                    }
                }
            } else if collection.record_type == records::PICTURE_COLLECTION {
                pictures += walk
                    .children(&collection, 4)?
                    .iter()
                    .filter(|record| record.record_type == records::PICTURE)
                    .count();
            }
        }
    }
    let mut lists = children.iter().filter(|record| {
        record.record_type == records::LIST && record.reference == records::SLIDE_LIST_REFERENCE
    });
    let list = lists
        .next()
        .ok_or_else(|| records::corrupt(document.offset, "the Document holds no slide list"))?;
    if lists.next().is_some() {
        return Err(records::corrupt(document.offset, "duplicate slide list"));
    }
    let entries = read_list(walk, list)?;
    let mut slides = Vec::new();
    slides
        .try_reserve_exact(entries.len() - 1)
        .map_err(|_| Error::AllocationFailed("PowerPoint 95 slides"))?;
    for record in entries
        .iter()
        .filter(|record| record.record_type == records::SLIDE && record.is_container())
    {
        let number = slides.len() + 1;
        slides.push(read_slide(walk, record, number, text)?);
    }
    let masters = read_masters(walk, &children, text)?;
    Ok(Deck {
        masters,
        slide_size,
        slides,
        pictures,
    })
}

/// The count covers all page entries, excluding the count atom itself.
fn read_list(walk: &mut Walk<'_>, list: &Record) -> Result<Vec<Record>> {
    let entries = walk.children(list, 3)?;
    let is_page = |entry: &Record| {
        entry.record_type == records::SLIDE
            || (list.reference == records::MASTER_LIST_REFERENCE
                && entry.record_type == records::MAIN_MASTER)
    };
    let mut counts = entries
        .iter()
        .filter(|r| r.record_type == records::LIST_COUNT);
    let count = counts
        .next()
        .map(|r| r.payload(walk))
        .transpose()?
        .and_then(|bytes| bytes.as_ref().try_into().ok())
        .map(u32::from_le_bytes)
        .and_then(|n| usize::try_from(n).ok())
        .ok_or_else(|| records::corrupt(list.offset, "missing or invalid page count"))?;
    if counts.next().is_some()
        || count != entries.len() - 1
        || entries
            .iter()
            .any(|r| r.record_type != records::LIST_COUNT && (!is_page(r) || !r.is_container()))
    {
        return Err(records::corrupt(
            list.offset,
            "invalid slide or master list entries or count",
        ));
    }
    Ok(entries)
}

fn read_masters(
    walk: &mut Walk<'_>,
    children: &[Record],
    decoder: &mut Decoder,
) -> Result<Vec<Master>> {
    use crate::master::Kind;
    let mut masters = Vec::new();
    let mut read = |walk: &mut Walk<'_>, record: &Record, depth, kind| -> Result<()> {
        let (page, _) = Page::read(walk, record, depth, decoder)?;
        masters
            .try_reserve(1)
            .map_err(|_| Error::AllocationFailed("PowerPoint masters"))?;
        masters.push(Master {
            kind,
            texts: page.texts,
            shape_count: page.shapes,
        });
        Ok(())
    };
    for child in children {
        match (child.record_type, child.reference) {
            (records::LIST, records::MASTER_LIST_REFERENCE) => {
                for entry in read_list(walk, child)? {
                    match entry.record_type {
                        records::MAIN_MASTER => read(walk, &entry, 4, Kind::Main)?,
                        records::SLIDE => read(walk, &entry, 4, Kind::Title)?,
                        _ => {},
                    }
                }
            },
            (records::NOTES, 39) => read(walk, child, 3, Kind::Notes)?,
            (records::HANDOUT, 27) => read(walk, child, 3, Kind::Handout)?,
            _ => {},
        }
    }
    Ok(masters)
}

fn read_slide(
    walk: &mut Walk<'_>,
    slide: &Record,
    number: usize,
    text: &mut Decoder,
) -> Result<Slide> {
    let (page, note_record) = Page::read(walk, slide, 4, text)?;
    let notes = if let Some(record) = note_record {
        Page::read(walk, &record, 5, text)?.0
    } else {
        Page::default()
    };
    Ok(Slide {
        number,
        texts: page.texts,
        notes: notes.texts,
        shape_count: page.shapes,
    })
}

/// The shapes of one slide or notes page.
#[derive(Default)]
struct Page {
    texts: Vec<ShapeText>,
    shapes: usize,
}

impl Page {
    fn read(
        walk: &mut Walk<'_>,
        owner: &Record,
        depth: usize,
        text: &mut Decoder,
    ) -> Result<(Self, Option<Record>)> {
        let mut children = walk.cursor(owner, depth)?;
        let mut drawing = None;
        let mut notes = None;
        while let Some(child) = children.next(walk)? {
            match child.record_type {
                records::DRAWING if drawing.replace(child).is_some() => {
                    return Err(records::corrupt(owner.offset, "duplicate page drawing"));
                },
                records::NOTES if notes.replace(child).is_some() => {
                    return Err(records::corrupt(owner.offset, "duplicate notes page"));
                },
                _ => {},
            }
        }
        let drawing =
            drawing.ok_or_else(|| records::corrupt(owner.offset, "missing page drawing"))?;
        let mut page = Self::default();
        page.read_drawing(walk, &drawing, depth + 1, text)?;
        Ok((page, notes))
    }

    /// Read the shapes of a drawing, or of a group's shape list, at `depth`.
    fn read_drawing(
        &mut self,
        walk: &mut Walk<'_>,
        drawing: &Record,
        depth: usize,
        text: &mut Decoder,
    ) -> Result<()> {
        if !drawing.is_container() {
            return Err(records::corrupt(
                drawing.offset,
                "drawing is not a container",
            ));
        }
        let mut shapes = walk.cursor(drawing, depth)?;
        while let Some(shape) = shapes.next(walk)? {
            match shape.record_type {
                records::LIST_COUNT => {},
                records::GROUP if shape.is_container() => {
                    self.shapes += 1;
                    let mut parts = walk.cursor(&shape, depth + 1)?;
                    while let Some(part) = parts.next(walk)? {
                        if matches!(part.record_type, records::DRAWING | records::LIST) {
                            self.read_drawing(walk, &part, depth + 2, text)?;
                        }
                    }
                },
                records::SHAPE | records::PLACEHOLDER if shape.is_container() => {
                    self.shapes += 1;
                    if let Some(shape_text) = read_shape_text(walk, &shape, depth + 1, text)? {
                        if self.texts.is_empty() {
                            self.texts
                                .try_reserve_exact(2)
                                .map_err(|_| Error::AllocationFailed("PowerPoint 95 text"))?;
                        }
                        self.texts
                            .try_reserve(1)
                            .map_err(|_| Error::AllocationFailed("PowerPoint 95 text"))?;
                        self.texts.push(shape_text);
                    }
                },
                records::SHAPE | records::PLACEHOLDER | records::GROUP => {
                    return Err(records::corrupt(shape.offset, "shape is not a container"));
                },
                _ => self.shapes += 1,
            }
        }
        Ok(())
    }
}

/// The text of a shape or placeholder, `None` when it holds none.
fn read_shape_text(
    walk: &mut Walk<'_>,
    shape: &Record,
    depth: usize,
    text: &mut Decoder,
) -> Result<Option<ShapeText>> {
    let mut children = walk.cursor(shape, depth)?;
    let mut placement = None;
    let mut bounds = None;
    let mut body = None;
    while let Some(child) = children.next(walk)? {
        match child.record_type {
            records::SHAPE_BOUNDS => bounds = read_bounds(&child.payload(walk)?),
            records::PLACEHOLDER_ATOM if shape.record_type == records::PLACEHOLDER => {
                placement = child.payload(walk)?.first().copied();
            },
            records::TEXT => {
                if body.replace(child).is_some() {
                    return Err(records::corrupt(child.offset, "duplicate shape text"));
                }
            },
            _ => {},
        }
    }
    let Some(body) = body else { return Ok(None) };
    let Some(characters) = find_characters(walk, &body, depth + 1, text)? else {
        return Ok(None);
    };
    let role = match (shape.record_type, placement) {
        (records::PLACEHOLDER, Some(1 | 3 | TITLE | CENTRE_TITLE)) => TextRole::Title,
        (records::PLACEHOLDER, _) => TextRole::Body,
        _ => TextRole::TextBox,
    };
    Ok(Some(ShapeText {
        role,
        placement,
        bounds,
        text: characters.text,
        runs: characters.runs,
    }))
}

/// The title placement identifier on a slide.
const TITLE: u8 = 12;
/// The centred-title placement identifier on a title slide.
const CENTRE_TITLE: u8 = 15;

/// The characters of the text body among a shape's `children`.
fn find_characters(
    walk: &mut Walk<'_>,
    text: &Record,
    depth: usize,
    decoder: &mut Decoder,
) -> Result<Option<RichText>> {
    let mut parts = walk.cursor(text, depth)?;
    let mut result = None;
    while let Some(body) = parts.next(walk)? {
        if !records::TEXT_BODIES.contains(&body.record_type) {
            continue;
        }
        let mut children = walk.cursor(&body, depth + 1)?;
        let mut runs = None;
        while let Some(child) = children.next(walk)? {
            if child.record_type == records::TEXT_RUNS && runs.replace(child).is_some() {
                return Err(records::corrupt(child.offset, "duplicate text runs"));
            }
        }
        if result.is_some() {
            return Err(records::corrupt(body.offset, "duplicate text body"));
        }
        let runs = runs.ok_or_else(|| records::corrupt(body.offset, "text body without runs"))?;
        result = Some(runs::read(walk, &runs, depth + 2, decoder)?);
    }
    Ok(result)
}

/// The rectangle of a shape-bounds atom, when its edges are ordered.
fn read_bounds(payload: &[u8]) -> Option<Bounds> {
    let field = |index: usize| {
        let bytes = payload.get(index * 4..index * 4 + 4)?;
        Some(i32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
    };
    let bounds = Bounds {
        left: field(3)?,
        top: field(4)?,
        right: field(5)?,
        bottom: field(6)?,
    };
    (bounds.left <= bounds.right && bounds.top <= bounds.bottom).then_some(bounds)
}

fn read_i32_pair(payload: &[u8]) -> Option<(i32, i32)> {
    let bytes = payload.get(..8)?;
    Some((
        i32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]),
        i32::from_le_bytes([bytes[4], bytes[5], bytes[6], bytes[7]]),
    ))
}
