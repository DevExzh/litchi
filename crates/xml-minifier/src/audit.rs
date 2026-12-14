//! Bounded verification of the repository's compact XML output contract.
//!
//! Character data and CDATA are never normalized. Plain spaces inside the
//! document element remain content; whitespace outside the document element,
//! and whitespace-only nodes containing CR, LF, or tab outside an inherited
//! `xml:space="preserve"` scope, are classified as structural formatting.

use core::{fmt, mem::size_of, ops::Range};
use quick_xml::Reader;
use quick_xml::XmlVersion;
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, Event};
use std::io::{self, BufRead, Read};

use crate::xml_attributes::BytesStartExt as _;
use namespaces::{Namespaces, Prefixed};

mod namespaces;
mod successor;
mod wellformed;

pub use successor::{IndexDepth, VerifiedInsertion};

/// Finite resource budgets for one XML document.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct Limits {
    attributes: usize,
    bytes: usize,
    depth: usize,
    element_attributes: usize,
    events: usize,
    text_bytes: usize,
    token_bytes: usize,
}

impl Limits {
    /// Hard ceiling for aggregate attributes.
    pub const ATTRIBUTE_CEILING: usize = 1_000_000;
    /// Hard ceiling for one XML document in bytes.
    pub const BYTE_CEILING: usize = 256 * 1024 * 1024;
    /// Hard ceiling for element nesting.
    pub const DEPTH_CEILING: usize = 4_096;
    /// Default limit for the attributes of one start or empty-element tag.
    ///
    /// The largest element in the repository's 7,162 real OOXML members
    /// carries 37 attributes (36 of them namespace declarations), and the
    /// widest ECMA-376 element types declare about 70. The default leaves a
    /// wide margin above both while keeping the worst case of the parser's
    /// per-tag duplicate check small.
    pub const DEFAULT_ELEMENT_ATTRIBUTES: usize = 1_024;
    /// Hard ceiling for the attributes of one start or empty-element tag.
    ///
    /// quick-xml checks a tag's attribute names for duplicates with an
    /// unkeyed hash pre-filter, so a tag whose names were chosen to collide
    /// costs time quadratic in its attribute count. The ceiling bounds that
    /// worst case for any configuration.
    pub const ELEMENT_ATTRIBUTE_CEILING: usize = 4_096;
    /// Hard ceiling for parser events.
    pub const EVENT_CEILING: usize = 4_000_000;
    /// Hard ceiling for aggregate character-data bytes.
    pub const TEXT_BYTE_CEILING: usize = 256 * 1024 * 1024;
    /// Hard ceiling for one lexical token in bytes.
    pub const TOKEN_BYTE_CEILING: usize = 64 * 1024 * 1024;

    /// Creates an explicit limit profile.
    ///
    /// The per-element attribute limit takes its default,
    /// [`Self::DEFAULT_ELEMENT_ATTRIBUTES`]; set it with [`Builder::limit`]
    /// or narrow it with [`Self::narrow`] and
    /// [`Resource::ElementAttributes`].
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when any requested value exceeds its immutable
    /// hard ceiling.
    pub fn new(
        max_bytes: usize,
        max_depth: usize,
        max_events: usize,
        max_attributes: usize,
        max_token_bytes: usize,
        max_text_bytes: usize,
    ) -> Result<Self, ConfigError> {
        let limits = Self {
            attributes: max_attributes,
            bytes: max_bytes,
            depth: max_depth,
            element_attributes: Self::DEFAULT_ELEMENT_ATTRIBUTES,
            events: max_events,
            text_bytes: max_text_bytes,
            token_bytes: max_token_bytes,
        };
        limits.check()?;
        Ok(limits)
    }

    /// Starts a safe fallible limit builder from the default profile.
    #[must_use]
    pub fn builder() -> Builder {
        Builder::default()
    }

    /// Returns the immutable hard ceiling for `resource`.
    #[must_use]
    pub const fn ceiling(resource: Resource) -> usize {
        match resource {
            Resource::Attributes => Self::ATTRIBUTE_CEILING,
            Resource::Bytes => Self::BYTE_CEILING,
            Resource::Depth => Self::DEPTH_CEILING,
            Resource::ElementAttributes => Self::ELEMENT_ATTRIBUTE_CEILING,
            Resource::Events => Self::EVENT_CEILING,
            Resource::TextBytes => Self::TEXT_BYTE_CEILING,
            Resource::TokenBytes => Self::TOKEN_BYTE_CEILING,
        }
    }

    /// Narrows one resource without permitting an increase.
    #[must_use]
    pub const fn narrow(mut self, resource: Resource, maximum: usize) -> Self {
        match resource {
            Resource::Attributes => self.attributes = minimum(self.attributes, maximum),
            Resource::Bytes => self.bytes = minimum(self.bytes, maximum),
            Resource::Depth => self.depth = minimum(self.depth, maximum),
            Resource::ElementAttributes => {
                self.element_attributes = minimum(self.element_attributes, maximum);
            },
            Resource::Events => self.events = minimum(self.events, maximum),
            Resource::TextBytes => self.text_bytes = minimum(self.text_bytes, maximum),
            Resource::TokenBytes => self.token_bytes = minimum(self.token_bytes, maximum),
        }
        self
    }

    const fn bounded(
        bytes: usize,
        depth: usize,
        events: usize,
        attributes: usize,
        token_bytes: usize,
        text_bytes: usize,
    ) -> Self {
        Self {
            attributes,
            bytes,
            depth,
            element_attributes: Self::DEFAULT_ELEMENT_ATTRIBUTES,
            events,
            text_bytes,
            token_bytes,
        }
    }

    fn check(self) -> Result<(), ConfigError> {
        for resource in [
            Resource::Bytes,
            Resource::Depth,
            Resource::Events,
            Resource::Attributes,
            Resource::ElementAttributes,
            Resource::TokenBytes,
            Resource::TextBytes,
        ] {
            let requested = self.value(resource);
            let ceiling = Self::ceiling(resource);
            if requested > ceiling {
                return Err(ConfigError {
                    ceiling,
                    requested,
                    resource,
                });
            }
        }
        Ok(())
    }

    const fn value(self, resource: Resource) -> usize {
        match resource {
            Resource::Attributes => self.attributes,
            Resource::Bytes => self.bytes,
            Resource::Depth => self.depth,
            Resource::ElementAttributes => self.element_attributes,
            Resource::Events => self.events,
            Resource::TextBytes => self.text_bytes,
            Resource::TokenBytes => self.token_bytes,
        }
    }

    /// Maximum number of attributes in the document.
    #[must_use]
    pub const fn max_attributes(self) -> usize {
        self.attributes
    }

    /// Maximum input size in bytes.
    #[must_use]
    pub const fn max_bytes(self) -> usize {
        self.bytes
    }

    /// Maximum element nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> usize {
        self.depth
    }

    /// Maximum number of attributes on one start or empty-element tag,
    /// namespace declarations included.
    #[must_use]
    pub const fn max_element_attributes(self) -> usize {
        self.element_attributes
    }

    /// Maximum number of parser events.
    #[must_use]
    pub const fn max_events(self) -> usize {
        self.events
    }

    /// Maximum aggregate character-data bytes.
    #[must_use]
    pub const fn max_text_bytes(self) -> usize {
        self.text_bytes
    }

    /// Maximum bytes in one lexical token.
    #[must_use]
    pub const fn max_token_bytes(self) -> usize {
        self.token_bytes
    }

    /// Returns a checked upper bound for the streaming auditor's dynamic
    /// parser buffers.
    ///
    /// The bound includes the reusable event buffer (`max_token_bytes + 1`),
    /// quick-xml's retained open-element names (at most one token-sized name
    /// per admitted depth, with geometric `Vec` capacity), its open-name
    /// indexes, the bounded lexical capture and exposed source window, the
    /// conservative spare token window, the geometric attribute-name
    /// `Range<usize>` tracker and large-tag hash prefilter (including a
    /// fourfold capacity/control-byte factor and an eight-entry minimum), two
    /// transient token-sized decoded and normalized attribute-value buffers, and this
    /// auditor's inherited `xml:space` stack. Counting the reusable event
    /// buffer, these dynamic token windows are bounded by six token capacities.
    /// Attribute duplicate-check scratch is per lexical event, rather than an
    /// aggregate document allocation. The parser cannot expose more attribute
    /// entries in one event than the bounded token window, so its range and hash
    /// capacities use `min(max_attributes, max_token_bytes + 1)`. The aggregate
    /// attribute counter still uses `max_attributes` and therefore retains its
    /// document-wide acceptance policy.
    /// The three-byte BOM probe fits the conservative 12-byte fixed allowance
    /// retained from the earlier streaming auditor. The caller's
    /// `BufRead` storage, other fixed-size parser values, allocator metadata,
    /// and error strings are outside this bound.
    /// `None` means the checked arithmetic could not represent the envelope in
    /// `usize`. This is a size envelope; it does not make quick-xml's internal
    /// allocations fallible.
    #[must_use]
    pub fn streaming_memory_upper_bound(self) -> Option<usize> {
        let token = self.token_bytes.checked_add(1)?;
        let levels = self.depth.checked_add(1)?;
        let event_and_attribute_scratch = token.checked_mul(6)?;
        let open_names = levels.checked_mul(token)?.checked_mul(2)?.max(8);
        let open_indexes = self
            .depth
            .checked_add(1)?
            .checked_mul(size_of::<usize>())?
            .checked_mul(2)?
            .max(4 * size_of::<usize>());
        let spaces = self
            .depth
            .checked_add(1)?
            .checked_mul(size_of::<Space>())?
            .checked_mul(2)?
            .max(8 * size_of::<Space>());
        let per_event_attributes = self.attributes.min(token);
        let attribute_entries = per_event_attributes.checked_add(1)?;
        let attribute_range_size = size_of::<Range<usize>>();
        let attribute_ranges = attribute_entries
            .checked_mul(attribute_range_size)?
            .checked_mul(2)?
            .max(4 * attribute_range_size);
        let attribute_hash_entry = size_of::<u64>().checked_add(size_of::<u8>())?;
        let attribute_hashes = attribute_entries
            .checked_mul(attribute_hash_entry)?
            .checked_mul(4)?
            .max(attribute_hash_entry.checked_mul(8)?);
        event_and_attribute_scratch
            .checked_add(open_names)?
            .checked_add(open_indexes)?
            .checked_add(spaces)
            .and_then(|total| total.checked_add(attribute_ranges))
            .and_then(|total| total.checked_add(attribute_hashes))
            .and_then(|total| total.checked_add(12))
    }
}

impl Default for Limits {
    fn default() -> Self {
        Self::bounded(
            32 * 1024 * 1024,
            256,
            1_000_000,
            250_000,
            4 * 1024 * 1024,
            16 * 1024 * 1024,
        )
    }
}

/// Fallible construction of one bounded [`Limits`] profile.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
pub struct Builder {
    limits: Limits,
}

impl Builder {
    /// Sets the aggregate attribute limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn attributes(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::Attributes, maximum)
    }

    /// Builds the checked profile without allocation.
    #[must_use]
    pub const fn build(self) -> Limits {
        self.limits
    }

    /// Sets the input-byte limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn bytes(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::Bytes, maximum)
    }

    /// Sets the element-depth limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn depth(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::Depth, maximum)
    }

    /// Sets the limit on the attributes of one start or empty-element tag.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn element_attributes(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::ElementAttributes, maximum)
    }

    /// Sets the parser-event limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn events(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::Events, maximum)
    }

    /// Sets one typed resource limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the resource's immutable
    /// ceiling.
    pub fn limit(self, resource: Resource, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(resource, maximum)
    }

    /// Sets the aggregate character-data limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn text_bytes(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::TextBytes, maximum)
    }

    /// Sets the single-token byte limit.
    ///
    /// # Errors
    ///
    /// Returns [`ConfigError`] when `maximum` exceeds the immutable ceiling.
    pub fn token_bytes(self, maximum: usize) -> Result<Self, ConfigError> {
        self.setting(Resource::TokenBytes, maximum)
    }

    fn setting(mut self, resource: Resource, maximum: usize) -> Result<Self, ConfigError> {
        let ceiling = Limits::ceiling(resource);
        if maximum > ceiling {
            return Err(ConfigError {
                ceiling,
                requested: maximum,
                resource,
            });
        }
        match resource {
            Resource::Attributes => self.limits.attributes = maximum,
            Resource::Bytes => self.limits.bytes = maximum,
            Resource::Depth => self.limits.depth = maximum,
            Resource::ElementAttributes => self.limits.element_attributes = maximum,
            Resource::Events => self.limits.events = maximum,
            Resource::TextBytes => self.limits.text_bytes = maximum,
            Resource::TokenBytes => self.limits.token_bytes = maximum,
        }
        Ok(self)
    }
}

/// Invalid limit configuration above an immutable hard ceiling.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ConfigError {
    ceiling: usize,
    requested: usize,
    resource: Resource,
}

impl ConfigError {
    /// Immutable ceiling that was exceeded.
    #[must_use]
    pub const fn ceiling(self) -> usize {
        self.ceiling
    }

    /// Requested value.
    #[must_use]
    pub const fn requested(self) -> usize {
        self.requested
    }

    /// Resource whose ceiling was exceeded.
    #[must_use]
    pub const fn resource(self) -> Resource {
        self.resource
    }
}

impl fmt::Display for ConfigError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(
            formatter,
            "XML {:?} limit {} exceeds hard ceiling {}",
            self.resource, self.requested, self.ceiling
        )
    }
}

impl std::error::Error for ConfigError {}

/// A resource governed by [`Limits`].
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum Resource {
    /// Total attribute count.
    Attributes,
    /// Input byte length.
    Bytes,
    /// Element nesting depth.
    Depth,
    /// Attributes on one start or empty-element tag, namespace declarations
    /// included. Checked as each attribute is read, so a tag over the limit
    /// is refused at its first surplus attribute.
    ElementAttributes,
    /// Parser event count.
    Events,
    /// Aggregate character-data bytes.
    TextBytes,
    /// One lexical token's byte length.
    TokenBytes,
}

/// A lexically provable compactness defect.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum Kind {
    /// Provably structural whitespace outside `xml:space="preserve"`.
    FormattingWhitespace,
    /// A whitespace-only text node contains only spaces, so a schema-neutral
    /// auditor cannot prove whether it is content or indentation.
    AmbiguousWhitespace,
    /// Attribute boundaries do not use exactly one ASCII space.
    AttributeSeparation,
    /// Whitespace occurs immediately before `>`, `/>`, or an end-tag close.
    WhitespaceBeforeClose,
}

/// Location and category of a compactness defect.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct Violation {
    kind: Kind,
    offset: usize,
}

impl Violation {
    /// The stable defect category.
    #[must_use]
    pub const fn kind(self) -> Kind {
        self.kind
    }

    /// Zero-based byte offset in the original XML.
    #[must_use]
    pub const fn offset(self) -> usize {
        self.offset
    }
}

/// Failure to parse or verify a compact XML document.
#[derive(Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum Error {
    /// A finite audit budget was exceeded.
    Limit {
        /// Governed resource.
        resource: Resource,
        /// Configured inclusive limit.
        limit: usize,
        /// First observed value beyond the limit.
        actual: usize,
        /// Byte offset at which accounting failed.
        offset: usize,
    },
    /// The input was not UTF-8 XML.
    Encoding {
        /// First invalid UTF-8 byte.
        valid_up_to: usize,
    },
    /// XML parsing or document-structure validation failed.
    Malformed {
        /// Parser byte offset.
        offset: usize,
        /// Bounded-by-input parser diagnostic.
        detail: String,
    },
    /// XML is valid but violates the compact output contract.
    NotCompact(Violation),
    /// DTD and DOCTYPE declarations are ineligible for compact package XML.
    Doctype {
        /// Zero-based byte offset of the declaration.
        offset: usize,
    },
    /// A bounded audit buffer could not reserve its configured capacity.
    Allocation,
}

impl Error {
    /// Whether a finite audit resource budget was exceeded.
    ///
    /// The resource, configured limit, observation and offset remain available
    /// in [`Self::Limit`]. This predicate lets wrappers classify a borrowed
    /// audit failure without replacing its typed diagnostic.
    ///
    /// ```
    /// use xml_minifier::audit::{Error, Resource};
    /// let error = Error::Limit {
    ///     resource: Resource::TokenBytes,
    ///     limit: 8,
    ///     actual: 9,
    ///     offset: 10,
    /// };
    /// assert!(error.is_limit());
    /// ```
    pub const fn is_limit(&self) -> bool {
        matches!(self, Self::Limit { .. })
    }

    /// Whether reserving an audit buffer failed.
    ///
    /// ```
    /// use xml_minifier::audit::Error;
    /// assert!(Error::Allocation.is_allocation());
    /// assert!(!Error::Encoding { valid_up_to: 0 }.is_allocation());
    /// ```
    pub const fn is_allocation(&self) -> bool {
        matches!(self, Self::Allocation)
    }

    fn malformed(offset: usize, detail: impl Into<String>) -> Self {
        Self::Malformed {
            offset,
            detail: detail.into(),
        }
    }
}

impl fmt::Display for Error {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Limit {
                resource,
                limit,
                actual,
                offset,
            } => write!(
                formatter,
                "XML {resource:?} limit {limit} exceeded by {actual} at byte {offset}"
            ),
            Self::Encoding { valid_up_to } => {
                write!(formatter, "XML is not UTF-8 at byte {valid_up_to}")
            },
            Self::Malformed { offset, detail } => {
                write!(formatter, "malformed XML at byte {offset}: {detail}")
            },
            Self::NotCompact(violation) => write!(
                formatter,
                "noncompact XML {:?} at byte {}",
                violation.kind, violation.offset
            ),
            Self::Doctype { offset } => {
                write!(
                    formatter,
                    "DTD and DOCTYPE are not allowed at byte {offset}"
                )
            },
            Self::Allocation => {
                formatter.write_str("could not reserve the bounded XML depth stack")
            },
        }
    }
}

impl std::error::Error for Error {}

/// Failure returned by the streaming XML auditor.
///
/// A source failure remains an [`Input`](StreamError::Input) error so callers
/// can distinguish a
/// transport or decompression failure from XML validation. Resource windows,
/// parser failures, encoding failures, and compactness defects are returned as
/// [`Audit`](StreamError::Audit) errors. Streaming validation reports the first
/// failure observed
/// while consuming the source; this can differ from the error ordering of the
/// slice API when a later source byte has not yet been read.
#[derive(Debug)]
#[non_exhaustive]
pub enum StreamError {
    /// The supplied source returned an I/O failure.
    Input(io::Error),
    /// XML parsing, compactness, encoding, or finite-budget failure.
    Audit(Error),
}

impl fmt::Display for StreamError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Input(source) => write!(formatter, "XML input stream failed: {source}"),
            Self::Audit(source) => source.fmt(formatter),
        }
    }
}

impl std::error::Error for StreamError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Input(source) => Some(source),
            Self::Audit(source) => Some(source),
        }
    }
}

impl From<Error> for StreamError {
    fn from(source: Error) -> Self {
        Self::Audit(source)
    }
}

/// Accounting summary for a verified compact XML document.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
#[must_use]
pub struct Report {
    attributes: usize,
    bytes: usize,
    events: usize,
    max_depth: usize,
    text_bytes: usize,
}

impl Report {
    /// Total attributes parsed.
    #[must_use]
    pub const fn attributes(self) -> usize {
        self.attributes
    }

    /// Input bytes parsed.
    #[must_use]
    pub const fn bytes(self) -> usize {
        self.bytes
    }

    /// Parser events, including EOF.
    #[must_use]
    pub const fn events(self) -> usize {
        self.events
    }

    /// Greatest element nesting depth.
    #[must_use]
    pub const fn max_depth(self) -> usize {
        self.max_depth
    }

    /// Aggregate character-data bytes.
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum Space {
    Default,
    Preserve,
}

/// Which contracts one audit pass asserts.
///
/// `require_compact` selects whether provable compactness defects are
/// refused; every structural, encoding, DOCTYPE and finite-budget check runs
/// under every policy.
///
/// `well_formed` selects the complete well-formedness checks of XML 1.0
/// (Fifth Edition) and Namespaces in XML 1.0 (Third Edition) that quick-xml's
/// tokenizer does not make: legal characters, names, references, attribute
/// values, `]]>`, the XML declaration's place and grammar, processing
/// instruction targets, comments and namespace constraints. Only the source
/// policy makes them. The authored and default policies keep the historical
/// tokenizer-level checks, because their callers also audit fragments: markup
/// wrapped in a synthetic element before it is spliced into a document whose
/// declarations it relies on, whole documents wrapped the same way, and
/// streamed pieces of a generated document (see [`verify_authored`]).
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
struct Policy {
    reject_ambiguous_space: bool,
    require_compact: bool,
    well_formed: bool,
}

impl Policy {
    /// Authored bytes: compact, and whitespace-only space runs are ambiguous.
    const AUTHORED: Self = Self {
        reject_ambiguous_space: true,
        require_compact: true,
        well_formed: false,
    };
    /// The historical default: compact, ambiguous space runs admitted.
    const COMPACT: Self = Self {
        reject_ambiguous_space: false,
        require_compact: true,
        well_formed: false,
    };
    /// Producer bytes: complete well-formedness and budgets, no compactness
    /// contract.
    ///
    /// [`verify_source_replacement`] proves a replacement from a scan of one
    /// window, and that proof relies on every check under this policy reading
    /// only what the invariant at [`scan`] lists: the token's own bytes, the
    /// element depth, the aggregate counters, the listed uses of `spaces` and
    /// `roots`, and two pieces of position state that a window replays
    /// exactly — whether the token is the document's first (never, in a
    /// window) and the namespace bindings in scope (copied from the original's
    /// audit where the window starts). A new check that reads more (a token's
    /// offset or ordinal, whether another token was seen, the `xml:space`
    /// scope) must be replayed into [`State::within`] and `Window::prove`, or
    /// must make `verify_source_replacement` fall back to the complete scan.
    const SOURCE: Self = Self {
        reject_ambiguous_space: false,
        require_compact: false,
        well_formed: true,
    };
}

struct State {
    ambiguous_space_offset: Option<usize>,
    attributes: usize,
    depth: usize,
    /// No token has been read yet: the only place an XML declaration may
    /// stand. Read only under the source policy.
    document_start: bool,
    events: usize,
    max_depth: usize,
    /// The namespace prefix bindings in scope, created by the first start
    /// tag under the source policy and never under the others.
    namespaces: Option<Namespaces>,
    /// The prefixed attributes of the start tag being checked; emptied for
    /// each tag and kept only to reuse its allocation.
    prefixed: Vec<Prefixed>,
    roots: usize,
    spaces: Vec<Space>,
    text_bytes: usize,
    text_run_has_explicit_content: bool,
}

impl State {
    fn new() -> Self {
        Self {
            ambiguous_space_offset: None,
            attributes: 0,
            depth: 0,
            document_start: true,
            events: 0,
            max_depth: 0,
            namespaces: None,
            prefixed: Vec::new(),
            roots: 0,
            spaces: Vec::new(),
            text_bytes: 0,
            text_run_has_explicit_content: false,
        }
    }

    /// The state in which a window is scanned under the source policy: inside
    /// `depth` open elements of a document whose element has been seen, with
    /// `namespaces` in scope.
    ///
    /// Every field is set explicitly, so that a new field forces a decision
    /// about how a window replays it; the invariant at [`scan`] says which
    /// state a source-policy check may read.
    fn within(depth: usize, namespaces: Namespaces) -> Self {
        Self {
            // Replayed exactly: the window starts at this depth.
            depth,
            // Replayed exactly: a window starts inside the document element,
            // never at the start of the document, so a declaration in it is
            // refused as the complete scan refuses it.
            document_start: false,
            // Replayed exactly: the bindings in scope where the window starts,
            // copied from the original's audit there. The window's ancestors
            // declared them in start tags that precede the window, which the
            // replacement repeats byte for byte.
            namespaces: Some(namespaces),
            // Per-tag scratch, emptied before every start tag.
            prefixed: Vec::new(),
            // Reported, never checked.
            max_depth: depth,
            // Read only at depth zero, which a window never reaches.
            roots: 1,
            // The window's own charges, which `Window::prove` re-totals with
            // the original's.
            attributes: 0,
            events: 0,
            text_bytes: 0,
            // Empty on purpose: an end tag that would close an enclosing
            // element finds no entry and is refused, so a window must be
            // balanced. The inherited `xml:space` scope the entries would
            // carry serves only compactness checks.
            spaces: Vec::new(),
            // Whitespace-run state, read only by compactness checks.
            ambiguous_space_offset: None,
            text_run_has_explicit_content: false,
        }
    }

    /// Reinitializes reusable replacement-window state without giving up the
    /// capacities of its per-window scratch vectors.
    ///
    /// The exhaustive literal makes a new state field force a decision about
    /// reset semantics. The namespace snapshot is the only state carried in
    /// from the original audit.
    fn reset_within(&mut self, depth: usize, namespaces: Namespaces) {
        let mut prefixed = core::mem::take(&mut self.prefixed);
        let mut spaces = core::mem::take(&mut self.spaces);
        prefixed.clear();
        spaces.clear();
        *self = Self {
            ambiguous_space_offset: None,
            attributes: 0,
            depth,
            document_start: false,
            events: 0,
            max_depth: depth,
            namespaces: Some(namespaces),
            prefixed,
            roots: 1,
            spaces,
            text_bytes: 0,
            text_run_has_explicit_content: false,
        };
    }

    fn current_space(&self) -> Space {
        self.spaces.last().copied().unwrap_or(Space::Default)
    }
}

/// Parses `input` and rejects the first compactness or resource defect.
///
/// This function is an auditor, not a postprocessor: it never changes input
/// and therefore cannot silently rewrite opaque or mixed-content XML.
///
/// Its structural checks are quick-xml's tokenizer, matched end tags, one
/// document element, character data only inside it, the attribute grammar
/// and a valid `xml:space`. It does not make the complete well-formedness
/// checks of [`verify_source`], so that fragments, whose namespace
/// declarations belong to an enclosing document, can be audited too.
///
/// # Errors
///
/// Returns [`Error`] for invalid UTF-8, malformed XML, a finite resource-limit
/// breach, or the first compactness violation.
pub fn verify(input: &[u8], limits: Limits) -> Result<Report, Error> {
    verify_with_policy(input, limits, Policy::COMPACT)
}

/// Verifies XML that is about to be published from authored or changed bytes.
///
/// Unlike [`verify`], this refuses whitespace-only text nodes made entirely of
/// spaces outside `xml:space="preserve"`. Such nodes can be semantic in mixed
/// content, but a schema-neutral publication boundary cannot distinguish them
/// from formatting indentation. Authors that require those spaces must make
/// the preservation intent explicit with `xml:space="preserve"`.
///
/// Like [`verify`], it makes the tokenizer-level structural checks and not
/// the complete well-formedness checks of [`verify_source`]. Its callers also
/// audit fragments: markup wrapped in a synthetic element before it is
/// spliced into a document that declares its namespace prefixes, whole
/// documents wrapped the same way, and the streamed pieces of a generated
/// document. None of those is a complete document on its own, so an
/// undeclared prefix or a nested declaration there is not a defect of the
/// audited bytes.
///
/// # Errors
///
/// Returns [`Error`] for every failure reported by [`verify`], or
/// [`Kind::AmbiguousWhitespace`] when authored whitespace cannot be classified.
pub fn verify_authored(input: &[u8], limits: Limits) -> Result<Report, Error> {
    verify_with_policy(input, limits, Policy::AUTHORED)
}

/// Verifies XML a package already holds and that this library did not author.
///
/// This is the publication audit for *source* bytes: the payload a producer
/// wrote, which publication either republishes or replaces. It performs every
/// structural and finite-budget check [`verify`] performs — UTF-8, well-formed
/// XML, exactly one document element, character data only inside it, no DTD or
/// DOCTYPE, and each [`Limits`] budget — and does **not** assert this
/// repository's compact output contract.
///
/// Well-formed here means well-formed under XML 1.0 (Fifth Edition) and
/// namespace-well-formed under Namespaces in XML 1.0 (Third Edition), for a
/// complete document without a DTD, which the tokenizer-level checks of
/// [`verify`] do not establish on their own: every character is an XML
/// `Char`; element and attribute names are qualified names, and
/// processing-instruction targets are names without a colon other than
/// `xml`; every reference names one of the five predefined entities or a
/// legal character, and none stands outside the document element; attribute
/// values hold no `<`; character data holds no `]]>`; comments hold no `--`
/// and do not end with `-`; an XML declaration stands only at the start of
/// the document and declares version `1.x`, then optionally the UTF-8
/// encoding this audit reads and `standalone`, in that order; every prefix is
/// declared, no prefix is undeclared, the `xml` and `xmlns` prefixes and
/// namespace names are used only as reserved, and no element carries two
/// attributes with the same namespace name and local name. Each defect is an
/// [`Error::Malformed`] at its offset.
///
/// These checks keep the audit's time linear in the input's length, in
/// expectation over hash keys drawn at random for each audit:
///
/// * one pass finds illegal characters and the first `]]>`, and later searches
///   for `]]>` never cover a byte twice;
/// * every other check reads only the token it checks;
/// * a namespace name is read only where it is declared, never by the tags in
///   its scope;
/// * checking one start tag's attributes for distinct expanded names takes time
///   linear in their number and length.
///
/// Indentation and line endings between
/// elements, a line ending after the XML declaration, attribute separators of
/// any length or kind, and whitespace before a tag close are accepted as the
/// producer spelled them, so no [`Error::NotCompact`] is ever returned.
///
/// Compactness is a contract on what this library *emits*; it is not a
/// property of an arbitrary conforming document, and asserting it on bytes the
/// library did not write refuses ordinary producer output. Authored bytes
/// still go through [`verify_authored`].
///
/// # Errors
///
/// Returns [`Error`] for invalid UTF-8, malformed XML, a DTD or DOCTYPE
/// declaration, or a finite resource-limit breach. Never returns
/// [`Error::NotCompact`].
pub fn verify_source(input: &[u8], limits: Limits) -> Result<Report, Error> {
    verify_with_policy(input, limits, Policy::SOURCE)
}

/// One untrusted source/replacement byte-span hint for
/// [`verify_source_replacement_with_spans`].
///
/// A caller may use this low-level type to describe an element-sized change it
/// already located while producing a replacement. The auditor treats every
/// field as a hint: it checks the ranges against both payloads, checks that
/// the corresponding gaps are byte-identical, and falls back to a complete
/// replacement audit when the hints do not describe a safe set of windows.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ReplacementSpan {
    /// The source bytes replaced by this edit.
    pub original: Range<usize>,
    /// The replacement bytes that take the source span's place.
    pub replacement: Range<usize>,
}

/// How [`verify_source_replacement`] established the replacement's verdict.
///
/// Every variant means the same thing about the replacement: it passed every
/// check [`verify_source`] makes, under the same limits. They differ only in
/// which of its bytes had to be scanned again to prove it, and are reported
/// for diagnostics and tests. They carry byte offsets, never content.
#[derive(Clone, Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ReplacementProof {
    /// The replacement is byte-identical to the original, so it has the
    /// original's verdict.
    Identical,
    /// Outside one element of the original, which is not the document
    /// element, the replacement is byte-identical to the original. Only the
    /// replacement bytes that took that element's place were scanned, in the
    /// parser state the original's audit had reached at the element.
    Window {
        /// The replaced element's span in the original.
        original: Range<usize>,
        /// The replacement bytes that took its place.
        replacement: Range<usize>,
    },
    /// The replacement was proved by auditing several disjoint element
    /// windows while the identical gaps retained the original audit's
    /// verdict.
    Windows {
        /// Number of replacement windows that were audited.
        count: usize,
        /// Total source bytes occupied by the audited windows.
        original_bytes: usize,
        /// Total replacement bytes occupied by the audited windows.
        replacement_bytes: usize,
    },
    /// Outside a run of sibling content of one element of the original,
    /// which lies between two content boundaries of the document element or
    /// of one of its children, the replacement is byte-identical to the
    /// original; the run may be empty, which is a pure insertion. Only the
    /// replacement bytes that took the run's place were scanned, in the
    /// parser state the original's audit recorded at the run's start. See
    /// [`VerifiedSource::verify_successor`].
    Splice {
        /// The replaced run's span in the original; empty for an insertion.
        original: Range<usize>,
        /// The replacement bytes that took its place.
        replacement: Range<usize>,
    },
    /// The replacement was scanned completely, as [`verify_source`] scans it.
    Complete,
}

/// The first failure [`verify_source_replacement`] found, and on which side.
#[derive(Debug, Eq, PartialEq)]
#[non_exhaustive]
pub enum ReplacementError {
    /// The original failed with the error [`verify_source`] reports for it;
    /// the replacement was not examined.
    Original(Error),
    /// The original passed and the replacement failed, with the error
    /// [`verify_source`] reports for it.
    Replacement(Error),
}

impl ReplacementError {
    /// The audit failure, from whichever side it came.
    #[must_use]
    pub fn into_error(self) -> Error {
        match self {
            Self::Original(error) | Self::Replacement(error) => error,
        }
    }
}

impl fmt::Display for ReplacementError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Original(error) => write!(formatter, "original XML: {error}"),
            Self::Replacement(error) => write!(formatter, "replacement XML: {error}"),
        }
    }
}

impl std::error::Error for ReplacementError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Original(error) | Self::Replacement(error) => Some(error),
        }
    }
}

/// Verifies the original bytes of a Part a package already holds and the
/// replacement that will be published in their place, under the source
/// policy.
///
/// The verdict is exactly that of the two audits it replaces, in their order:
/// [`ReplacementError::Original`] carrying the error of
/// `verify_source(original, limits)` when that fails, otherwise
/// [`ReplacementError::Replacement`] carrying the error of
/// `verify_source(replacement, limits)` when that fails, otherwise `Ok`.
///
/// The original is always scanned completely before a replacement verdict is
/// returned. The replacement usually differs from it only locally, and is then
/// not scanned again where it repeats the original byte for byte: the audit of
/// the original also locates the innermost element, other than the document
/// element, that covers every byte in which the two differ. Outside that
/// element the replacement is the original's own bytes, so they tokenize as
/// the original's did and were checked in the same parser state. Only the
/// replacement bytes that took the element's place are scanned, starting in
/// the state the original reached there: the same open-element depth, inside
/// the document element, with no enclosing element closable from inside. They
/// must be balanced and must begin and end with markup, so the parse outside
/// them is unchanged; each aggregate budget is then re-totalled for the whole
/// replacement, and the replacement's length is checked against
/// [`Limits::max_bytes`]. UTF-8 validity composes, because the window starts
/// and ends at an ASCII delimiter.
///
/// The shortcut only ever decides that the replacement passes. When the
/// difference is not covered by such an element, the window is larger than
/// half the replacement, or any window check fails, the replacement is scanned
/// completely, so every error is the one [`verify_source`] reports, with its
/// offset. [`ReplacementProof`] says which path was taken. Debug builds also
/// confirm every window proof with a complete audit of the replacement.
///
/// The fallback has a price: when a window is found but a check made only on
/// the window path then fails, the replacement is scanned about one and a half
/// times, and the pair costs up to about 30% more than two [`verify_source`]
/// calls. That happens only for an invalid replacement or an unusual one, such
/// as a window whose last token is character data ending in `>`.
///
/// # Errors
///
/// Returns [`ReplacementError`] naming the failing side, carrying the
/// [`Error`] that side's [`verify_source`] call returns.
pub fn verify_source_replacement(
    original: &[u8],
    replacement: &[u8],
    limits: Limits,
) -> Result<ReplacementProof, ReplacementError> {
    if original == replacement {
        return verify_source(original, limits)
            .map(|_report| ReplacementProof::Identical)
            .map_err(ReplacementError::Original);
    }
    let prefix = common_prefix_len(original, replacement);
    let suffix = common_suffix_len(&original[prefix..], &replacement[prefix..]);
    let mut search =
        WindowSearch::new(replacement, original.len(), prefix, original.len() - suffix);
    // Every window contains the replacement's differing bytes, and a window
    // larger than half the replacement is never used: when the difference
    // alone is that large, do not look for one.
    search.stopped = (replacement.len() - suffix - prefix).saturating_mul(2) > replacement.len();
    let report = verify_observed(original, limits, Policy::SOURCE, &mut search)
        .map_err(ReplacementError::Original)?;
    if let Some(proof) = search
        .found
        .and_then(|window| window.prove(report, replacement, limits))
    {
        #[cfg(debug_assertions)]
        debug_check_window_proof(replacement, limits, &proof);
        return Ok(proof);
    }
    verify_source(replacement, limits)
        .map(|_report| ReplacementProof::Complete)
        .map_err(ReplacementError::Replacement)
}

/// The maximum number of caller-supplied windows the multi-window candidate
/// will retain while observing the original. A larger hint set is treated as
/// untrusted metadata and uses the canonical complete replacement audit.
const MAX_REPLACEMENT_SPANS: usize = 4_096;
/// Aggregate bound for retained namespace snapshots in one candidate proof.
/// A source with larger inherited namespace state falls back to the complete
/// replacement audit instead of multiplying that state across windows.
const MAX_REPLACEMENT_NAMESPACE_CLONE_BYTES: usize = 8 * 1024 * 1024;

/// Verifies a source/replacement pair using several caller-supplied element
/// spans when they can be proved safe.
///
/// The hints are deliberately low-level and untrusted. The original is
/// audited completely before any replacement verdict is returned. For two or
/// more spans, the auditor uses that scan to establish that each source range
/// is exactly one balanced, non-root element and to capture the inherited
/// namespace state at its boundary. As each such element closes, its
/// corresponding replacement range may be audited provisionally while the
/// original scan continues; no provisional result can suppress an original
/// error. Every gap between the ranges must be byte-identical on both sides,
/// and aggregate event, attribute, text, and byte limits are checked after all
/// windows are re-totalled.
///
/// Any unsupported or ambiguous shape, including an out-of-order, overlapping,
/// out-of-bounds, non-element, or allocation-failed hint, falls back to the
/// complete replacement audit. That fallback supplies the canonical
/// replacement error and offset. A single span deliberately uses
/// [`verify_source_replacement`] so the established one-window behavior and
/// proof variant remain unchanged.
///
/// # Errors
///
/// Returns [`ReplacementError::Original`] when the complete source audit
/// fails, or [`ReplacementError::Replacement`] with the canonical complete
/// replacement error when the replacement fails.
pub fn verify_source_replacement_with_spans(
    original: &[u8],
    replacement: &[u8],
    limits: Limits,
    spans: &[ReplacementSpan],
) -> Result<ReplacementProof, ReplacementError> {
    if spans.len() <= 1 {
        return verify_source_replacement(original, replacement, limits);
    }

    // Preserve the exact no-op proof after auditing the original, regardless
    // of whether a caller supplied stale or otherwise unnecessary hints.
    if original == replacement {
        return verify_source(original, limits)
            .map(|_report| ReplacementProof::Identical)
            .map_err(ReplacementError::Original);
    }

    if spans.len() > MAX_REPLACEMENT_SPANS {
        let _report = verify_source(original, limits).map_err(ReplacementError::Original)?;
        return verify_source(replacement, limits)
            .map(|_report| ReplacementProof::Complete)
            .map_err(ReplacementError::Replacement);
    }

    // Keep the established byte-limit precedence and avoid comparing gaps in
    // an over-limit payload before the canonical original audit reports it.
    if original.len() > limits.bytes {
        return verify_source(original, limits)
            .map(|_report| ReplacementProof::Complete)
            .map_err(ReplacementError::Original);
    }
    if replacement.len() > limits.bytes {
        let _report = verify_source(original, limits).map_err(ReplacementError::Original)?;
        return verify_source(replacement, limits)
            .map(|_report| ReplacementProof::Complete)
            .map_err(ReplacementError::Replacement);
    }

    let byte_totals = span_byte_totals(spans);
    let bounds_ok = span_ranges_fit(original, replacement, spans);
    let sums_ok = byte_totals
        .is_some_and(|(_original, replacement_bytes)| replacement_bytes <= replacement.len() / 2);
    let layout_ok = bounds_ok && sums_ok && spans_cover_differences(original, replacement, spans);
    let mut search = MultiWindowSearch::new(
        spans,
        replacement,
        limits,
        layout_ok && sums_ok,
        byte_totals,
    );
    let report = verify_observed(original, limits, Policy::SOURCE, &mut search)
        .map_err(ReplacementError::Original)?;
    if !layout_ok || !search.complete() {
        drop(search);
        return verify_source(replacement, limits)
            .map(|_report| ReplacementProof::Complete)
            .map_err(ReplacementError::Replacement);
    }

    let Some(proof) = search.prove(report, limits) else {
        return verify_source(replacement, limits)
            .map(|_report| ReplacementProof::Complete)
            .map_err(ReplacementError::Replacement);
    };
    #[cfg(debug_assertions)]
    debug_check_window_proof(replacement, limits, &proof);
    Ok(proof)
}

/// Checked source and replacement byte totals for untrusted span metadata.
fn span_byte_totals(spans: &[ReplacementSpan]) -> Option<(usize, usize)> {
    spans.iter().try_fold(
        (0usize, 0usize),
        |(original_total, replacement_total), span| {
            let original = span.original.end.checked_sub(span.original.start)?;
            let replacement = span.replacement.end.checked_sub(span.replacement.start)?;
            Some((
                original_total.checked_add(original)?,
                replacement_total.checked_add(replacement)?,
            ))
        },
    )
}

/// Checks untrusted ranges with bounded indexing before comparing their gaps.
fn span_ranges_fit(original: &[u8], replacement: &[u8], spans: &[ReplacementSpan]) -> bool {
    spans.iter().all(|span| {
        span.original.start < span.original.end
            && span.replacement.start < span.replacement.end
            && original.get(span.original.clone()).is_some()
            && replacement.get(span.replacement.clone()).is_some()
    })
}

/// Check the untrusted span layout without parsing either payload.
///
/// Every byte outside a supplied replacement range must occur at the same
/// relative gap on both sides. This proves that the hints cover every changed
/// byte while keeping the original audit responsible for all XML structure.
fn spans_cover_differences(original: &[u8], replacement: &[u8], spans: &[ReplacementSpan]) -> bool {
    let mut original_cursor = 0;
    let mut replacement_cursor = 0;
    for span in spans {
        let original_range = &span.original;
        let replacement_range = &span.replacement;
        if original_range.start >= original_range.end
            || replacement_range.start >= replacement_range.end
            || original_range.start < original_cursor
            || replacement_range.start < replacement_cursor
        {
            return false;
        }
        let Some(original_gap) = original.get(original_cursor..original_range.start) else {
            return false;
        };
        let Some(replacement_gap) = replacement.get(replacement_cursor..replacement_range.start)
        else {
            return false;
        };
        if original_gap != replacement_gap {
            return false;
        }
        if original.get(original_range.clone()).is_none()
            || replacement.get(replacement_range.clone()).is_none()
        {
            return false;
        }
        original_cursor = original_range.end;
        replacement_cursor = replacement_range.end;
    }
    original.get(original_cursor..) == replacement.get(replacement_cursor..)
}

/// A shared allocation whose exact bytes passed [`verify_source`] under
/// recorded [`Limits`].
///
/// A publisher that has already run the source audit on the bytes it is about
/// to publish can hand this to the writer instead of having the writer audit
/// the same bytes again. It is a proof, not a claim:
///
/// * Its only constructors run the audit, [`Self::verify`] alone or
///   [`Self::verify_replacement`] as the second half of
///   [`verify_source_replacement`], and a value exists only when the bytes
///   passed.
/// * It keeps the audited allocation alive. `Arc<Vec<u8>>` gives only shared
///   access while more than one reference exists, and this proof never gives
///   out another kind, so the audited bytes cannot change while it lives, and
///   no other allocation can occupy their address.
/// * [`Self::covers`] accepts a slice only when it has the audited bytes'
///   exact address and length and the audit ran under the caller's limits.
///   A slice with that address and length, while the allocation is alive and
///   immutable, *is* the audited bytes; any copy, substitution or
///   modification has a different address or length and is not covered.
///
/// A writer that receives bytes it cannot prove this way audits them.
///
/// A proof made by [`Self::verify_indexed`] or
/// [`Self::verify_indexed_replacement`] also keeps the content boundaries its
/// audit recorded, so [`Self::verify_successor`] can prove an edit of its bytes
/// by scanning only the edited run.
#[derive(Clone)]
pub struct VerifiedSource {
    bytes: std::sync::Arc<Vec<u8>>,
    limits: Limits,
    boundaries: Option<std::sync::Arc<successor::BoundaryIndex>>,
}

impl VerifiedSource {
    /// Audit `bytes` with [`verify_source`] and return the proof when they
    /// pass.
    ///
    /// # Errors
    ///
    /// Returns the [`Error`] [`verify_source`] reports for `bytes`.
    pub fn verify(bytes: std::sync::Arc<Vec<u8>>, limits: Limits) -> Result<Self, Error> {
        let _report = verify_source(&bytes, limits)?;
        Ok(Self {
            bytes,
            limits,
            boundaries: None,
        })
    }

    /// [`Self::verify`], recording the content boundaries
    /// [`Self::verify_successor`] proves edits from: every offset between two
    /// tokens at which at most `depth` elements are open, with the parser
    /// state the audit had reached there.
    ///
    /// The verdict and error are exactly [`verify_source`]'s. The boundaries
    /// cost about 20 bytes each and are bounded (one per 32 input bytes, plus
    /// a constant, and the namespace bindings in scope by a fixed budget);
    /// beyond a bound, or for an input of `u32::MAX` bytes or more, none are
    /// kept, and every successor is audited completely.
    ///
    /// # Errors
    ///
    /// Returns the [`Error`] [`verify_source`] reports for `bytes`.
    pub fn verify_indexed(
        bytes: std::sync::Arc<Vec<u8>>,
        limits: Limits,
        depth: IndexDepth,
    ) -> Result<Self, Error> {
        let boundaries = successor::verify_recorded(&bytes, limits, depth)?;
        Ok(Self {
            boundaries: boundaries.map(std::sync::Arc::new),
            bytes,
            limits,
        })
    }

    /// [`Self::verify_replacement`], with the original's proof as
    /// [`Self::verify_indexed`] makes it, from the same single scan of the
    /// original: `(original, replacement, how)`.
    ///
    /// When no element window proves the replacement, a run between the
    /// original's recorded boundaries may, as [`Self::verify_successor`]
    /// would prove it. The verdict and error are exactly those of
    /// [`verify_source_replacement`].
    ///
    /// # Errors
    ///
    /// Returns the [`ReplacementError`] [`verify_source_replacement`]
    /// reports.
    pub fn verify_indexed_replacement(
        original: std::sync::Arc<Vec<u8>>,
        replacement: std::sync::Arc<Vec<u8>>,
        limits: Limits,
        depth: IndexDepth,
    ) -> Result<(Self, Self, ReplacementProof), ReplacementError> {
        let mut recorder = successor::BoundaryRecorder::new(original.len(), depth);
        let (report, window) = if original == replacement {
            let report = verify_observed(&original, limits, Policy::SOURCE, &mut recorder)
                .map_err(ReplacementError::Original)?;
            (report, Some(ReplacementProof::Identical))
        } else {
            let prefix = common_prefix_len(&original, &replacement);
            let suffix = common_suffix_len(&original[prefix..], &replacement[prefix..]);
            let mut search = WindowSearch::new(
                &replacement,
                original.len(),
                prefix,
                original.len() - suffix,
            );
            search.stopped =
                (replacement.len() - suffix - prefix).saturating_mul(2) > replacement.len();
            let report = verify_observed(
                &original,
                limits,
                Policy::SOURCE,
                &mut successor::Both(&mut search, &mut recorder),
            )
            .map_err(ReplacementError::Original)?;
            let window = search
                .found
                .and_then(|window| window.prove(report, &replacement, limits));
            #[cfg(debug_assertions)]
            if let Some(proof) = &window {
                debug_check_window_proof(&replacement, limits, proof);
            }
            (report, window)
        };
        let base = Self {
            boundaries: recorder.finish(report).map(std::sync::Arc::new),
            bytes: original,
            limits,
        };
        let (replacement, how) = base
            .prove_successor(replacement, limits, window)
            .map_err(ReplacementError::Replacement)?;
        Ok((base, replacement, how))
    }

    /// Audit `replacement`, an edit of these bytes, with [`verify_source`],
    /// and return its proof with how it was established.
    ///
    /// The verdict and error are exactly those of `verify_source(replacement,
    /// limits)`. When this proof was made under `limits` and keeps the
    /// boundaries [`Self::verify_indexed`] records, a replacement that
    /// repeats these bytes outside a run between two boundaries of one
    /// element — the last at or before its first difference and the first at
    /// or after the common tail, an empty run for a pure insertion — is
    /// proved by auditing only the bytes that took the run's place, in the
    /// state this proof's audit recorded there
    /// ([`ReplacementProof::Splice`]). They must be balanced and begin and
    /// end with markup, the run must be at most half the replacement, and the
    /// aggregate budgets are re-totalled for the whole replacement; anything
    /// else, and every failure, is decided by the complete audit, so every
    /// error is [`verify_source`]'s, with its offset. Debug builds confirm
    /// each such proof with a complete audit.
    ///
    /// When this proof keeps boundaries, so does the returned one, at the
    /// same depth and within the same bounds, so a chain of edits is proved
    /// edit by edit:
    ///
    /// * an identical replacement shares these boundaries;
    /// * a splice derives the replacement's boundaries from these and from
    ///   the audited window, without scanning anything else; debug builds
    ///   compare them with the boundaries a recording audit of the
    ///   replacement makes;
    /// * a replacement audited completely records its own.
    ///
    /// # Errors
    ///
    /// Returns the [`Error`] [`verify_source`] reports for `replacement`.
    pub fn verify_successor(
        &self,
        replacement: std::sync::Arc<Vec<u8>>,
        limits: Limits,
    ) -> Result<(Self, ReplacementProof), Error> {
        let identical = (self.limits == limits && replacement.as_slice() == self.bytes.as_slice())
            .then_some(ReplacementProof::Identical);
        self.prove_successor(replacement, limits, identical)
    }

    /// The successor proof of `replacement`, given a proof already found.
    fn prove_successor(
        &self,
        replacement: std::sync::Arc<Vec<u8>>,
        limits: Limits,
        found: Option<ReplacementProof>,
    ) -> Result<(Self, ReplacementProof), Error> {
        let index = self.boundaries.as_deref().filter(|_| self.limits == limits);
        let (proof, boundaries) = match found {
            Some(ReplacementProof::Identical) => (
                Some(ReplacementProof::Identical),
                index.and(self.boundaries.clone()),
            ),
            // An element window carries no boundaries of its own; the run
            // between recorded boundaries that holds the same edit derives
            // them, at the cost of auditing that run's few bytes again.
            Some(found) => match index.and_then(|base| {
                base.prove(&self.bytes, &replacement, limits)
                    .map(|found| (base, found))
            }) {
                Some((_base, (_splice, Some(derived)))) => {
                    #[cfg(debug_assertions)]
                    debug_check_successor_proof(
                        &replacement,
                        limits,
                        &_splice,
                        _base,
                        Some(&derived),
                    );
                    (Some(found), Some(std::sync::Arc::new(derived)))
                },
                _ => (Some(found), None),
            },
            None => match index.and_then(|base| {
                base.prove(&self.bytes, &replacement, limits)
                    .map(|found| (base, found))
            }) {
                Some((_base, (proof, derived))) => {
                    #[cfg(debug_assertions)]
                    debug_check_successor_proof(
                        &replacement,
                        limits,
                        &proof,
                        _base,
                        derived.as_ref(),
                    );
                    (Some(proof), derived.map(std::sync::Arc::new))
                },
                None => (None, None),
            },
        };
        let (proof, boundaries) = match proof {
            Some(proof) => (proof, boundaries),
            None => {
                let boundaries = match index {
                    Some(index) => {
                        successor::verify_recorded(&replacement, limits, index.index_depth())?
                            .map(std::sync::Arc::new)
                    },
                    None => {
                        let _report = verify_source(&replacement, limits)?;
                        None
                    },
                };
                (ReplacementProof::Complete, boundaries)
            },
        };
        Ok((
            Self {
                bytes: replacement,
                limits,
                boundaries,
            },
            proof,
        ))
    }

    /// How deep this proof's recorded boundaries reach, or `None` when it
    /// keeps none.
    #[must_use]
    pub fn index_depth(&self) -> Option<IndexDepth> {
        self.boundaries
            .as_deref()
            .map(successor::BoundaryIndex::index_depth)
    }

    /// Audit `original` and then `replacement` with
    /// [`verify_source_replacement`], and return the proof for the
    /// replacement, with how it was established, when both pass.
    ///
    /// The verdict and error are exactly those of
    /// [`verify_source_replacement`], so this answers the source audit of
    /// `original` too: [`ReplacementError::Original`] carries the error
    /// `verify_source(original, limits)` reports.
    ///
    /// # Errors
    ///
    /// Returns the [`ReplacementError`] [`verify_source_replacement`] reports.
    pub fn verify_replacement(
        original: &[u8],
        replacement: std::sync::Arc<Vec<u8>>,
        limits: Limits,
    ) -> Result<(Self, ReplacementProof), ReplacementError> {
        let proof = verify_source_replacement(original, &replacement, limits)?;
        Ok((
            Self {
                bytes: replacement,
                limits,
                boundaries: None,
            },
            proof,
        ))
    }

    /// The audited allocation.
    #[must_use]
    pub const fn bytes(&self) -> &std::sync::Arc<Vec<u8>> {
        &self.bytes
    }

    /// The limits the audit ran under.
    #[must_use]
    pub const fn limits(&self) -> Limits {
        self.limits
    }

    /// Whether `bytes` is exactly the audited slice — the same address and
    /// the same length — and the audit ran under `limits`.
    #[must_use]
    pub fn covers(&self, bytes: &[u8], limits: Limits) -> bool {
        self.limits == limits && core::ptr::eq(self.bytes.as_slice(), bytes)
    }
}

impl fmt::Debug for VerifiedSource {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // The payload itself is never printed.
        formatter
            .debug_struct("VerifiedSource")
            .field("bytes", &self.bytes.len())
            .field("limits", &self.limits)
            .field(
                "boundaries",
                &self
                    .boundaries
                    .as_deref()
                    .map(successor::BoundaryIndex::len),
            )
            .finish()
    }
}

/// Re-derive a splice proof, and the boundaries derived with it, from a
/// recording audit of the replacement.
///
/// Debug builds run this for every splice proof, so each debug test that
/// reaches one re-checks the invariant stated at [`scan`] and the derivation
/// of its derived index. Release builds do not compile it.
#[cfg(debug_assertions)]
fn debug_check_successor_proof(
    replacement: &[u8],
    limits: Limits,
    proof: &ReplacementProof,
    base: &successor::BoundaryIndex,
    derived: Option<&successor::BoundaryIndex>,
) {
    let recorded = successor::verify_recorded(replacement, limits, base.index_depth());
    let recorded = match recorded {
        Ok(recorded) => recorded,
        Err(error) => panic!(
            "splice proof {proof:?} contradicts the complete source audit of the replacement: \
             {error:?}"
        ),
    };
    if let (Some(derived), Some(recorded)) = (derived, recorded.as_ref()) {
        assert!(
            derived.same_boundaries(recorded),
            "the boundaries derived for splice {proof:?} differ from those a recording audit of \
             the replacement makes"
        );
    }
    // The derived index keeps the recording audit's boundary bound.
    if let (Some(derived), None) = (derived, recorded.as_ref()) {
        assert!(
            derived.len() <= replacement.len() / 32 + 64,
            "a derived index exceeds its bound"
        );
    }
}

/// Re-derive a window proof from a complete audit of the replacement.
///
/// Debug builds run this for every window proof, so each debug test that
/// reaches one re-checks the invariant stated at [`scan`]. Release builds do
/// not compile it.
#[cfg(debug_assertions)]
fn debug_check_window_proof(replacement: &[u8], limits: Limits, proof: &ReplacementProof) {
    let complete = verify_source(replacement, limits);
    assert!(
        complete.is_ok(),
        "window proof {proof:?} contradicts the complete source audit of the replacement: \
         {complete:?}"
    );
}

/// Verifies one XML document from a caller-owned buffered source.
///
/// The source is consumed incrementally. The reusable parser event buffer is
/// admitted at `max_token_bytes + 1` bytes, and the guarded source refuses to
/// expose another byte before quick-xml can grow that buffer beyond the
/// configured token window. The total input, event count, depth, attributes,
/// and character-data budgets retain the same meanings as [`verify`].
///
/// `quick_xml` retains the names of open elements for end-tag matching. The
/// checked [`Limits::streaming_memory_upper_bound`] helper accounts for that
/// `(depth + 1) * (max_token_bytes + 1)` dynamic envelope in addition to the
/// event buffer and this auditor's `xml:space` stack. The extra admitted name
/// accounts for quick-xml recording a start tag before this auditor refuses an
/// over-limit depth.
///
/// # Errors
///
/// Returns [`StreamError::Input`] for an I/O failure from `reader`, and
/// [`StreamError::Audit`] for XML, compactness, encoding, or finite-budget
/// failures. Unlike [`verify`], UTF-8 and other failures are observed in
/// source order rather than after an upfront whole-input check.
pub fn verify_reader<R: BufRead>(reader: R, limits: Limits) -> Result<Report, StreamError> {
    verify_reader_with_policy(reader, limits, false)
}

/// Verifies authored XML from a caller-owned buffered source.
///
/// This has the same streaming and bounded-memory behavior as
/// [`verify_reader`], while applying the stricter authored rule from
/// [`verify_authored`]: whitespace-only text runs outside
/// `xml:space="preserve"` are rejected as ambiguous.
pub fn verify_authored_reader<R: BufRead>(
    reader: R,
    limits: Limits,
) -> Result<Report, StreamError> {
    verify_reader_with_policy(reader, limits, true)
}

fn verify_reader_with_policy<R: BufRead>(
    reader: R,
    limits: Limits,
    reject_ambiguous_space: bool,
) -> Result<Report, StreamError> {
    // The streaming auditor has no source-policy caller; it keeps the compact
    // contract exactly as it stood.
    let policy = Policy {
        reject_ambiguous_space,
        require_compact: true,
        well_formed: false,
    };
    let token_window = limits
        .token_bytes
        .checked_add(1)
        .ok_or(StreamError::Audit(Error::Allocation))?;
    let mut buffer = Vec::new();
    buffer
        .try_reserve_exact(token_window)
        .map_err(|_allocation| StreamError::Audit(Error::Allocation))?;

    let max_total = u64::try_from(limits.bytes).unwrap_or(u64::MAX);
    let mut guarded =
        GuardedBufRead::new(reader, max_total, limits.token_bytes).map_err(StreamError::Input)?;
    guarded
        .try_reserve_capture(token_window)
        .map_err(|_allocation| StreamError::Audit(Error::Allocation))?;
    let saw_bom = guarded.saw_bom();
    let mut reader = Reader::from_reader(guarded);
    reader.config_mut().trim_text(false);
    let mut state = State::new();

    loop {
        buffer.clear();
        reader.get_mut().begin_token();
        let start_u64 = reader.buffer_position();
        let physical_start_u64 = reader.get_ref().position();
        let bom_bytes = if saw_bom { 3 } else { 0 };
        let start = usize::try_from(start_u64)
            .unwrap_or(usize::MAX)
            .saturating_add(bom_bytes);
        let physical_start = usize::try_from(physical_start_u64)
            .unwrap_or(usize::MAX)
            .max(bom_bytes);
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| map_stream_reader_error(error, start))?;
        let end_u64 = reader.buffer_position();
        let token_bytes = end_u64
            .checked_sub(start_u64)
            .and_then(|value| usize::try_from(value).ok())
            .ok_or_else(|| {
                StreamError::Audit(Error::malformed(
                    start,
                    "parser position moved backwards or exceeded addressable input",
                ))
            })?;

        state.events = checked_add(state.events, 1, Resource::Events, limits.events, start)
            .map_err(StreamError::Audit)?;
        check_limit(Resource::TokenBytes, limits.token_bytes, token_bytes, start)
            .map_err(StreamError::Audit)?;

        let raw = reader.get_ref().captured();

        // `read_event_into` borrows the reusable buffer. Checking UTF-8 here
        // catches code points split across arbitrary source chunks after the
        // parser has assembled the complete bounded event.
        let event_bytes: &[u8] = &event;
        std::str::from_utf8(event_bytes).map_err(|error| {
            StreamError::Audit(Error::Encoding {
                valid_up_to: event_encoding_offset(
                    &event,
                    physical_start,
                    error.valid_up_to(),
                    token_bytes,
                ),
            })
        })?;

        match event {
            Event::Start(tag) => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
                let summary = check_start(raw, false, start, policy, &mut state, limits)
                    .map_err(StreamError::Audit)?;
                let space = inspect_attributes(
                    &tag,
                    reader.decoder(),
                    state.current_space(),
                    &mut state,
                    limits,
                    start,
                    summary,
                )
                .map_err(StreamError::Audit)?;
                enter_element(&mut state, limits, start).map_err(StreamError::Audit)?;
                state
                    .spaces
                    .try_reserve(1)
                    .map_err(|_allocation| StreamError::Audit(Error::Allocation))?;
                state.spaces.push(space);
            },
            Event::Empty(tag) => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
                let summary = check_start(raw, true, start, policy, &mut state, limits)
                    .map_err(StreamError::Audit)?;
                inspect_attributes(
                    &tag,
                    reader.decoder(),
                    state.current_space(),
                    &mut state,
                    limits,
                    start,
                    summary,
                )
                .map_err(StreamError::Audit)?;
                enter_empty(&mut state, limits, start).map_err(StreamError::Audit)?;
            },
            Event::End(_) => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
                check_end(raw, start, policy.require_compact).map_err(StreamError::Audit)?;
                if state.depth == 0 || state.spaces.pop().is_none() {
                    return Err(StreamError::Audit(Error::malformed(
                        start,
                        "unexpected end element",
                    )));
                }
                state.depth -= 1;
            },
            Event::Text(text) => {
                let bytes = text.as_ref();
                check_character_context(state.depth, bytes, start).map_err(StreamError::Audit)?;
                charge_text(&mut state, limits, bytes.len(), start).map_err(StreamError::Audit)?;
                let whitespace = is_xml_whitespace(bytes);
                if policy.require_compact
                    && ((state.depth == 0 && whitespace)
                        || (is_structural_whitespace(bytes)
                            && state.current_space() != Space::Preserve))
                {
                    return Err(StreamError::Audit(Error::NotCompact(Violation {
                        kind: Kind::FormattingWhitespace,
                        offset: start,
                    })));
                }
                if policy.reject_ambiguous_space && state.current_space() != Space::Preserve {
                    if whitespace && !state.text_run_has_explicit_content {
                        state.ambiguous_space_offset.get_or_insert(start);
                    } else if !whitespace {
                        state.ambiguous_space_offset = None;
                        state.text_run_has_explicit_content = true;
                    }
                }
            },
            Event::CData(data) => {
                if state.depth == 0 {
                    return Err(StreamError::Audit(Error::malformed(
                        start,
                        "CDATA outside the document element",
                    )));
                }
                charge_text(&mut state, limits, data.as_ref().len(), start)
                    .map_err(StreamError::Audit)?;
                state.ambiguous_space_offset = None;
                state.text_run_has_explicit_content = true;
            },
            Event::GeneralRef(reference) => {
                check_character_context(state.depth, reference.as_ref(), start)
                    .map_err(StreamError::Audit)?;
                charge_text(&mut state, limits, raw.len(), start).map_err(StreamError::Audit)?;
                state.ambiguous_space_offset = None;
                state.text_run_has_explicit_content = true;
            },
            Event::Decl(_) => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
                check_declaration(raw, start, policy, false).map_err(StreamError::Audit)?;
            },
            Event::Comment(_) | Event::PI(_) => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
            },
            Event::DocType(_) => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
                return Err(StreamError::Audit(Error::Doctype { offset: start }));
            },
            Event::Eof => {
                finish_text_run(&mut state, policy.reject_ambiguous_space)
                    .map_err(StreamError::Audit)?;
                break;
            },
        }
    }

    let final_offset = usize::try_from(reader.get_ref().position()).unwrap_or(usize::MAX);
    if state.depth != 0 {
        return Err(StreamError::Audit(Error::malformed(
            final_offset,
            "unclosed document element",
        )));
    }
    if state.roots != 1 {
        return Err(StreamError::Audit(Error::malformed(
            final_offset,
            "XML must contain exactly one document element",
        )));
    }

    Ok(Report {
        attributes: state.attributes,
        bytes: final_offset,
        events: state.events,
        max_depth: state.max_depth,
        text_bytes: state.text_bytes,
    })
}

fn event_encoding_offset(
    event: &Event<'_>,
    start: usize,
    event_offset: usize,
    token_bytes: usize,
) -> usize {
    let prefix = match event {
        Event::Start(_) | Event::Empty(_) => 1,
        Event::End(_) | Event::Decl(_) | Event::PI(_) => 2,
        Event::GeneralRef(_) => 1,
        Event::Comment(_) => 4,
        Event::CData(_) => 9,
        Event::DocType(content) => token_bytes
            .saturating_sub(content.as_ref().len())
            .saturating_sub(1),
        Event::Text(_) | Event::Eof => 0,
    };
    start.saturating_add(prefix).saturating_add(event_offset)
}

/// A `BufRead` facade that exposes at most the remaining total and per-event
/// windows. It retains only the current token's consumed bytes for raw lexical
/// checks; the caller's reader remains the owner of the input stream.
struct GuardedBufRead<R> {
    inner: R,
    // Holding this fixed prefix makes UTF-8 BOM handling independent of the
    // source's chunk size without allocating a second input buffer.
    prefix: [u8; 3],
    prefix_len: usize,
    prefix_pos: usize,
    saw_bom: bool,
    total: u64,
    token: usize,
    max_total: u64,
    max_token: usize,
    max_token_window: usize,
    captured: Vec<u8>,
    exposed: Vec<u8>,
    exposed_pos: usize,
    exposed_prefix: bool,
}

impl<R: BufRead> GuardedBufRead<R> {
    fn new(inner: R, max_total: u64, max_token: usize) -> io::Result<Self> {
        let max_token_window = max_token.checked_add(1).ok_or_else(|| {
            io::Error::new(
                io::ErrorKind::InvalidInput,
                "XML token window overflows usize",
            )
        })?;
        let mut guarded = Self {
            inner,
            prefix: [0; 3],
            prefix_len: 0,
            prefix_pos: 0,
            saw_bom: false,
            total: 0,
            token: 0,
            max_total,
            max_token,
            max_token_window,
            captured: Vec::new(),
            exposed: Vec::new(),
            exposed_pos: 0,
            exposed_prefix: false,
        };

        // Read at most three bytes up front so a BOM split over arbitrary
        // `BufRead` chunks is recognized consistently. Bytes that do not form
        // a BOM remain pending source and are counted when the parser consumes
        // them.
        let prefix_limit = max_total.min(3) as usize;
        while guarded.prefix_len < prefix_limit {
            let available = loop {
                match guarded.inner.fill_buf() {
                    Ok(available) => break available,
                    Err(error) if error.kind() == io::ErrorKind::Interrupted => continue,
                    Err(error) => return Err(error),
                }
            };
            if available.is_empty() {
                break;
            }
            let count = available
                .len()
                .min(prefix_limit.saturating_sub(guarded.prefix_len));
            guarded.prefix[guarded.prefix_len..guarded.prefix_len + count]
                .copy_from_slice(&available[..count]);
            guarded.inner.consume(count);
            guarded.prefix_len += count;
        }
        if guarded.prefix_len == 3 && guarded.prefix == [0xEF, 0xBB, 0xBF] {
            guarded.saw_bom = true;
        }
        Ok(guarded)
    }

    const fn saw_bom(&self) -> bool {
        self.saw_bom
    }

    fn try_reserve_capture(&mut self, capacity: usize) -> Result<(), ()> {
        self.captured.try_reserve_exact(capacity).map_err(|_| ())?;
        self.exposed.try_reserve_exact(capacity).map_err(|_| ())
    }

    fn begin_token(&mut self) {
        self.token = 0;
        self.captured.clear();
    }

    const fn position(&self) -> u64 {
        self.total
    }

    fn pending(&self) -> &[u8] {
        &self.prefix[self.prefix_pos..self.prefix_len]
    }

    fn captured(&self) -> &[u8] {
        &self.captured
    }
}

impl<R: BufRead> Read for GuardedBufRead<R> {
    fn read(&mut self, output: &mut [u8]) -> io::Result<usize> {
        if output.is_empty() {
            return Ok(0);
        }
        let available = self.fill_buf()?;
        let count = available.len().min(output.len());
        output[..count].copy_from_slice(&available[..count]);
        self.consume(count);
        Ok(count)
    }
}

impl<R: BufRead> BufRead for GuardedBufRead<R> {
    fn fill_buf(&mut self) -> io::Result<&[u8]> {
        if self.exposed_pos < self.exposed.len() {
            return Ok(&self.exposed[self.exposed_pos..]);
        }
        self.exposed.clear();
        self.exposed_pos = 0;

        if self.token > self.max_token {
            return Err(window_token_error(self.token, self.max_token));
        }
        if self.total >= self.max_total {
            if !self.pending().is_empty() {
                return Err(window_total_error(
                    self.total.saturating_add(1),
                    self.max_total,
                ));
            }
            let available = self.inner.fill_buf()?;
            if available.is_empty() {
                return Ok(available);
            }
            return Err(window_total_error(
                self.total.saturating_add(1),
                self.max_total,
            ));
        }

        // Expose the complete initial BOM to quick-xml even when the token
        // ceiling is smaller than three. It is framing, not an XML token;
        // consume charges it to total bytes only. Keeping it in the parser's
        // input also ensures a second BOM remains ordinary character data.
        if self.saw_bom && self.prefix_pos == 0 {
            self.exposed.extend_from_slice(&self.prefix);
            self.exposed_prefix = true;
            return Ok(&self.exposed);
        }

        let total_remaining = usize::try_from(self.max_total - self.total).unwrap_or(usize::MAX);
        let token = self.token;
        let token_remaining = self.max_token_window.saturating_sub(token);
        if token_remaining == 0 {
            // The lookahead byte has already been consumed into quick-xml's
            // event buffer. Returning it again would permit a zero-progress
            // loop on malformed input.
            return Err(window_token_error(token, self.max_token));
        }

        let pending = !self.pending().is_empty();
        if pending {
            let start = self.prefix_pos;
            let available = &self.prefix[start..self.prefix_len];
            if available.is_empty() {
                return Ok(available);
            }
            let visible = available.len().min(total_remaining).min(token_remaining);
            self.exposed.extend_from_slice(&available[..visible]);
        } else {
            let mut exposed = std::mem::take(&mut self.exposed);
            let available = match self.inner.fill_buf() {
                Ok(available) => available,
                Err(error) => {
                    self.exposed = exposed;
                    return Err(error);
                },
            };
            if available.is_empty() {
                self.exposed = exposed;
                return Ok(&self.exposed);
            }
            let visible = available.len().min(total_remaining).min(token_remaining);
            exposed.extend_from_slice(&available[..visible]);
            self.exposed = exposed;
        }
        self.exposed_prefix = pending;
        Ok(&self.exposed)
    }

    fn consume(&mut self, amount: usize) {
        // quick-xml consumes only bytes returned by `fill_buf`; saturating the
        // accounting keeps a hostile/incorrect source from causing a panic.
        let available = self.exposed.len().saturating_sub(self.exposed_pos);
        let bom = self.saw_bom && self.exposed_prefix && self.prefix_pos < 3;
        let amount = if bom {
            amount.min(available)
        } else {
            amount
                .min(available)
                .min(self.max_token_window.saturating_sub(self.token))
        };
        if amount == 0 {
            return;
        }
        if !bom {
            self.captured
                .extend_from_slice(&self.exposed[self.exposed_pos..self.exposed_pos + amount]);
            self.token = self.token.saturating_add(amount);
        }
        if self.exposed_prefix {
            self.prefix_pos = self.prefix_pos.saturating_add(amount);
        } else {
            self.inner.consume(amount);
        }
        self.exposed_pos += amount;
        self.total = self.total.saturating_add(amount as u64);
    }
}

#[derive(Debug)]
enum WindowError {
    Total { observed: u64, limit: u64 },
    Token { observed: usize, limit: usize },
}

impl fmt::Display for WindowError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Total { observed, limit } => write!(
                formatter,
                "XML input byte window exceeded: observed {observed}, limit {limit}"
            ),
            Self::Token { observed, limit } => write!(
                formatter,
                "XML token window exceeded: observed {observed}, limit {limit}"
            ),
        }
    }
}

impl std::error::Error for WindowError {}

fn window_total_error(observed: u64, limit: u64) -> io::Error {
    io::Error::other(WindowError::Total { observed, limit })
}

fn window_token_error(observed: usize, limit: usize) -> io::Error {
    io::Error::other(WindowError::Token { observed, limit })
}

fn map_stream_reader_error(error: quick_xml::Error, offset: usize) -> StreamError {
    match error {
        quick_xml::Error::Io(source) => {
            if let Some(window) = source
                .get_ref()
                .and_then(|inner| inner.downcast_ref::<WindowError>())
            {
                return StreamError::Audit(window.to_audit_error(offset));
            }
            StreamError::Input(io::Error::new(source.kind(), source))
        },
        quick_xml::Error::Encoding(_) => StreamError::Audit(Error::Encoding {
            valid_up_to: offset,
        }),
        other => StreamError::Audit(Error::malformed(offset, other.to_string())),
    }
}

impl WindowError {
    fn to_audit_error(&self, offset: usize) -> Error {
        match self {
            Self::Total { observed, limit } => Error::Limit {
                resource: Resource::Bytes,
                limit: usize::try_from(*limit).unwrap_or(usize::MAX),
                actual: usize::try_from(*observed).unwrap_or(usize::MAX),
                offset,
            },
            Self::Token { observed, limit } => Error::Limit {
                resource: Resource::TokenBytes,
                limit: *limit,
                actual: *observed,
                offset,
            },
        }
    }
}

fn verify_with_policy(input: &[u8], limits: Limits, policy: Policy) -> Result<Report, Error> {
    verify_observed(input, limits, policy, &mut ())
}

/// The slice auditor, with an observer of the tokens it accepts.
///
/// The observer only reads the auditor's state, so every entry point reaches
/// the verdict [`verify_with_policy`] reaches; the unit observer compiles
/// away.
fn verify_observed<O: Observer>(
    input: &[u8],
    limits: Limits,
    policy: Policy,
    observer: &mut O,
) -> Result<Report, Error> {
    check_limit(Resource::Bytes, limits.bytes, input.len(), 0)?;
    let xml = std::str::from_utf8(input).map_err(|error| Error::Encoding {
        valid_up_to: error.valid_up_to(),
    })?;
    // quick-xml excludes the leading UTF-8 BOM from buffer_position(),
    // while raw lexical spans and diagnostics address the original input.
    let bom_bytes = if input.starts_with(b"\xEF\xBB\xBF") {
        3
    } else {
        0
    };
    // Found in one pass over the whole input, and reported in source order,
    // at the token that holds it.
    let characters = if policy.well_formed {
        wellformed::scan_characters(input)
    } else {
        wellformed::Characters {
            illegal: None,
            cdata_close: input.len(),
        }
    };
    let source = Source {
        input,
        xml,
        bom_bytes,
        characters,
    };
    let mut state = State::new();
    scan(source, limits, policy, &mut state, observer)?;

    if state.depth != 0 {
        return Err(Error::malformed(input.len(), "unclosed document element"));
    }
    if state.roots != 1 {
        return Err(Error::malformed(
            input.len(),
            "XML must contain exactly one document element",
        ));
    }

    Ok(Report {
        attributes: state.attributes,
        bytes: input.len(),
        events: state.events,
        max_depth: state.max_depth,
        text_bytes: state.text_bytes,
    })
}

/// The text one slice scan reads.
#[derive(Clone, Copy)]
struct Source<'a> {
    /// The bytes, including any leading byte-order mark; raw spans and
    /// diagnostics address them.
    input: &'a [u8],
    /// `input` without the byte-order mark, which quick-xml consumes without
    /// counting it.
    xml: &'a str,
    /// Length of the byte-order mark: 3 or 0.
    bom_bytes: usize,
    /// Where `input`'s first character XML does not allow and first `]]>`
    /// stand, when the policy checks characters.
    characters: wellformed::Characters,
}

/// The slice auditor's token loop: every token from the start of
/// `source.xml` to its EOF, checked from `state` onward.
///
/// # The invariant window proofs rely on
///
/// [`verify_source_replacement`] also runs this loop over a *window*: the
/// replacement bytes that took one element's place, starting from
/// [`State::within`] instead of the state a complete scan of the replacement
/// would have reached there. [`VerifiedSource::verify_successor`] runs it the
/// same way over the bytes that took the place of a run of sibling content
/// between two content boundaries the original's audit recorded, from the
/// depth and bindings recorded there (`successor`). The two scans agree on every token of the window
/// only because, under [`Policy::SOURCE`], the checks of a token read nothing
/// but:
///
/// * the token's own bytes: its lexical layout, characters, names,
///   references, attributes, `xml:space` value and length;
/// * `state.depth`, for character data, CDATA and references outside the
///   document element, the depth budget and an end tag at depth zero; the
///   window starts at the depth the original had there;
/// * the aggregate counters `events`, `attributes` and `text_bytes`, compared
///   with their limits; they only grow, so `Window::prove` re-totals them for
///   the whole replacement;
/// * `state.spaces` only as the end-tag balance guard; a window starts with it
///   empty, so no enclosing element can be closed from inside the window;
/// * `state.roots` only at depth zero, which a window never reaches;
/// * `state.document_start`, for the place of the XML declaration; a window
///   starts inside the document element, so [`State::within`] sets it false
///   and a declaration in a window is refused, as the complete scan refuses a
///   declaration anywhere but the start of the document;
/// * `state.namespaces`, the prefix bindings in scope, for the namespace
///   constraints; a window starts with the bindings the original's audit had
///   in scope there, which the window's ancestors declared in start tags that
///   precede the window and so are identical in the replacement, and a
///   balanced window closes every binding it opens, so the bindings after it
///   are the original's too.
///
/// The quick-xml reader over a window likewise starts with no open names, so
/// it refuses an end tag for an enclosing element. Offsets inside a window
/// scan are relative to the window and appear only in diagnostics, which the
/// window path never reports; the `xml:space` scope and the whitespace-run
/// state serve only compactness checks, which the source policy does not make.
///
/// Characters XML does not allow are found in one pass over the input before
/// the scan and reported at the token that holds the first; `audit_window`
/// checks a window's own characters, and the rest of the replacement repeats
/// bytes the original's audit checked.
///
/// **Obligation.** A new check under the source policy that reads anything
/// else, such as a token's offset or ordinal, whether some other token has
/// been seen, the inherited `xml:space` scope, the root count away from depth
/// zero, or other state of the enclosing elements, breaks window proofs. It
/// must be replayed into [`State::within`] and checked by `Window::prove`, or
/// it must make [`verify_source_replacement`] fall back to the complete scan.
/// Debug builds re-derive every window proof from a complete audit of the
/// replacement, so a violation fails any debug test that reaches one.
fn scan<'a, O: Observer>(
    source: Source<'a>,
    limits: Limits,
    policy: Policy,
    state: &mut State,
    observer: &mut O,
) -> Result<(), Error> {
    let mut reader = Reader::from_str(source.xml);
    reader.config_mut().trim_text(false);
    scan_reader::<false, _>(source, limits, policy, state, observer, &mut reader, 0)
}

/// The normal source scan ends by reading quick-xml's EOF event. A reusable
/// replacement scan stops when its current slice is consumed instead, before
/// asking quick-xml for EOF (which would put the reader in `Done`).
fn scan_position<const SEGMENT: bool>(
    reader: &Reader<&[u8]>,
    bom_bytes: usize,
    base: u64,
) -> Result<usize, Error> {
    if SEGMENT {
        reader
            .buffer_position()
            .checked_sub(base)
            .and_then(|offset| usize::try_from(offset).ok())
            .and_then(|offset| offset.checked_add(bom_bytes))
            .ok_or_else(|| Error::malformed(usize::MAX, "parser position escaped input"))
    } else {
        Ok(position(reader).saturating_add(bom_bytes))
    }
}

fn scan_reader<'a, const SEGMENT: bool, O: Observer>(
    source: Source<'a>,
    limits: Limits,
    policy: Policy,
    state: &mut State,
    observer: &mut O,
    reader: &mut Reader<&'a [u8]>,
    base: u64,
) -> Result<(), Error> {
    let Source {
        input,
        xml: _,
        bom_bytes,
        characters,
    } = source;
    let illegal = characters.illegal;
    // Where the next `]]>` at or after the latest text token starts: found
    // with the characters, and searched for again only past it.
    let mut cdata_close = characters.cdata_close;
    loop {
        let start = scan_position::<SEGMENT>(reader, bom_bytes, base)?;
        let event = reader.read_event().map_err(|error| {
            Error::malformed(
                scan_position::<SEGMENT>(reader, bom_bytes, base).unwrap_or(usize::MAX),
                error.to_string(),
            )
        })?;
        let end = scan_position::<SEGMENT>(reader, bom_bytes, base)?;
        let raw = input
            .get(start..end)
            .ok_or_else(|| Error::malformed(start, "parser position escaped input"))?;
        let listening = observer.listening();
        let before = if listening {
            Counters::of(state)
        } else {
            Counters::default()
        };
        let document_start = core::mem::replace(&mut state.document_start, false);

        state.events = checked_add(state.events, 1, Resource::Events, limits.events, start)?;
        check_limit(Resource::TokenBytes, limits.token_bytes, raw.len(), start)?;
        if let Some(at) = illegal
            && at < end
        {
            return Err(Error::malformed(
                at,
                wellformed::illegal_character_detail(input, at),
            ));
        }

        let token = match event {
            Event::Start(tag) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                let summary = check_start(raw, false, start, policy, state, limits)?;
                let space = inspect_attributes(
                    &tag,
                    reader.decoder(),
                    state.current_space(),
                    state,
                    limits,
                    start,
                    summary,
                )?;
                enter_element(state, limits, start)?;
                state
                    .spaces
                    .try_reserve(1)
                    .map_err(|_allocation| Error::Allocation)?;
                state.spaces.push(space);
                Token::Start
            },
            Event::Empty(tag) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                let summary = check_start(raw, true, start, policy, state, limits)?;
                inspect_attributes(
                    &tag,
                    reader.decoder(),
                    state.current_space(),
                    state,
                    limits,
                    start,
                    summary,
                )?;
                enter_empty(state, limits, start)?;
                if let Some(namespaces) = state.namespaces.as_mut() {
                    namespaces.close(state.depth.saturating_add(1));
                }
                Token::Empty
            },
            Event::End(_) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                check_end(raw, start, policy.require_compact)?;
                if state.depth == 0 || state.spaces.pop().is_none() {
                    return Err(Error::malformed(start, "unexpected end element"));
                }
                if let Some(namespaces) = state.namespaces.as_mut() {
                    namespaces.close(state.depth);
                }
                state.depth -= 1;
                Token::End
            },
            Event::Text(text) => {
                let bytes = text.as_ref();
                check_character_context(state.depth, bytes, start)?;
                if policy.well_formed {
                    if cdata_close < start {
                        cdata_close = wellformed::next_cdata_close(input, start);
                    }
                    check_character_data(cdata_close, end)?;
                }
                charge_text(state, limits, bytes.len(), start)?;
                let whitespace = is_xml_whitespace(bytes);
                if policy.require_compact
                    && ((state.depth == 0 && whitespace)
                        || (is_structural_whitespace(bytes)
                            && state.current_space() != Space::Preserve))
                {
                    return Err(Error::NotCompact(Violation {
                        kind: Kind::FormattingWhitespace,
                        offset: start,
                    }));
                }
                if policy.reject_ambiguous_space && state.current_space() != Space::Preserve {
                    if whitespace && !state.text_run_has_explicit_content {
                        state.ambiguous_space_offset.get_or_insert(start);
                    } else if !whitespace {
                        state.ambiguous_space_offset = None;
                        state.text_run_has_explicit_content = true;
                    }
                }
                Token::Character
            },
            Event::CData(data) => {
                if state.depth == 0 {
                    return Err(Error::malformed(
                        start,
                        "CDATA outside the document element",
                    ));
                }
                charge_text(state, limits, data.as_ref().len(), start)?;
                state.ambiguous_space_offset = None;
                state.text_run_has_explicit_content = true;
                Token::Markup
            },
            Event::GeneralRef(reference) => {
                if policy.well_formed {
                    check_reference_token(state.depth, reference.as_ref(), start)?;
                } else {
                    check_character_context(state.depth, reference.as_ref(), start)?;
                }
                charge_text(state, limits, raw.len(), start)?;
                state.ambiguous_space_offset = None;
                state.text_run_has_explicit_content = true;
                Token::Character
            },
            Event::Decl(_) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                check_declaration(raw, start, policy, document_start)?;
                Token::Markup
            },
            Event::Comment(_) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                if policy.well_formed {
                    check_comment(raw, start)?;
                }
                Token::Markup
            },
            Event::PI(_) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                if policy.well_formed {
                    check_processing_instruction(raw, start)?;
                }
                Token::Markup
            },
            Event::DocType(_) => {
                finish_text_run(state, policy.reject_ambiguous_space)?;
                return Err(Error::Doctype { offset: start });
            },
            Event::Eof => {
                if SEGMENT {
                    return Err(Error::malformed(start, "reusable reader reached EOF"));
                }
                finish_text_run(state, policy.reject_ambiguous_space)?;
                break;
            },
        };
        if listening {
            observer.accepted(token, start, end, before, state);
        }
        if SEGMENT && reader.get_ref().is_empty() {
            // The old per-window scan charged and then removed its EOF event.
            // Charge the same synthetic event without asking the reusable
            // reader to enter its terminal state.
            state.events = checked_add(state.events, 1, Resource::Events, limits.events, end)?;
            finish_text_run(state, policy.reject_ambiguous_space)?;
            break;
        }
    }
    Ok(())
}

/// Aggregate budgets the slice auditor has charged, as it counts them.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
struct Counters {
    attributes: usize,
    events: usize,
    text_bytes: usize,
}

impl Counters {
    const fn of(state: &State) -> Self {
        Self {
            attributes: state.attributes,
            events: state.events,
            text_bytes: state.text_bytes,
        }
    }

    /// What was charged between `earlier` and `self`.
    fn since(self, earlier: Self) -> Option<Self> {
        Some(Self {
            attributes: self.attributes.checked_sub(earlier.attributes)?,
            events: self.events.checked_sub(earlier.events)?,
            text_bytes: self.text_bytes.checked_sub(earlier.text_bytes)?,
        })
    }

    /// These totals with `removed` taken out and `added` put in.
    fn replaced(self, removed: Self, added: Self) -> Option<Self> {
        Some(Self {
            attributes: self
                .attributes
                .checked_sub(removed.attributes)?
                .checked_add(added.attributes)?,
            events: self
                .events
                .checked_sub(removed.events)?
                .checked_add(added.events)?,
            text_bytes: self
                .text_bytes
                .checked_sub(removed.text_bytes)?
                .checked_add(added.text_bytes)?,
        })
    }

    const fn within(self, limits: Limits) -> bool {
        self.attributes <= limits.attributes
            && self.events <= limits.events
            && self.text_bytes <= limits.text_bytes
    }
}

fn add_counters(left: Counters, right: Counters) -> Option<Counters> {
    Some(Counters {
        attributes: left.attributes.checked_add(right.attributes)?,
        events: left.events.checked_add(right.events)?,
        text_bytes: left.text_bytes.checked_add(right.text_bytes)?,
    })
}

/// The lexical class of one token the slice auditor accepted.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum Token {
    /// A start tag; its element is now open.
    Start,
    /// An end tag; its element is now closed.
    End,
    /// An empty-element tag.
    Empty,
    /// Other markup delimited by `<` and `>`: an XML declaration, a comment,
    /// a processing instruction or a CDATA section.
    Markup,
    /// Character data or a general reference.
    Character,
}

/// A reader of the tokens the slice auditor accepts.
///
/// An observer sees each token after it passed every check and updated the
/// state, and only reads that state, so it cannot change a verdict.
trait Observer {
    /// Whether the observer still wants tokens. Once it answers `false`, the
    /// scan charges it nothing but this question.
    fn listening(&self) -> bool {
        true
    }

    /// `before` holds the counters as they stood before `token` was charged;
    /// `state` is the auditor's state after it.
    fn accepted(&mut self, token: Token, start: usize, end: usize, before: Counters, state: &State);
}

impl Observer for () {
    #[inline(always)]
    fn listening(&self) -> bool {
        false
    }

    #[inline(always)]
    fn accepted(
        &mut self,
        _token: Token,
        _start: usize,
        _end: usize,
        _before: Counters,
        _state: &State,
    ) {
    }
}

/// Watches the audit of an original payload for the innermost element that
/// covers every byte in which a replacement differs from it.
///
/// Elements are considered as they close, innermost first. The first one that
/// is not the document element, starts at or before the first differing byte,
/// ends at or after the start of the common tail, and whose replacement bytes
/// begin with `<` and end with `>`, is the window.
struct WindowSearch<'r> {
    replacement: &'r [u8],
    original_len: usize,
    /// `original[..prefix] == replacement[..prefix]`.
    prefix: usize,
    /// `original[tail..]` equals the same number of trailing replacement bytes.
    tail: usize,
    /// Open elements that started at or before `prefix`: their start offsets
    /// and the counters before their start tags.
    open: Vec<(usize, Counters)>,
    /// Open elements that started after `prefix`. None of them can cover the
    /// first differing byte.
    untracked: usize,
    found: Option<Window>,
    stopped: bool,
}

impl<'r> WindowSearch<'r> {
    const fn new(replacement: &'r [u8], original_len: usize, prefix: usize, tail: usize) -> Self {
        Self {
            replacement,
            original_len,
            prefix,
            tail,
            open: Vec::new(),
            untracked: 0,
            found: None,
            stopped: false,
        }
    }

    /// Consider the element `original[start..end]`, which has just closed,
    /// leaving `state.depth` elements open around it.
    fn consider(&mut self, start: usize, end: usize, before: Counters, state: &State) {
        // Depth zero is the document element, whose window would be the
        // whole document; an element ending before the common tail does not
        // cover every difference.
        if state.depth == 0 || end < self.tail {
            return;
        }
        let Some(window_end) = end
            .checked_add(self.replacement.len())
            .and_then(|total| total.checked_sub(self.original_len))
        else {
            return;
        };
        if window_end <= start
            || self.replacement.get(start) != Some(&b'<')
            || self.replacement.get(window_end - 1) != Some(&b'>')
        {
            return;
        }
        self.stopped = true;
        // The element has closed, so the bindings in scope are its
        // ancestors': the ones in scope where the window starts. A window
        // whose copy of them cannot be allocated is not used.
        self.found = Counters::of(state).since(before).and_then(|removed| {
            Some(Window {
                original: start..end,
                replacement: start..window_end,
                depth: state.depth,
                removed,
                namespaces: match &state.namespaces {
                    Some(namespaces) => namespaces.try_clone()?,
                    None => Namespaces::new(),
                },
            })
        });
    }
}

impl Observer for WindowSearch<'_> {
    #[inline(always)]
    fn listening(&self) -> bool {
        !self.stopped
    }

    // Always inlined: the pair audit's token loop is instantiated for this
    // observer alone and paired with the boundary recorder, and an outlined
    // call per token costs the pair audit about 1 %.
    #[inline(always)]
    fn accepted(
        &mut self,
        token: Token,
        start: usize,
        end: usize,
        before: Counters,
        state: &State,
    ) {
        match token {
            Token::Start if start <= self.prefix => {
                if self.open.try_reserve(1).is_err() {
                    self.stopped = true;
                    return;
                }
                self.open.push((start, before));
            },
            Token::Start => self.untracked += 1,
            Token::End if self.untracked > 0 => self.untracked -= 1,
            Token::End => match self.open.pop() {
                Some((opened, counters)) => self.consider(opened, end, counters, state),
                None => self.stopped = true,
            },
            Token::Empty if start <= self.prefix => self.consider(start, end, before, state),
            Token::Empty | Token::Markup | Token::Character => {},
        }
    }
}

/// One active source element whose exact closing token still has to be seen.
#[derive(Clone, Copy)]
struct PendingWindow {
    span: usize,
    end: usize,
    /// Depth immediately after the target's start tag.
    depth: usize,
    before: Counters,
}

/// Watches a complete original audit for the exact element ranges named by a
/// bounded set of replacement hints.
///
/// The observer retains no per-window vector. It keeps one pending source
/// element and audits each corresponding replacement slice as soon as that
/// element closes. Any allocation failure or unmatched range disables the
/// candidate while the complete original scan continues.
struct MultiWindowSearch<'s, 'r> {
    spans: &'s [ReplacementSpan],
    replacement: &'r [u8],
    next: usize,
    pending: Option<PendingWindow>,
    namespace_clone_bytes: usize,
    removed: Counters,
    added: Counters,
    count: usize,
    original_bytes: usize,
    replacement_bytes: usize,
    limits: Limits,
    reader: Option<Reader<&'r [u8]>>,
    state: Option<State>,
    last: LastToken,
    eligible: bool,
    failed: bool,
}

impl<'s, 'r> MultiWindowSearch<'s, 'r> {
    fn new(
        spans: &'s [ReplacementSpan],
        replacement: &'r [u8],
        limits: Limits,
        eligible: bool,
        byte_totals: Option<(usize, usize)>,
    ) -> Self {
        let (original_bytes, replacement_bytes) = byte_totals.unwrap_or_default();
        Self {
            spans,
            replacement,
            next: 0,
            pending: None,
            namespace_clone_bytes: 0,
            removed: Counters::default(),
            added: Counters::default(),
            count: 0,
            original_bytes,
            replacement_bytes,
            limits,
            reader: None,
            state: None,
            last: LastToken::default(),
            eligible,
            failed: false,
        }
    }

    fn complete(&self) -> bool {
        self.eligible && !self.failed && self.pending.is_none() && self.next == self.spans.len()
    }

    fn fail(&mut self) {
        self.failed = true;
        self.pending = None;
    }

    fn observe_pending(&mut self, token: Token, end: usize, state: &State) {
        let Some(pending) = self.pending else {
            self.fail();
            return;
        };
        let closes_target_depth = state.depth.checked_add(1) == Some(pending.depth);
        match token {
            Token::End if closes_target_depth => {
                if end != pending.end {
                    self.fail();
                    return;
                }
                self.pending = None;
                self.finish(pending.span, pending.before, state);
            },
            Token::End => {
                if end >= pending.end
                    || state
                        .depth
                        .checked_add(1)
                        .is_some_and(|d| d < pending.depth)
                {
                    self.fail();
                }
            },
            _ if end >= pending.end => self.fail(),
            _ => {},
        }
    }

    fn finish(&mut self, span_index: usize, before: Counters, state: &State) {
        let Some((replacement_start, replacement_end)) = self
            .spans
            .get(span_index)
            .map(|span| (span.replacement.start, span.replacement.end))
        else {
            self.fail();
            return;
        };
        if state.depth == 0 {
            self.fail();
            return;
        }
        let Some(removed) = Counters::of(state).since(before) else {
            self.fail();
            return;
        };
        let Some(namespace_bytes) = state.namespaces.as_ref().map_or_else(
            || Some(size_of::<Namespaces>()),
            Namespaces::clone_memory_charge,
        ) else {
            self.fail();
            return;
        };
        // Keep the established per-window logical admission charge even though
        // the metadata is now transient rather than retained in a `Window`.
        let Some(window_metadata) = size_of::<Window>().checked_sub(size_of::<Namespaces>()) else {
            self.fail();
            return;
        };
        let Some(charge) = namespace_bytes.checked_add(window_metadata) else {
            self.fail();
            return;
        };
        let Some(total) = self.namespace_clone_bytes.checked_add(charge) else {
            self.fail();
            return;
        };
        if total > MAX_REPLACEMENT_NAMESPACE_CLONE_BYTES {
            self.fail();
            return;
        }
        let Some(namespaces) = state
            .namespaces
            .as_ref()
            .map_or_else(|| Some(Namespaces::new()), Namespaces::try_clone)
        else {
            self.fail();
            return;
        };
        self.namespace_clone_bytes = total;
        let Some(added) =
            self.audit_replacement(replacement_start..replacement_end, state.depth, namespaces)
        else {
            self.fail();
            return;
        };
        let Some(removed_total) = add_counters(self.removed, removed) else {
            self.fail();
            return;
        };
        let Some(added_total) = add_counters(self.added, added) else {
            self.fail();
            return;
        };
        let Some(count) = self.count.checked_add(1) else {
            self.fail();
            return;
        };
        self.removed = removed_total;
        self.added = added_total;
        self.count = count;
        let Some(next) = self.next.checked_add(1) else {
            self.fail();
            return;
        };
        self.next = next;
    }

    fn audit_replacement(
        &mut self,
        range: Range<usize>,
        depth: usize,
        namespaces: Namespaces,
    ) -> Option<Counters> {
        let replacement = self.replacement;
        let bytes = replacement.get(range)?;
        if depth == 0 || bytes.first() != Some(&b'<') {
            return None;
        }
        let xml = std::str::from_utf8(bytes).ok()?;
        let characters = wellformed::scan_characters(bytes);
        if characters.illegal.is_some() {
            return None;
        }
        if let Some(state) = self.state.as_mut() {
            state.reset_within(depth, namespaces);
        } else {
            self.state = Some(State::within(depth, namespaces));
        }
        if let Some(reader) = self.reader.as_mut() {
            *reader.get_mut() = bytes;
        } else {
            let mut reader = Reader::from_str(xml);
            reader.config_mut().trim_text(false);
            self.reader = Some(reader);
        }
        self.last = LastToken::default();
        let base = self.reader.as_ref()?.buffer_position();
        let source = Source {
            input: bytes,
            xml,
            bom_bytes: 0,
            characters,
        };
        let reader = self.reader.as_mut()?;
        let state = self.state.as_mut()?;
        scan_reader::<true, _>(
            source,
            self.limits,
            Policy::SOURCE,
            state,
            &mut self.last,
            reader,
            base,
        )
        .ok()?;
        if state.depth != depth
            || !reader.get_ref().is_empty()
            || !self.last.is_markup_ending_at(bytes.len())
        {
            return None;
        }
        let charged = Counters::of(state);
        Some(Counters {
            events: charged.events.checked_sub(1)?,
            ..charged
        })
    }

    fn prove(self, original: Report, limits: Limits) -> Option<ReplacementProof> {
        if !self.complete() {
            return None;
        }
        let totals = Counters {
            attributes: original.attributes,
            events: original.events,
            text_bytes: original.text_bytes,
        }
        .replaced(self.removed, self.added)?;
        if !totals.within(limits) {
            return None;
        }
        Some(ReplacementProof::Windows {
            count: self.count,
            original_bytes: self.original_bytes,
            replacement_bytes: self.replacement_bytes,
        })
    }
}

impl Observer for MultiWindowSearch<'_, '_> {
    #[inline]
    fn listening(&self) -> bool {
        self.eligible && !self.failed && self.next < self.spans.len()
    }

    #[inline]
    fn accepted(
        &mut self,
        token: Token,
        start: usize,
        end: usize,
        before: Counters,
        state: &State,
    ) {
        if self.failed || !self.eligible {
            return;
        }
        if self.pending.is_some() {
            self.observe_pending(token, end, state);
            return;
        }
        let Some(span) = self.spans.get(self.next) else {
            return;
        };
        if span.original.start < start {
            self.fail();
            return;
        }
        if span.original.start > start {
            return;
        }
        let span_end = span.original.end;
        match token {
            Token::Start => {
                self.pending = Some(PendingWindow {
                    span: self.next,
                    end: span.original.end,
                    depth: state.depth,
                    before,
                });
            },
            Token::Empty if end == span_end => self.finish(self.next, before, state),
            Token::Empty => self.fail(),
            Token::End | Token::Markup | Token::Character => self.fail(),
        }
    }
}

/// One element of an original payload and the replacement bytes that took
/// its place.
#[derive(Debug)]
struct Window {
    original: Range<usize>,
    replacement: Range<usize>,
    /// Elements open around the window; at least one, the document element.
    depth: usize,
    /// Counters the original element was charged.
    removed: Counters,
    /// The namespace bindings in scope where the window starts.
    namespaces: Namespaces,
}

impl Window {
    /// Prove the replacement's source-policy verdict from the original's, or
    /// return `None` so the caller audits the replacement completely.
    ///
    /// Only success is decided here. Every failure, and every doubt, is left
    /// to the complete audit, which reports the canonical error and offset.
    fn prove(
        self,
        original: Report,
        replacement: &[u8],
        limits: Limits,
    ) -> Option<ReplacementProof> {
        // A window of more than half the payload saves nothing, and a failure
        // inside it would then be scanned twice.
        if replacement.len() > limits.bytes
            || self.replacement.len().checked_mul(2)? > replacement.len()
        {
            return None;
        }
        let bytes = replacement.get(self.replacement.clone())?;
        let added = audit_window(bytes, limits, self.depth, self.namespaces)?;
        let totals = Counters {
            attributes: original.attributes,
            events: original.events,
            text_bytes: original.text_bytes,
        }
        .replaced(self.removed, added)?;
        if !totals.within(limits) {
            return None;
        }
        Some(ReplacementProof::Window {
            original: self.original,
            replacement: self.replacement,
        })
    }
}

/// Audit `bytes` under the source policy as the content that replaced one
/// element with `depth` elements open around it and `namespaces` in scope:
/// the document element is open, and no element opened outside the window
/// may be closed inside it.
///
/// Returns the counters the window is charged, excluding its own EOF event,
/// or `None` when the window fails a check, holds a character XML does not
/// allow, is not balanced, or does not begin and end with markup.
fn audit_window(
    bytes: &[u8],
    limits: Limits,
    depth: usize,
    namespaces: Namespaces,
) -> Option<Counters> {
    audit_window_observed(bytes, limits, depth, namespaces, &mut ())
}

/// [`audit_window`], with `observer` also reading every token the window
/// scan accepts, its offsets relative to the window.
fn audit_window_observed<O: Observer>(
    bytes: &[u8],
    limits: Limits,
    depth: usize,
    namespaces: Namespaces,
    observer: &mut O,
) -> Option<Counters> {
    if depth == 0 || bytes.first() != Some(&b'<') {
        return None;
    }
    let xml = std::str::from_utf8(bytes).ok()?;
    let characters = wellformed::scan_characters(bytes);
    if characters.illegal.is_some() {
        return None;
    }
    let source = Source {
        input: bytes,
        xml,
        bom_bytes: 0,
        characters,
    };
    let mut state = State::within(depth, namespaces);
    let mut last = LastToken::default();
    scan(
        source,
        limits,
        Policy::SOURCE,
        &mut state,
        &mut successor::Both(&mut last, observer),
    )
    .ok()?;
    if state.depth != depth || !last.is_markup_ending_at(bytes.len()) {
        return None;
    }
    let charged = Counters::of(&state);
    Some(Counters {
        events: charged.events.checked_sub(1)?,
        ..charged
    })
}

/// Remembers the last token a scan accepted.
#[derive(Default)]
struct LastToken {
    token: Option<Token>,
    end: usize,
}

impl LastToken {
    fn is_markup_ending_at(&self, end: usize) -> bool {
        self.end == end && matches!(self.token, Some(Token::End | Token::Empty | Token::Markup))
    }
}

impl Observer for LastToken {
    fn accepted(
        &mut self,
        token: Token,
        _start: usize,
        end: usize,
        _before: Counters,
        _state: &State,
    ) {
        self.token = Some(token);
        self.end = end;
    }
}

/// Bytes compared per slice comparison before the scan narrows down.
const COMPARE_BLOCK: usize = 4096;
/// Bytes compared per slice comparison inside the first unequal block.
const COMPARE_LINE: usize = 64;

/// Length of the longest common prefix of `left` and `right`.
fn common_prefix_len(left: &[u8], right: &[u8]) -> usize {
    let limit = left.len().min(right.len());
    let mut matched = 0;
    for step in [COMPARE_BLOCK, COMPARE_LINE] {
        while matched + step <= limit
            && left[matched..matched + step] == right[matched..matched + step]
        {
            matched += step;
        }
    }
    matched
        + left[matched..limit]
            .iter()
            .zip(&right[matched..limit])
            .take_while(|(left, right)| left == right)
            .count()
}

/// Length of the longest common suffix of `left` and `right`.
fn common_suffix_len(left: &[u8], right: &[u8]) -> usize {
    let limit = left.len().min(right.len());
    let mut matched = 0;
    for step in [COMPARE_BLOCK, COMPARE_LINE] {
        while matched + step <= limit
            && left[left.len() - matched - step..left.len() - matched]
                == right[right.len() - matched - step..right.len() - matched]
        {
            matched += step;
        }
    }
    matched
        + left[..left.len() - matched]
            .iter()
            .rev()
            .zip(right[..right.len() - matched].iter().rev())
            .take(limit - matched)
            .take_while(|(left, right)| left == right)
            .count()
}

fn finish_text_run(state: &mut State, reject_ambiguous_space: bool) -> Result<(), Error> {
    if reject_ambiguous_space && let Some(offset) = state.ambiguous_space_offset.take() {
        return Err(Error::NotCompact(Violation {
            kind: Kind::AmbiguousWhitespace,
            offset,
        }));
    }
    state.ambiguous_space_offset = None;
    state.text_run_has_explicit_content = false;
    Ok(())
}

fn charge_text(
    state: &mut State,
    limits: Limits,
    amount: usize,
    offset: usize,
) -> Result<(), Error> {
    state.text_bytes = checked_add(
        state.text_bytes,
        amount,
        Resource::TextBytes,
        limits.text_bytes,
        offset,
    )?;
    Ok(())
}

fn check_character_context(depth: usize, bytes: &[u8], offset: usize) -> Result<(), Error> {
    if depth == 0 && !is_xml_whitespace(bytes) {
        return Err(Error::malformed(
            offset,
            "character data outside the document element",
        ));
    }
    Ok(())
}

/// Character data holds no `]]>`: `close` is where the first `]]>` at or
/// after the start of a text token that ends at `end` begins.
fn check_character_data(close: usize, end: usize) -> Result<(), Error> {
    if close.saturating_add(3) <= end {
        return Err(Error::malformed(
            close,
            "']]>' is not allowed in character data",
        ));
    }
    Ok(())
}

/// A reference, whose text is between `&` and `;`, stands inside the
/// document element and names a predefined entity or a legal character.
fn check_reference_token(depth: usize, content: &[u8], offset: usize) -> Result<(), Error> {
    if depth == 0 {
        // Only comments, processing instructions and whitespace may stand
        // outside the document element, and a reference is character data.
        return Err(Error::malformed(
            offset,
            "character data outside the document element",
        ));
    }
    wellformed::check_reference(content).map_err(|detail| Error::malformed(offset, detail))
}

fn check_comment(raw: &[u8], offset: usize) -> Result<(), Error> {
    wellformed::check_comment(raw).map_err(|(at, detail)| Error::malformed(offset + at, detail))
}

fn check_processing_instruction(raw: &[u8], offset: usize) -> Result<(), Error> {
    wellformed::check_processing_instruction(raw)
        .map_err(|(at, detail)| Error::malformed(offset + at, detail))
}

fn enter_element(state: &mut State, limits: Limits, offset: usize) -> Result<(), Error> {
    if state.depth == 0 {
        if state.roots != 0 {
            return Err(Error::malformed(offset, "multiple document elements"));
        }
        state.roots = 1;
    }
    state.depth = checked_add(state.depth, 1, Resource::Depth, limits.depth, offset)?;
    state.max_depth = state.max_depth.max(state.depth);
    Ok(())
}

fn enter_empty(state: &mut State, limits: Limits, offset: usize) -> Result<(), Error> {
    if state.depth == 0 {
        if state.roots != 0 {
            return Err(Error::malformed(offset, "multiple document elements"));
        }
        state.roots = 1;
    }
    let depth = checked_add(state.depth, 1, Resource::Depth, limits.depth, offset)?;
    state.max_depth = state.max_depth.max(depth);
    Ok(())
}

#[inline]
fn inspect_attributes(
    tag: &BytesStart<'_>,
    decoder: Decoder,
    inherited: Space,
    state: &mut State,
    limits: Limits,
    offset: usize,
    summary: AttributeSummary,
) -> Result<Space, Error> {
    // `check_start` has completed the full lexical and (for the source
    // policy) namespace pass.  A zero-attribute tag has no iterator work or
    // aggregate charge, while one raw non-`xml:space` attribute has exactly
    // one aggregate charge and cannot change the inherited space.  Keep the
    // checked iterator for the cases where it still owns an observable
    // contract: multiple attributes and every `xml:space` value.
    match summary {
        AttributeSummary::Zero => return Ok(inherited),
        AttributeSummary::One { xml_space: false } => {
            state.attributes = checked_add(
                state.attributes,
                1,
                Resource::Attributes,
                limits.attributes,
                offset,
            )?;
            return Ok(inherited);
        },
        AttributeSummary::One { xml_space: true } | AttributeSummary::Many => {},
    }
    inspect_checked_attributes(tag, decoder, inherited, state, limits, offset)
}

fn inspect_checked_attributes(
    tag: &BytesStart<'_>,
    decoder: Decoder,
    inherited: Space,
    state: &mut State,
    limits: Limits,
    offset: usize,
) -> Result<Space, Error> {
    let mut space = inherited;
    // `check_start` has already refused a tag over the per-element limit;
    // this counter keeps quick-xml's duplicate check, whose cost grows with
    // the names already seen in the tag, bounded by that limit on its own.
    let mut element_attributes = 0usize;
    for attribute_result in tag.checked_attributes() {
        element_attributes = checked_add(
            element_attributes,
            1,
            Resource::ElementAttributes,
            limits.element_attributes,
            offset,
        )?;
        let attribute =
            attribute_result.map_err(|error| Error::malformed(offset, error.to_string()))?;
        state.attributes = checked_add(
            state.attributes,
            1,
            Resource::Attributes,
            limits.attributes,
            offset,
        )?;
        if attribute.key.as_ref() == b"xml:space" {
            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
                .map_err(|error| Error::malformed(offset, error.to_string()))?;
            space = match value.as_ref() {
                "default" => Space::Default,
                "preserve" => Space::Preserve,
                _ => {
                    return Err(Error::malformed(
                        offset,
                        "xml:space must be 'default' or 'preserve'",
                    ));
                },
            };
        }
    }
    Ok(space)
}

/// Checks an XML declaration token. Under a well-formed policy it must be
/// the document's first token and follow the declaration grammar.
fn check_declaration(
    raw: &[u8],
    offset: usize,
    policy: Policy,
    document_start: bool,
) -> Result<(), Error> {
    if policy.well_formed && !document_start {
        return Err(Error::malformed(
            offset,
            "an XML declaration is allowed only at the start of the document",
        ));
    }
    let Some(inner) = raw
        .strip_prefix(b"<?")
        .and_then(|value| value.strip_suffix(b"?>"))
    else {
        return Err(Error::malformed(offset, "invalid XML declaration boundary"));
    };
    let names_end = inner
        .iter()
        .position(|byte| is_space(*byte))
        .unwrap_or(inner.len());
    // A declaration's pseudo-attributes are not element attributes; the
    // per-element limit does not apply to them.
    check_attribute_layout(
        inner,
        names_end,
        offset + 2,
        policy,
        usize::MAX,
        |_attribute| Ok(()),
    )?;
    if policy.well_formed {
        wellformed::check_declaration_grammar(raw)
            .map_err(|(at, detail)| Error::malformed(offset + at, detail))?;
    }
    Ok(())
}

fn check_end(raw: &[u8], offset: usize, compact: bool) -> Result<(), Error> {
    let Some(inner) = raw
        .strip_prefix(b"</")
        .and_then(|value| value.strip_suffix(b">"))
    else {
        return Err(Error::malformed(offset, "invalid end-tag boundary"));
    };
    if let Some(index) = inner.iter().position(|byte| is_space(*byte)) {
        let trailing = inner[index..].iter().all(|byte| is_space(*byte));
        if !compact {
            // `</name >` is well-formed XML that a producer may write; only an
            // end tag carrying markup after its name stays refused.
            if trailing {
                return Ok(());
            }
            return Err(Error::malformed(
                offset + 2 + index,
                "end tag must not carry markup after its name",
            ));
        }
        let kind = if trailing {
            Kind::WhitespaceBeforeClose
        } else {
            Kind::AttributeSeparation
        };
        return Err(Error::NotCompact(Violation {
            kind,
            offset: offset + 2 + index,
        }));
    }
    Ok(())
}

/// A bounded result of the complete first pass over one tag's attributes.
///
/// The raw key comparison deliberately matches `inspect_attributes`; the
/// summary is not an XML namespace or decoded-value classification.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum AttributeSummary {
    Zero,
    One { xml_space: bool },
    Many,
}

impl AttributeSummary {
    fn observe(&mut self, name: &[u8]) {
        *self = match *self {
            Self::Zero => Self::One {
                xml_space: name == b"xml:space",
            },
            Self::One { .. } | Self::Many => Self::Many,
        };
    }
}

/// Checks one start or empty-element tag: its layout and its attribute count
/// against [`Resource::ElementAttributes`], and under a well-formed policy its
/// element and attribute names, its attribute values, and its namespace
/// declarations and prefixes, which it binds for the element at
/// `state.depth + 1`.
fn check_start(
    raw: &[u8],
    empty: bool,
    offset: usize,
    policy: Policy,
    state: &mut State,
    limits: Limits,
) -> Result<AttributeSummary, Error> {
    let Some(without_open) = raw.strip_prefix(b"<") else {
        return Err(Error::malformed(offset, "invalid start-tag boundary"));
    };
    let inner = if empty {
        without_open.strip_suffix(b"/>")
    } else {
        without_open.strip_suffix(b">")
    }
    .ok_or_else(|| Error::malformed(offset, "invalid start-tag close"))?;
    let inner_offset = offset + 1;
    if !policy.well_formed {
        let name_end = inner
            .iter()
            .position(|byte| is_space(*byte))
            .unwrap_or(inner.len());
        let mut summary = AttributeSummary::Zero;
        check_attribute_layout(
            inner,
            name_end,
            inner_offset,
            policy,
            limits.element_attributes,
            |attribute| {
                summary.observe(&inner[attribute.name]);
                Ok(())
            },
        )?;
        return Ok(summary);
    }

    let (name_end, colon) = wellformed::scan_qname(inner, 0, false);
    let colon = colon.map_err(|detail| Error::malformed(inner_offset, detail))?;
    let depth = state.depth.saturating_add(1);
    let State {
        namespaces,
        prefixed,
        ..
    } = state;
    let namespaces = namespaces.get_or_insert_with(Namespaces::new);
    prefixed.clear();
    let mut summary = AttributeSummary::Zero;
    check_attribute_layout(
        inner,
        name_end,
        inner_offset,
        policy,
        limits.element_attributes,
        |attribute| {
            summary.observe(&inner[attribute.name.clone()]);
            let name = &inner[attribute.name.clone()];
            let value = &inner[attribute.value];
            let at = inner_offset + attribute.name.start;
            match attribute.colon {
                None if name == b"xmlns" => namespaces.declare(None, value, depth, at),
                None => Ok(()),
                Some(colon) => match &inner[attribute.name.start..colon] {
                    b"xmlns" => namespaces.declare(
                        Some(&inner[colon + 1..attribute.name.end]),
                        value,
                        depth,
                        at,
                    ),
                    // `xml` is bound by definition and no other prefix may share
                    // its namespace name, so an `xml:` attribute needs neither
                    // resolution nor an expanded-name comparison.
                    b"xml" => Ok(()),
                    _ => {
                        prefixed
                            .try_reserve(1)
                            .map_err(|_allocation| Error::Allocation)?;
                        prefixed.push(Prefixed::new(
                            attribute.name.start,
                            colon,
                            attribute.name.end,
                        ));
                        Ok(())
                    },
                },
            }
        },
    )?;
    namespaces.check_tag(inner, colon, prefixed, inner_offset)?;
    Ok(summary)
}

/// The bytes an attribute value scan stops at: both quotes, `<` and `&`.
static VALUE_STOP: [bool; 256] = {
    let mut stop = [false; 256];
    stop[b'"' as usize] = true;
    stop[b'\'' as usize] = true;
    stop[b'<' as usize] = true;
    stop[b'&' as usize] = true;
    stop
};

/// One attribute [`check_attribute_layout`] found. Offsets are within the
/// text it was given.
struct AttributeSpan {
    name: Range<usize>,
    /// The name's colon, if it has one; found only under a well-formed
    /// policy.
    colon: Option<usize>,
    value: Range<usize>,
}

/// Checks the attributes of a tag or declaration, `inner`, whose name ends at
/// `names_end`: their separation and layout, their number against
/// `max_attributes`, and under a well-formed policy that each name is a
/// qualified name and each value is well-formed; then passes each to `visit`,
/// in order.
///
/// The count is checked as each attribute starts, before its name is read, so
/// a tag over the limit costs no more than the attributes the limit admits.
fn check_attribute_layout<F>(
    inner: &[u8],
    names_end: usize,
    offset: usize,
    policy: Policy,
    max_attributes: usize,
    mut visit: F,
) -> Result<(), Error>
where
    F: FnMut(AttributeSpan) -> Result<(), Error>,
{
    let compact = policy.require_compact;
    if names_end >= inner.len() {
        return Ok(());
    }
    let mut cursor = names_end;
    let mut attributes = 0usize;

    loop {
        let separator = cursor;
        while cursor < inner.len() && is_space(inner[cursor]) {
            cursor += 1;
        }
        if cursor == inner.len() {
            if !compact {
                // Whitespace before the tag close is a producer spelling.
                return Ok(());
            }
            return Err(Error::NotCompact(Violation {
                kind: Kind::WhitespaceBeforeClose,
                offset: offset + separator,
            }));
        }
        if compact && (cursor != separator + 1 || inner[separator] != b' ') {
            return Err(Error::NotCompact(Violation {
                kind: Kind::AttributeSeparation,
                offset: offset + separator,
            }));
        }
        attributes = checked_add(
            attributes,
            1,
            Resource::ElementAttributes,
            max_attributes,
            offset + cursor,
        )?;

        let name_start = cursor;
        let mut name = Ok(None);
        if policy.well_formed {
            (cursor, name) = wellformed::scan_qname(inner, name_start, true);
        } else {
            while cursor < inner.len() && !is_space(inner[cursor]) && inner[cursor] != b'=' {
                cursor += 1;
            }
        }
        if cursor == name_start {
            return Err(Error::malformed(offset + cursor, "missing attribute name"));
        }
        let name_end = cursor;
        if cursor == inner.len() || is_space(inner[cursor]) {
            if compact {
                return Err(Error::NotCompact(Violation {
                    kind: Kind::AttributeSeparation,
                    offset: offset + cursor,
                }));
            }
            // XML permits whitespace around `=`; the attribute must still have
            // one, and a name with no value stays refused.
            while cursor < inner.len() && is_space(inner[cursor]) {
                cursor += 1;
            }
            if cursor == inner.len() || inner[cursor] != b'=' {
                return Err(Error::malformed(
                    offset + cursor,
                    "attribute name must be followed by '='",
                ));
            }
        }
        cursor += 1;
        if cursor == inner.len() || is_space(inner[cursor]) {
            if compact {
                return Err(Error::NotCompact(Violation {
                    kind: Kind::AttributeSeparation,
                    offset: offset + cursor,
                }));
            }
            while cursor < inner.len() && is_space(inner[cursor]) {
                cursor += 1;
            }
            if cursor == inner.len() {
                return Err(Error::malformed(
                    offset + cursor,
                    "attribute value must be quoted",
                ));
            }
        }

        let quote = inner[cursor];
        if quote != b'\'' && quote != b'"' {
            return Err(Error::malformed(
                offset + cursor,
                "attribute value must be quoted",
            ));
        }
        cursor += 1;
        let value_start = cursor;
        // One pass over the value, stopping only at quotes, `<` and `&`: the
        // last two are rare, and only a value that holds one is checked
        // further.
        let mut markup = false;
        loop {
            while cursor < inner.len() && !VALUE_STOP[usize::from(inner[cursor])] {
                cursor += 1;
            }
            match inner.get(cursor) {
                None => break,
                Some(&byte) if byte == quote => break,
                Some(&byte) => {
                    markup |= byte != b'"' && byte != b'\'';
                    cursor += 1;
                },
            }
        }
        if cursor == inner.len() {
            return Err(Error::malformed(
                offset + cursor,
                "unterminated attribute value",
            ));
        }
        let mut colon = None;
        if policy.well_formed {
            colon = name
                .map_err(|detail| Error::malformed(offset + name_start, detail))?
                .map(|colon| name_start + colon);
            if markup {
                wellformed::check_attribute_value(&inner[value_start..cursor])
                    .map_err(|(at, detail)| Error::malformed(offset + value_start + at, detail))?;
            }
        }
        visit(AttributeSpan {
            name: name_start..name_end,
            colon,
            value: value_start..cursor,
        })?;
        cursor += 1;
        if cursor == inner.len() {
            return Ok(());
        }
        if !is_space(inner[cursor]) {
            return Err(Error::malformed(
                offset + cursor,
                "missing attribute separator",
            ));
        }
    }
}

fn check_limit(
    resource: Resource,
    limit: usize,
    actual: usize,
    offset: usize,
) -> Result<(), Error> {
    if actual > limit {
        return Err(Error::Limit {
            resource,
            limit,
            actual,
            offset,
        });
    }
    Ok(())
}

fn checked_add(
    current: usize,
    amount: usize,
    resource: Resource,
    limit: usize,
    offset: usize,
) -> Result<usize, Error> {
    let actual = current.saturating_add(amount);
    check_limit(resource, limit, actual, offset)?;
    Ok(actual)
}

fn is_xml_whitespace(bytes: &[u8]) -> bool {
    !bytes.is_empty() && bytes.iter().all(|byte| is_space(*byte))
}

fn is_structural_whitespace(bytes: &[u8]) -> bool {
    is_xml_whitespace(bytes)
        && bytes
            .iter()
            .any(|byte| matches!(byte, b'\t' | b'\n' | b'\r'))
}

const fn is_space(byte: u8) -> bool {
    matches!(byte, b' ' | b'\t' | b'\n' | b'\r')
}

const fn minimum(left: usize, right: usize) -> usize {
    if left < right { left } else { right }
}

fn position(reader: &Reader<&[u8]>) -> usize {
    match usize::try_from(reader.buffer_position()) {
        Ok(value) => value,
        Err(_) => usize::MAX,
    }
}

/// Bounded verification over named XML package parts.
pub mod package {
    use super::{Error as DocumentError, Limits as DocumentLimits, verify as verify_document};
    use core::fmt;

    /// Returns whether a package member must be treated as XML.
    ///
    /// Package conventions identify XML both lexically (`.xml`, `.rels`, and
    /// `.rdf`) and through a manifest/content-type media type. Parameters are
    /// ignored and media type matching is ASCII case-insensitive.
    #[must_use]
    pub fn is_xml_part(name: &str, media_type: &str) -> bool {
        is_xml_name(name) || is_xml_media_type(media_type)
    }

    /// Returns whether a media type denotes XML according to the XML media
    /// type registrations and structured syntax suffix convention.
    #[must_use]
    pub fn is_xml_media_type(media_type: &str) -> bool {
        let essence = media_type
            .split_once(';')
            .map_or(media_type, |(value, _parameters)| value)
            .trim();
        essence.eq_ignore_ascii_case("application/xml")
            || essence.eq_ignore_ascii_case("text/xml")
            || essence
                .get(essence.len().saturating_sub(4)..)
                .is_some_and(|suffix| suffix.eq_ignore_ascii_case("+xml"))
    }

    fn is_xml_name(name: &str) -> bool {
        let leaf = name.rsplit('/').next().unwrap_or(name);
        if leaf.eq_ignore_ascii_case("[Content_Types].xml") {
            return true;
        }
        leaf.rsplit_once('.').is_some_and(|(_, extension)| {
            extension.eq_ignore_ascii_case("xml")
                || extension.eq_ignore_ascii_case("rels")
                || extension.eq_ignore_ascii_case("rdf")
        })
    }

    /// A borrowed named XML package member.
    #[derive(Clone, Copy, Debug)]
    pub struct Part<'a> {
        bytes: &'a [u8],
        name: &'a str,
    }

    impl<'a> Part<'a> {
        /// Creates a borrowed part without copying its name or payload.
        #[must_use]
        pub const fn new(name: &'a str, bytes: &'a [u8]) -> Self {
            Self { bytes, name }
        }

        /// Part payload.
        #[must_use]
        pub const fn bytes(self) -> &'a [u8] {
            self.bytes
        }

        /// Archive-relative diagnostic name.
        #[must_use]
        pub const fn name(self) -> &'a str {
            self.name
        }
    }

    /// Finite aggregate and per-document package audit limits.
    #[derive(Clone, Copy, Debug, Eq, PartialEq)]
    pub struct Limits {
        document: DocumentLimits,
        bytes: usize,
        parts: usize,
    }

    impl Limits {
        /// Creates an explicit package profile.
        #[must_use]
        pub const fn new(document: DocumentLimits, max_parts: usize, max_bytes: usize) -> Self {
            Self {
                document,
                bytes: max_bytes,
                parts: max_parts,
            }
        }

        /// Per-document limits.
        #[must_use]
        pub const fn document(self) -> DocumentLimits {
            self.document
        }

        /// Maximum aggregate XML payload bytes.
        #[must_use]
        pub const fn max_bytes(self) -> usize {
            self.bytes
        }

        /// Maximum named XML parts.
        #[must_use]
        pub const fn max_parts(self) -> usize {
            self.parts
        }
    }

    impl Default for Limits {
        fn default() -> Self {
            Self::new(DocumentLimits::default(), 65_536, 256 * 1024 * 1024)
        }
    }

    /// Aggregate package audit accounting.
    #[derive(Clone, Copy, Debug, Eq, PartialEq)]
    #[must_use]
    pub struct Report {
        attributes: usize,
        bytes: usize,
        events: usize,
        max_depth: usize,
        parts: usize,
        text_bytes: usize,
    }

    impl Report {
        /// Aggregate attributes.
        #[must_use]
        pub const fn attributes(self) -> usize {
            self.attributes
        }

        /// Aggregate XML bytes.
        #[must_use]
        pub const fn bytes(self) -> usize {
            self.bytes
        }

        /// Aggregate parser events.
        #[must_use]
        pub const fn events(self) -> usize {
            self.events
        }

        /// Greatest per-document depth.
        #[must_use]
        pub const fn max_depth(self) -> usize {
            self.max_depth
        }

        /// Number of audited parts.
        #[must_use]
        pub const fn parts(self) -> usize {
            self.parts
        }

        /// Aggregate character-data bytes.
        #[must_use]
        pub const fn text_bytes(self) -> usize {
            self.text_bytes
        }
    }

    /// Package-level audit failure borrowing the failing part name.
    #[derive(Debug)]
    #[non_exhaustive]
    pub enum Error<'a> {
        /// Aggregate package budget exceeded.
        Limit {
            /// Resource name (`parts` or `bytes`).
            resource: &'static str,
            /// Inclusive limit.
            limit: usize,
            /// First value beyond the limit.
            actual: usize,
        },
        /// One named XML part failed verification.
        Part {
            /// Borrowed archive-relative name.
            name: &'a str,
            /// Typed document failure.
            source: DocumentError,
        },
    }

    impl fmt::Display for Error<'_> {
        fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
            match self {
                Self::Limit {
                    resource,
                    limit,
                    actual,
                } => write!(
                    formatter,
                    "XML package {resource} limit {limit} exceeded by {actual}"
                ),
                Self::Part { name, source } => write!(formatter, "XML part '{name}': {source}"),
            }
        }
    }

    impl std::error::Error for Error<'_> {
        fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
            match self {
                Self::Limit { .. } => None,
                Self::Part { source, .. } => Some(source),
            }
        }
    }

    /// Verifies a sequence of generated OOXML/ODF or referenced XML assets.
    ///
    /// Parts are consumed incrementally and payloads remain borrowed.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Limit`] for an aggregate package-budget breach or
    /// [`Error::Part`] with the borrowed name and typed document failure.
    pub fn verify<'a, I>(parts: I, limits: Limits) -> Result<Report, Error<'a>>
    where
        I: IntoIterator<Item = Part<'a>>,
    {
        let mut report = Report {
            attributes: 0,
            bytes: 0,
            events: 0,
            max_depth: 0,
            parts: 0,
            text_bytes: 0,
        };

        for part in parts {
            report.parts = package_add(report.parts, 1, "parts", limits.parts)?;
            report.bytes = package_add(report.bytes, part.bytes.len(), "bytes", limits.bytes)?;
            let item =
                verify_document(part.bytes, limits.document).map_err(|source| Error::Part {
                    name: part.name,
                    source,
                })?;
            report.attributes = report.attributes.saturating_add(item.attributes());
            report.events = report.events.saturating_add(item.events());
            report.max_depth = report.max_depth.max(item.max_depth());
            report.text_bytes = report.text_bytes.saturating_add(item.text_bytes());
        }
        Ok(report)
    }

    fn package_add<'a>(
        current: usize,
        amount: usize,
        resource: &'static str,
        limit: usize,
    ) -> Result<usize, Error<'a>> {
        let actual = current.saturating_add(amount);
        if actual > limit {
            return Err(Error::Limit {
                resource,
                limit,
                actual,
            });
        }
        Ok(actual)
    }
}

#[cfg(test)]
mod stream_tests {
    use super::*;

    struct Chunked<'a> {
        input: &'a [u8],
        position: usize,
        chunk: usize,
    }

    impl<'a> Chunked<'a> {
        fn new(input: &'a [u8], chunk: usize) -> Self {
            Self {
                input,
                position: 0,
                chunk: chunk.max(1),
            }
        }
    }

    impl Read for Chunked<'_> {
        fn read(&mut self, output: &mut [u8]) -> io::Result<usize> {
            let available = self.fill_buf()?;
            let amount = available.len().min(output.len());
            output[..amount].copy_from_slice(&available[..amount]);
            self.consume(amount);
            Ok(amount)
        }
    }

    impl BufRead for Chunked<'_> {
        fn fill_buf(&mut self) -> io::Result<&[u8]> {
            let end = self
                .position
                .saturating_add(self.chunk)
                .min(self.input.len());
            Ok(&self.input[self.position..end])
        }

        fn consume(&mut self, amount: usize) {
            self.position = self.position.saturating_add(amount).min(self.input.len());
        }
    }

    struct Failing;

    impl Read for Failing {
        fn read(&mut self, _output: &mut [u8]) -> io::Result<usize> {
            Err(io::Error::other("test source failure"))
        }
    }

    impl BufRead for Failing {
        fn fill_buf(&mut self) -> io::Result<&[u8]> {
            Err(io::Error::other("test source failure"))
        }

        fn consume(&mut self, _amount: usize) {}
    }

    fn limits(input: &[u8]) -> Limits {
        Limits::new(input.len(), 32, 256, 256, 256, input.len()).expect("finite test limits")
    }

    #[test]
    fn reader_matches_slice_report_across_one_byte_chunks() {
        let xml = b"<?xml version=\"1.0\"?><root xml:space=\"preserve\">\n<child>e\xC3\xA9</child><![CDATA[  ]]>&amp;&#32;<?keep x?></root>";
        let expected = verify(xml, limits(xml)).expect("slice XML is valid");
        let actual = verify_reader(Chunked::new(xml, 1), limits(xml))
            .expect("one-byte chunks must preserve XML semantics");
        assert_eq!(actual, expected);
    }

    #[test]
    fn reader_matches_slice_bom_admission() {
        let xml = b"\xEF\xBB\xBF<?xml version=\"1.0\"?><root/>";
        let expected = verify(xml, limits(xml)).expect("a UTF-8 BOM is valid XML");
        let actual = verify_reader(Chunked::new(xml, 1), limits(xml))
            .expect("streaming XML must preserve the slice framing rule");
        assert_eq!(actual, expected);
        assert_eq!(actual.bytes(), xml.len());
    }

    #[test]
    fn authored_reader_preserves_authored_whitespace_policy() {
        let xml = b"<root> <child/></root>";
        let error = verify_authored_reader(Chunked::new(xml, 2), limits(xml))
            .expect_err("ambiguous authored whitespace must be refused");
        assert!(matches!(
            error,
            StreamError::Audit(Error::NotCompact(violation))
                if violation.kind() == Kind::AmbiguousWhitespace
        ));

        let preserved = b"<root xml:space=\"preserve\"> <child/></root>";
        let _report = verify_authored_reader(Chunked::new(preserved, 1), limits(preserved))
            .expect("explicit xml:space must preserve the text run");
    }

    #[test]
    fn token_window_fails_before_unbounded_parser_growth() {
        let xml = b"<root>12345678901234567</root>";
        let profile = Limits::new(xml.len(), 8, 64, 64, 16, xml.len()).unwrap();
        let error = verify_reader(Chunked::new(xml, 1), profile)
            .expect_err("the text event exceeds the token window");
        assert!(matches!(
            error,
            StreamError::Audit(Error::Limit {
                resource: Resource::TokenBytes,
                limit: 16,
                actual: 17,
                ..
            })
        ));
    }

    #[test]
    fn total_window_fails_with_audit_limit() {
        let xml = b"<root/>";
        let profile = Limits::new(xml.len() - 1, 8, 64, 64, 64, 64).unwrap();
        let error = verify_reader(Chunked::new(xml, 1), profile)
            .expect_err("the final byte exceeds the total window");
        assert!(matches!(
            error,
            StreamError::Audit(Error::Limit {
                resource: Resource::Bytes,
                limit,
                actual,
                ..
            }) if limit == xml.len() - 1 && actual == xml.len()
        ));
    }

    #[test]
    fn source_failures_are_distinguished_from_audit_failures() {
        let error = verify_reader(Failing, Limits::default())
            .expect_err("the source error must be retained");
        assert!(
            matches!(error, StreamError::Input(source) if source.to_string() == "test source failure")
        );
    }

    #[test]
    fn streamed_encoding_offsets_include_markup_prefixes() {
        let xml = b"<root a=\"\xFF\"/>";
        let error = verify_reader(Chunked::new(xml, 1), limits(xml))
            .expect_err("invalid UTF-8 in an attribute must be rejected");
        assert!(matches!(
            error,
            StreamError::Audit(Error::Encoding { valid_up_to: 9 })
        ));
    }

    #[test]
    fn streaming_memory_bound_accounts_for_depth_and_token_windows() {
        let limits = Limits::new(1024, 4, 32, 32, 16, 1024).unwrap();
        let bound = limits
            .streaming_memory_upper_bound()
            .expect("finite profile must have a representable envelope");
        assert!(bound >= (limits.max_token_bytes() + 1) * 2);
        let deep = Limits::new(1024, 8, 32, 32, 16, 1024).unwrap();
        assert!(deep.streaming_memory_upper_bound().unwrap() > bound);
    }

    #[test]
    fn streaming_memory_bound_caps_per_event_attribute_scratch_at_token_window() {
        let token_bytes = 4096;
        let aggregate =
            Limits::new(1024, 4, 32, Limits::ATTRIBUTE_CEILING, token_bytes, 1024).unwrap();
        let token_cap = Limits::new(1024, 4, 32, token_bytes + 1, token_bytes, 1024).unwrap();

        assert_eq!(
            aggregate.streaming_memory_upper_bound(),
            token_cap.streaming_memory_upper_bound(),
            "aggregate attribute accounting must not size one-event scratch"
        );
    }

    #[test]
    fn aggregate_attribute_budget_remains_independent_of_token_scratch() {
        let mut xml = b"<r>".to_vec();
        for _ in 0..16 {
            xml.extend_from_slice(b"<x a=\"1\"/>");
        }
        xml.extend_from_slice(b"</r>");

        let limits = Limits::new(xml.len(), 2, 64, 16, 10, 0).unwrap();
        let report = verify_reader(Chunked::new(&xml, 1), limits)
            .expect("aggregate attributes across events must remain accepted");
        assert_eq!(report.attributes(), 16);
    }

    #[test]
    fn streaming_memory_bound_reports_checked_arithmetic_overflow() {
        let overflowing = Limits::bounded(0, 0, 0, usize::MAX, usize::MAX, 0);
        assert_eq!(
            overflowing.streaming_memory_upper_bound(),
            None,
            "token-window arithmetic must fail closed on usize overflow"
        );
    }
}
