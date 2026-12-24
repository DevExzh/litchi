//! Bounded fresh ODT publication from an ordered plain-text paragraph source.
//!
//! Each paragraph is consumed once and encoded into a bounded reusable XML
//! fragment. Spaces, tabs, and line feeds use ODF controls when needed to
//! preserve their meaning; carriage returns require an explicit caller policy
//! and are refused here. Rich content and edits to an existing document belong
//! to the corresponding document APIs.
//!
//! A failure can leave a partial caller sink. The returned error preserves its
//! cause and the number of bytes acknowledged by the sink; discard that output.
//!
//! ```
//! use litchi_core::ExecutionContext;
//! use litchi_odt::streaming::{StreamingLimits, stream_plain_paragraphs_to};
//! # fn example(context: &ExecutionContext) -> Result<(), Box<dyn std::error::Error>> {
//! let mut output = Vec::new();
//! let report = stream_plain_paragraphs_to(
//!     &mut output, ["Hello", "  spaces\tand\nlines  "], context, StreamingLimits::default(),
//! )?;
//! assert_eq!(report.paragraphs(), 2);
//! # Ok(()) }
//! ```

mod paragraph;

use paragraph::{ParagraphWriter, PlainTextFailure, emit_paragraph, validate_plain_text};
use std::{error::Error as StdError, fmt, io::Write, result::Result};

use litchi_core::{Error, ExecutionContext, ExecutionError, Resource};
use litchi_odf_common::core::private::{
    BudgetedOutput, LocalLimit, ProducerFailure, StreamError, StreamingFormat,
};
use litchi_odf_common::core::{
    GeneratedXmlEnvelope, GeneratedXmlLimits, PackageWriter, PackageWriterError,
    StreamingArchiveLimits,
};

const ODT_MIME: &str = "application/vnd.oasis.opendocument.text";
const CONTENT_PATH: &str = "content.xml";
const CONTENT_MEDIA_TYPE: &str = "text/xml";
const MAX_TEXT_BLOCKS: usize = 1_000_000;
const MAX_TEXT_BYTES: usize = 64 * 1024 * 1024;
const MAX_CONTENT_BYTES: usize = 256 * 1024 * 1024;
const MAX_SPACE_COUNT: usize = 1_000_000;
const DEFAULT_MAX_PARAGRAPHS: usize = MAX_TEXT_BLOCKS;
const DEFAULT_MAX_PARAGRAPH_TEXT_BYTES: usize = 1 << 20;
// The common audit default is 16 MiB of lexical character data. Keep the
// default provider profile constructible through the checked constructor;
// callers may select the 64 MiB ordinary-reader ceiling with a wider audit
// profile.
const DEFAULT_MAX_TOTAL_TEXT_BYTES: usize = 16 << 20;
const DEFAULT_MAX_PARAGRAPH_XML_BYTES: usize = 4 << 20;
const DEFAULT_MAX_CONTENT_XML_BYTES: usize = 32 << 20;
const DEFAULT_MAX_OUTPUT_BYTES: u64 = 512 << 20;
const COMMON_METADATA_RESERVATION: usize = 64 * 1024;
const MAX_MEMBER_NAME_BYTES: u64 = 32;

// The common generated-XML envelope accepts declaration/start events in its
// prefix and only matching end events in its suffix.  The Builder's optional
// empty scripts/font-face/automatic-style children therefore cannot be put in
// this prefix.  They are optional for this simple text document; the static
// styles and meta members below retain the Builder defaults exactly.
// The buffered and streaming roles therefore compare semantic paragraph
// projections for canonical corpora; they must not claim lexical content-XML
// identity.
const CONTENT_PREFIX: &[u8] = b"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\" xmlns:dr3d=\"urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0\" xmlns:math=\"http://www.w3.org/1998/Math/MathML\" xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" xmlns:script=\"urn:oasis:names:tc:opendocument:xmlns:script:1.0\" xmlns:ooo=\"http://openoffice.org/2004/office\" xmlns:ooow=\"http://openoffice.org/2004/writer\" xmlns:oooc=\"http://openoffice.org/2004/calc\" xmlns:dom=\"http://www.w3.org/2001/xml-events\" xmlns:xforms=\"http://www.w3.org/2002/xforms\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" office:version=\"1.3\"><office:body><office:text>";
const CONTENT_SUFFIX: &[u8] = b"</office:text></office:body></office:document-content>";

/// The fresh package's `meta.xml`, naming litchi as its generator. Built
/// once per process, so each streamed package borrows it.
static DEFAULT_META_XML: std::sync::LazyLock<Vec<u8>> = std::sync::LazyLock::new(|| {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-meta xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" office:version=\"1.3\"><office:meta><meta:generator>{}</meta:generator></office:meta></office:document-meta>",
        litchi_core::producer::NAME_AND_VERSION
    )
    .into_bytes()
});

const DEFAULT_STYLES_XML: &[u8] = b"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document-styles xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\" xmlns:dr3d=\"urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0\" xmlns:math=\"http://www.w3.org/1998/Math/MathML\" xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" xmlns:script=\"urn:oasis:names:tc:opendocument:xmlns:script:1.0\" office:version=\"1.3\"><office:font-face-decls/><office:styles><!-- Numbered list style --><text:list-style style:name=\"L1\"><text:list-level-style-number text:level=\"1\" text:style-name=\"Numbering_20_Symbols\" style:num-format=\"1\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\"><style:list-level-label-alignment text:label-followed-by=\"listtab\" text:list-tab-stop-position=\"1.27cm\" fo:text-indent=\"-0.635cm\" fo:margin-left=\"1.27cm\"/></style:list-level-properties></text:list-level-style-number><text:list-level-style-number text:level=\"2\" text:style-name=\"Numbering_20_Symbols\" style:num-format=\"1\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\"><style:list-level-label-alignment text:label-followed-by=\"listtab\" text:list-tab-stop-position=\"1.905cm\" fo:text-indent=\"-0.635cm\" fo:margin-left=\"1.905cm\"/></style:list-level-properties></text:list-level-style-number><text:list-level-style-number text:level=\"3\" text:style-name=\"Numbering_20_Symbols\" style:num-format=\"1\"><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\"><style:list-level-label-alignment text:label-followed-by=\"listtab\" text:list-tab-stop-position=\"2.54cm\" fo:text-indent=\"-0.635cm\" fo:margin-left=\"2.54cm\"/></style:list-level-properties></text:list-level-style-number></text:list-style></office:styles><office:automatic-styles/><office:master-styles/></office:document-styles>";

/// Provider-owned finite limits.  The defaults are narrower than the reader's
/// hard ceilings; callers may widen them only within those ceilings.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct StreamingLimits {
    max_paragraphs: usize,
    max_paragraph_text_bytes: usize,
    max_total_text_bytes: usize,
    max_paragraph_xml_bytes: usize,
    max_content_xml_bytes: usize,
    max_output_bytes: u64,
    xml_audit: GeneratedXmlLimits,
}

impl StreamingLimits {
    pub fn new(
        max_paragraphs: usize,
        max_paragraph_text_bytes: usize,
        max_total_text_bytes: usize,
        max_paragraph_xml_bytes: usize,
        max_content_xml_bytes: usize,
        max_output_bytes: u64,
        xml_audit: GeneratedXmlLimits,
    ) -> Result<Self, StreamingError> {
        if max_paragraphs == 0 || max_paragraphs > MAX_TEXT_BLOCKS {
            return Err(invalid(format!(
                "max_paragraphs must be in 1..={MAX_TEXT_BLOCKS}"
            )));
        }
        if max_paragraph_text_bytes == 0 || max_paragraph_text_bytes > MAX_TEXT_BYTES {
            return Err(invalid(format!(
                "max_paragraph_text_bytes must be in 1..={MAX_TEXT_BYTES}"
            )));
        }
        if max_total_text_bytes == 0 || max_total_text_bytes > MAX_TEXT_BYTES {
            return Err(invalid(format!(
                "max_total_text_bytes must be in 1..={MAX_TEXT_BYTES}"
            )));
        }
        if max_paragraph_xml_bytes == 0 || max_paragraph_xml_bytes > MAX_CONTENT_BYTES {
            return Err(invalid(
                "max_paragraph_xml_bytes must be finite and positive",
            ));
        }
        if max_content_xml_bytes == 0 || max_content_xml_bytes > MAX_CONTENT_BYTES {
            return Err(invalid(format!(
                "max_content_xml_bytes must be in 1..={MAX_CONTENT_BYTES}"
            )));
        }
        let minimum_content_bytes = CONTENT_PREFIX
            .len()
            .checked_add(CONTENT_SUFFIX.len())
            .ok_or_else(|| invalid("fixed ODT content shell length overflows usize"))?;
        if max_content_xml_bytes < minimum_content_bytes {
            return Err(invalid(format!(
                "max_content_xml_bytes must fit the empty content shell ({minimum_content_bytes} bytes)"
            )));
        }
        if max_paragraph_xml_bytes > max_content_xml_bytes {
            return Err(invalid(
                "max_paragraph_xml_bytes must not exceed max_content_xml_bytes",
            ));
        }
        if max_output_bytes < 22 {
            return Err(invalid(
                "max_output_bytes must fit the minimum empty ZIP end record",
            ));
        }
        if max_content_xml_bytes > xml_audit.max_bytes() {
            return Err(invalid(
                "max_content_xml_bytes must not exceed XML byte audit limit",
            ));
        }
        if max_total_text_bytes > xml_audit.max_text_bytes() {
            return Err(invalid(
                "max_total_text_bytes must not exceed XML text audit limit",
            ));
        }
        Ok(Self {
            max_paragraphs,
            max_paragraph_text_bytes,
            max_total_text_bytes,
            max_paragraph_xml_bytes,
            max_content_xml_bytes,
            max_output_bytes,
            xml_audit,
        })
    }

    #[must_use]
    pub const fn max_paragraphs(self) -> usize {
        self.max_paragraphs
    }

    #[must_use]
    pub const fn max_paragraph_text_bytes(self) -> usize {
        self.max_paragraph_text_bytes
    }

    #[must_use]
    pub const fn max_total_text_bytes(self) -> usize {
        self.max_total_text_bytes
    }

    #[must_use]
    pub const fn max_paragraph_xml_bytes(self) -> usize {
        self.max_paragraph_xml_bytes
    }

    #[must_use]
    pub const fn max_content_xml_bytes(self) -> usize {
        self.max_content_xml_bytes
    }

    #[must_use]
    pub const fn max_output_bytes(self) -> u64 {
        self.max_output_bytes
    }

    /// Lexical XML-audit profile applied to the generated content member.
    #[must_use]
    pub const fn xml_audit(self) -> GeneratedXmlLimits {
        self.xml_audit
    }

    /// Modeled retained provider memory; ZIP/auditor allocator peaks are not
    /// included in this reservation claim.
    pub fn required_memory_bytes(self) -> Result<u64, StreamingError> {
        let shell = CONTENT_PREFIX
            .len()
            .checked_add(CONTENT_SUFFIX.len())
            .ok_or_else(|| invalid("fixed ODT shell length overflows usize"))?;
        let shell_memory = shell
            .checked_mul(2)
            .ok_or_else(|| invalid("ODT shell memory length overflows usize"))?;
        let bytes = self
            .max_paragraph_xml_bytes
            .checked_add(shell_memory)
            .and_then(|size| size.checked_add(COMMON_METADATA_RESERVATION))
            .ok_or_else(|| invalid("ODT retained memory length overflows usize"))?;
        u64::try_from(bytes).map_err(|_| invalid("ODT retained memory length exceeds u64"))
    }

    fn content_xml_audit(self) -> Result<GeneratedXmlLimits, StreamingError> {
        // The composed content member gets its own byte ceiling.  Keeping the
        // caller's lexical/text/event limits avoids applying the content cap
        // to the fixed styles and metadata members, which are audited through
        // their ordinary package path.
        GeneratedXmlLimits::new(
            self.max_content_xml_bytes,
            self.xml_audit.max_depth(),
            self.xml_audit.max_events(),
            self.xml_audit.max_attributes(),
            self.xml_audit.max_token_bytes(),
            self.xml_audit.max_text_bytes(),
        )
        .map_err(|error| invalid(format!("invalid content XML audit limits: {error}")))
    }
}

impl Default for StreamingLimits {
    fn default() -> Self {
        Self {
            max_paragraphs: DEFAULT_MAX_PARAGRAPHS,
            max_paragraph_text_bytes: DEFAULT_MAX_PARAGRAPH_TEXT_BYTES,
            max_total_text_bytes: DEFAULT_MAX_TOTAL_TEXT_BYTES,
            max_paragraph_xml_bytes: DEFAULT_MAX_PARAGRAPH_XML_BYTES,
            max_content_xml_bytes: DEFAULT_MAX_CONTENT_XML_BYTES,
            max_output_bytes: DEFAULT_MAX_OUTPUT_BYTES,
            xml_audit: GeneratedXmlLimits::default(),
        }
    }
}

/// Counts returned after all provider buffers and reservations have dropped.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct ParagraphStreamReport {
    paragraphs: usize,
    input_text_bytes: usize,
    content_xml_bytes: usize,
}

impl ParagraphStreamReport {
    #[must_use]
    pub const fn paragraphs(self) -> usize {
        self.paragraphs
    }

    #[must_use]
    pub const fn input_text_bytes(self) -> usize {
        self.input_text_bytes
    }

    #[must_use]
    pub const fn content_xml_bytes(self) -> usize {
        self.content_xml_bytes
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
/// Format-neutral source category for an output failure.
pub enum PublicationFailureKind {
    /// Metadata or envelope admission failed before payload publication.
    Preflight,
    /// The paragraph iterator or provider fragment producer failed.
    Producer,
    /// The caller-owned sink rejected output bytes.
    Sink,
    /// ZIP framing or a member publication failed.
    Archive,
    /// A finite provider, XML, or archive limit was reached.
    Limit,
    /// Manifest or final ZIP end-record publication failed.
    Finalization,
}

#[derive(Debug)]
/// A publication failure with the accepted caller-sink prefix length.
pub struct PublicationError {
    written: u64,
    kind: PublicationFailureKind,
    source: Box<dyn StdError + Send + Sync + 'static>,
}

impl PublicationError {
    #[must_use]
    pub const fn written(&self) -> u64 {
        self.written
    }

    #[must_use]
    pub const fn kind(&self) -> PublicationFailureKind {
        self.kind
    }
}

impl fmt::Display for PublicationError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(
            f,
            "ODT paragraph publication failed after {} byte(s): {}",
            self.written, self.source
        )
    }
}

impl StdError for PublicationError {
    fn source(&self) -> Option<&(dyn StdError + 'static)> {
        Some(self.source.as_ref())
    }
}

#[derive(Debug)]
/// Error returned by the bounded ODT paragraph stream.
pub enum StreamingError {
    Invalid {
        error: Error,
        written: u64,
    },
    Execution {
        written: u64,
        error: ExecutionError,
    },
    Producer {
        written: u64,
        source: Box<dyn StdError + Send + Sync + 'static>,
    },
    LimitExceeded {
        resource: &'static str,
        observed: u64,
        limit: u64,
        written: u64,
    },
    CounterOverflow {
        resource: &'static str,
        written: u64,
    },
    Publication(PublicationError),
}

impl fmt::Display for StreamingError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Invalid { error, written } => {
                write!(
                    f,
                    "ODT paragraph input was invalid after {written} byte(s): {error}"
                )
            },
            Self::Execution { written, error } => {
                write!(
                    f,
                    "ODT paragraph stream stopped after {written} byte(s): {error}"
                )
            },
            Self::Producer { written, source } => {
                write!(
                    f,
                    "ODT paragraph source failed after {written} byte(s): {source}"
                )
            },
            Self::LimitExceeded {
                resource,
                observed,
                limit,
                written,
            } => write!(
                f,
                "ODT paragraph limit for {resource} exceeded: {observed} > {limit} after {written} byte(s)"
            ),
            Self::CounterOverflow { resource, written } => write!(
                f,
                "ODT paragraph counter {resource} overflowed after {written} byte(s)"
            ),
            Self::Publication(error) => error.fmt(f),
        }
    }
}

impl StdError for StreamingError {
    fn source(&self) -> Option<&(dyn StdError + 'static)> {
        match self {
            Self::Invalid { error, .. } => Some(error),
            Self::Execution { error, .. } => Some(error),
            Self::Producer { source, .. } => Some(source.as_ref()),
            Self::Publication(error) => Some(error),
            Self::LimitExceeded { .. } | Self::CounterOverflow { .. } => None,
        }
    }
}

fn invalid(message: impl Into<String>) -> StreamingError {
    StreamingError::Invalid {
        error: Error::InvalidFormat(message.into()),
        written: 0,
    }
}

/// Infallible source adapter. The iterator is consumed exactly once.
pub fn stream_plain_paragraphs_to<W, I, S>(
    output: &mut W,
    paragraphs: I,
    context: &ExecutionContext,
    limits: StreamingLimits,
) -> Result<ParagraphStreamReport, StreamingError>
where
    W: Write + ?Sized,
    I: IntoIterator<Item = S>,
    S: AsRef<str>,
{
    try_stream_plain_paragraphs_to(
        output,
        paragraphs.into_iter().map(Ok::<_, Error>),
        context,
        limits,
    )
}

/// Fallible source variant. Each item may be a borrowed `&str`, owned
/// `String`, or `Cow<str>` through `AsRef<str>`. A source failure is retained
/// as a typed producer error and is never confused with common ZIP or
/// caller-sink failure.
pub fn try_stream_plain_paragraphs_to<W, I, S>(
    output: &mut W,
    paragraphs: I,
    context: &ExecutionContext,
    limits: StreamingLimits,
) -> Result<ParagraphStreamReport, StreamingError>
where
    W: Write + ?Sized,
    I: IntoIterator<Item = litchi_core::Result<S>>,
    S: AsRef<str>,
{
    context
        .check()
        .map_err(|error| StreamingError::execution(error, 0))?;
    let shell_bytes = CONTENT_PREFIX.len() + CONTENT_SUFFIX.len();
    if shell_bytes > limits.max_content_xml_bytes {
        return Err(StreamingError::limit(
            LocalLimit::new(
                "content XML bytes",
                shell_bytes,
                limits.max_content_xml_bytes,
            ),
            0,
        ));
    }
    let _memory = context
        .reserve(Resource::Memory, limits.required_memory_bytes()?)
        .map_err(|error| StreamingError::execution(error, 0))?;
    let envelope = GeneratedXmlEnvelope::try_new(CONTENT_PREFIX, CONTENT_SUFFIX)
        .map_err(|error| StreamingError::Invalid { error, written: 0 })?;
    let content_xml_audit = limits.content_xml_audit()?;
    let content_limit = u64::try_from(limits.max_content_xml_bytes)
        .map_err(|_| invalid("content XML limit exceeds u64"))?;
    let fixed_uncompressed = u64::try_from(
        ODT_MIME
            .len()
            .checked_add(DEFAULT_META_XML.as_slice().len())
            .and_then(|size| size.checked_add(DEFAULT_STYLES_XML.len()))
            .ok_or_else(|| invalid("fixed ODT member size overflow"))?,
    )
    .map_err(|_| invalid("fixed ODT member size exceeds u64"))?;
    let total_limit = content_limit
        .checked_add(fixed_uncompressed)
        .and_then(|size| size.checked_add(256 * 1024))
        .ok_or_else(|| invalid("ODT package total size overflow"))?;
    let fixed_entry_limit = ODT_MIME
        .len()
        .max(DEFAULT_META_XML.as_slice().len())
        .max(DEFAULT_STYLES_XML.len());
    let fixed_entry_limit = u64::try_from(fixed_entry_limit.max(8 * 1024))
        .map_err(|_| invalid("fixed ODT entry limit exceeds u64"))?;
    let max_entry_limit = content_limit.max(fixed_entry_limit);
    let archive_limits = StreamingArchiveLimits::new(
        5,
        MAX_MEMBER_NAME_BYTES,
        (64 * 1024).min(limits.max_output_bytes),
    )
    .with_byte_limits(max_entry_limit, total_limit, limits.max_output_bytes)
    .with_compressed_size_limit(limits.max_output_bytes);

    let shell_work = CONTENT_PREFIX
        .len()
        .checked_add(CONTENT_SUFFIX.len())
        .ok_or_else(|| invalid("ODT content shell work length overflows usize"))?;
    let shell_work = u64::try_from(shell_work)
        .map_err(|_| invalid("ODT content shell work length exceeds u64"))?;
    if let Err(error) = context.consume(Resource::Work, shell_work) {
        return Err(StreamingError::execution(error, 0));
    }

    let mut sink = output;
    let mut budgeted = BudgetedOutput::new(
        &mut sink,
        context,
        limits.max_output_bytes,
        StreamingFormat::Odt,
    );
    let mut package = PackageWriter::with_writer(&mut budgeted, archive_limits);
    if let Err(error) = package.set_mimetype_streaming(ODT_MIME) {
        drop(package);
        return Err(budgeted.map_package_error(error, PublicationFailureKind::Preflight));
    }

    let mut producer = ProducerState::new(paragraphs.into_iter(), context, limits);
    let generated = package.add_generated_xml(
        CONTENT_PATH,
        CONTENT_MEDIA_TYPE,
        envelope,
        content_xml_audit,
        limits.max_paragraph_xml_bytes,
        |fragment| producer.next_fragment(fragment),
    );
    let generated = match generated {
        Ok(report) => report,
        Err(error) => {
            drop(package);
            return Err(budgeted.map_error(
                error,
                producer.failure.take(),
                PublicationFailureKind::Producer,
                PublicationFailureKind::Archive,
            ));
        },
    };

    // These static XML members use the existing Builder grammar. The common
    // authored-XML seam audits comments and preserves typed archive progress;
    // BudgetedOutput still checks context and retains accepted sink bytes.
    for (path, bytes) in [
        ("styles.xml", DEFAULT_STYLES_XML),
        ("meta.xml", DEFAULT_META_XML.as_slice()),
    ] {
        if let Err(error) = context.check() {
            drop(package);
            return Err(StreamingError::execution(error, budgeted.accepted()));
        }
        let work = match u64::try_from(bytes.len()) {
            Ok(work) => work,
            Err(_) => {
                drop(package);
                return Err(StreamingError::Invalid {
                    error: Error::InvalidFormat("static ODT XML length exceeds u64".to_string()),
                    written: budgeted.accepted(),
                });
            },
        };
        if let Err(error) = context.consume(Resource::Work, work) {
            drop(package);
            return Err(StreamingError::execution(error, budgeted.accepted()));
        }
        if let Err(error) = package.add_authored_xml(path, bytes, CONTENT_MEDIA_TYPE) {
            drop(package);
            return Err(budgeted.map_package_error(error, PublicationFailureKind::Archive));
        }
    }

    let paragraphs = producer.paragraphs;
    let input_text_bytes = producer.input_text_bytes;
    let finish = package.finish_to_writer();
    if let Err(error) = finish {
        return Err(budgeted.map_error(
            error,
            producer.failure.take(),
            PublicationFailureKind::Finalization,
            PublicationFailureKind::Finalization,
        ));
    }
    if let Err(error) = budgeted.final_check() {
        return Err(StreamingError::execution(error, budgeted.accepted()));
    }
    Ok(ParagraphStreamReport {
        paragraphs,
        input_text_bytes,
        content_xml_bytes: generated.bytes(),
    })
}

struct ProducerState<'context, I, S> {
    source: I,
    context: &'context ExecutionContext,
    limits: StreamingLimits,
    paragraphs: usize,
    input_text_bytes: usize,
    content_xml_bytes: usize,
    failure: Option<ProducerFailure>,
    _item: std::marker::PhantomData<fn() -> S>,
}

impl<'context, I, S> ProducerState<'context, I, S> {
    fn new(source: I, context: &'context ExecutionContext, limits: StreamingLimits) -> Self {
        Self {
            source,
            context,
            limits,
            paragraphs: 0,
            input_text_bytes: 0,
            content_xml_bytes: CONTENT_PREFIX.len() + CONTENT_SUFFIX.len(),
            failure: None,
            _item: std::marker::PhantomData,
        }
    }

    fn fail(&mut self, failure: ProducerFailure) {
        ProducerFailure::record(&mut self.failure, failure);
    }
}

impl<'context, I, S> ProducerState<'context, I, S>
where
    I: Iterator<Item = litchi_core::Result<S>>,
    S: AsRef<str>,
{
    fn next_fragment(&mut self, output: &mut dyn Write) -> litchi_core::Result<bool> {
        if let Err(error) = self.context.check() {
            self.fail(ProducerFailure::Execution(error.clone()));
            return Err(Error::Other(error.to_string()));
        }
        if self.paragraphs == self.limits.max_paragraphs {
            if let Some(item) = self.source.next() {
                if let Err(error) = item {
                    self.fail(ProducerFailure::Source(error));
                    return Err(Error::Other(
                        "paragraph source returned an error".to_string(),
                    ));
                }
                self.fail(ProducerFailure::Limit(LocalLimit::new(
                    "paragraphs",
                    self.paragraphs.saturating_add(1),
                    self.limits.max_paragraphs,
                )));
                return Err(Error::InvalidFormat(
                    "paragraph iterator exceeds max_paragraphs".to_string(),
                ));
            }
            return Ok(false);
        }
        let Some(item) = self.source.next() else {
            return Ok(false);
        };
        let value = match item {
            Ok(value) => value,
            Err(error) => {
                self.fail(ProducerFailure::Source(error));
                return Err(Error::Other(
                    "paragraph source returned an error".to_string(),
                ));
            },
        };
        let value = value.as_ref();
        if value.len() > self.limits.max_paragraph_text_bytes {
            self.fail(ProducerFailure::Limit(LocalLimit::new(
                "paragraph text bytes",
                value.len(),
                self.limits.max_paragraph_text_bytes,
            )));
            return Err(Error::InvalidFormat(
                "paragraph text exceeds max_paragraph_text_bytes".to_string(),
            ));
        }
        let total = match self.input_text_bytes.checked_add(value.len()) {
            Some(total) => total,
            None => {
                self.fail(ProducerFailure::CounterOverflow("aggregate text bytes"));
                return Err(Error::InvalidFormat(
                    "aggregate text counter overflow".to_string(),
                ));
            },
        };
        if total > self.limits.max_total_text_bytes {
            self.fail(ProducerFailure::Limit(LocalLimit::new(
                "aggregate text bytes",
                total,
                self.limits.max_total_text_bytes,
            )));
            return Err(Error::InvalidFormat(
                "paragraph source exceeds max_total_text_bytes".to_string(),
            ));
        }
        let input_bytes = match u64::try_from(value.len()) {
            Ok(bytes) => bytes,
            Err(_) => {
                self.fail(ProducerFailure::CounterOverflow("input text bytes"));
                return Err(Error::InvalidFormat(
                    "paragraph input length exceeds u64".to_string(),
                ));
            },
        };
        if let Err(error) = self.context.consume(Resource::InputBytes, input_bytes) {
            self.fail(ProducerFailure::Execution(error.clone()));
            return Err(Error::Other(error.to_string()));
        }
        // This charge accounts for the attempted source item. The report
        // counters below advance only after its complete fragment succeeds.
        match validate_plain_text(value, self.context) {
            Ok(()) => {},
            Err(PlainTextFailure::Invalid(error)) => {
                self.fail(ProducerFailure::Invalid(error.to_string()));
                return Err(error);
            },
            Err(PlainTextFailure::Execution(error)) => {
                self.fail(ProducerFailure::Execution(error.clone()));
                return Err(Error::Other(error.to_string()));
            },
        }
        if let Err(error) = self.context.consume(Resource::Objects, 1) {
            self.fail(ProducerFailure::Execution(error.clone()));
            return Err(Error::Other(error.to_string()));
        }
        // Objects covers the admitted paragraph stage, while the public
        // report remains a successful-fragment count.
        let mut paragraph = ParagraphWriter::new(
            output,
            self.context,
            self.limits.max_paragraph_xml_bytes,
            self.content_xml_bytes,
            self.limits.max_content_xml_bytes,
        );
        let result = emit_paragraph(&mut paragraph, value);
        if let Some(failure) = paragraph.failure.take() {
            self.fail(failure);
        }
        if let Err(error) = result {
            self.fail(ProducerFailure::Untyped);
            return Err(error);
        }
        self.input_text_bytes = total;
        self.content_xml_bytes = self
            .content_xml_bytes
            .checked_add(paragraph.bytes)
            .ok_or_else(|| Error::InvalidFormat("content XML counter overflow".to_string()))?;
        self.paragraphs = match self.paragraphs.checked_add(1) {
            Some(value) => value,
            None => {
                self.fail(ProducerFailure::CounterOverflow("paragraphs"));
                return Err(Error::InvalidFormat(
                    "paragraph counter overflow".to_string(),
                ));
            },
        };
        Ok(true)
    }
}

impl StreamError for StreamingError {
    type Kind = PublicationFailureKind;
    const SINK: Self::Kind = PublicationFailureKind::Sink;

    fn source_error(error: Error, written: u64) -> Self {
        Self::Producer {
            written,
            source: Box::new(error),
        }
    }

    fn invalid_text(message: String, written: u64) -> Self {
        Self::Invalid {
            error: Error::InvalidFormat(message),
            written,
        }
    }

    fn limit(limit: LocalLimit, written: u64) -> Self {
        Self::LimitExceeded {
            resource: limit.resource,
            observed: limit.observed,
            limit: limit.limit,
            written,
        }
    }

    fn counter_overflow(resource: &'static str, written: u64) -> Self {
        Self::CounterOverflow { resource, written }
    }

    fn execution(error: ExecutionError, written: u64) -> Self {
        Self::Execution { written, error }
    }

    fn publication(source: PackageWriterError, kind: Self::Kind, written: u64) -> Self {
        Self::Publication(PublicationError {
            written,
            kind,
            source: Box::new(source),
        })
    }
}
