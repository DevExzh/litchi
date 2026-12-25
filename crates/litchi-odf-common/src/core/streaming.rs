//! Bounded publication shared by the fresh ODF streaming writers.

use std::io::Write;

use litchi_core::{Error, ExecutionContext, ExecutionError, Resource};

use super::{
    GeneratedXmlLimitResource as XmlResource, PackageWriterError,
    PackageWriterLimitResource as ArchiveResource,
};

mod sink;
pub use sink::BudgetedOutput;
use sink::SinkFailure;

/// The providers have distinct diagnostic strings and archive progress rules.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Format {
    Odt,
    Ods,
    Odp,
}

#[derive(Clone, Copy)]
pub struct LocalLimit {
    pub resource: &'static str,
    pub observed: u64,
    pub limit: u64,
}

impl LocalLimit {
    pub fn new(resource: &'static str, observed: usize, limit: usize) -> Self {
        Self {
            resource,
            observed: u64::try_from(observed).unwrap_or(u64::MAX),
            limit: u64::try_from(limit).unwrap_or(u64::MAX),
        }
    }
}

/// A typed producer failure outranks the transport failure wrapping it.
pub enum ProducerFailure {
    /// The originating source error takes precedence over all later failures.
    Source(Error),
    /// Invalid generated text outranks limits encountered while unwinding.
    Invalid(String),
    /// Keep the provider's observed usage ahead of generic counter overflow.
    Limit(LocalLimit),
    /// An unrepresentable count has no precise observed usage.
    CounterOverflow(&'static str),
    /// Preserve cancellation or a shared budget error over an untyped failure.
    Execution(ExecutionError),
    /// Consult the sink and package writer for the underlying cause.
    Untyped,
}

impl ProducerFailure {
    const fn priority(&self) -> u8 {
        match self {
            Self::Source(_) => 5,
            Self::Invalid(_) => 4,
            Self::Limit(_) => 3,
            Self::CounterOverflow(_) => 2,
            Self::Execution(_) => 1,
            Self::Untyped => 0,
        }
    }

    pub fn record(slot: &mut Option<Self>, failure: Self) {
        if slot
            .as_ref()
            .is_none_or(|current| failure.priority() >= current.priority())
        {
            *slot = Some(failure);
        }
    }
}

/// Construct the provider's public error after resolving the cause and progress.
pub trait StreamError: Sized {
    type Kind;
    const SINK: Self::Kind;

    fn source_error(error: Error, written: u64) -> Self;
    fn invalid_text(message: String, written: u64) -> Self;
    fn limit(limit: LocalLimit, written: u64) -> Self;
    fn counter_overflow(resource: &'static str, written: u64) -> Self;
    fn execution(error: ExecutionError, written: u64) -> Self;
    fn publication(source: PackageWriterError, kind: Self::Kind, written: u64) -> Self;
}

impl BudgetedOutput<'_> {
    pub fn map_error<E: StreamError>(
        &self,
        error: PackageWriterError,
        failure: Option<ProducerFailure>,
        untyped: E::Kind,
        fallback: E::Kind,
    ) -> E {
        let written = self.accepted();
        match failure {
            Some(ProducerFailure::Source(source)) => E::source_error(source, written),
            Some(ProducerFailure::Invalid(message)) => E::invalid_text(message, written),
            Some(ProducerFailure::Limit(limit)) => E::limit(limit, written),
            Some(ProducerFailure::CounterOverflow(resource)) => {
                E::counter_overflow(resource, written)
            },
            Some(ProducerFailure::Execution(error)) => E::execution(error, written),
            Some(ProducerFailure::Untyped) => self.map_package_error(error, untyped),
            None => self.map_package_error(error, fallback),
        }
    }

    pub fn map_package_error<E: StreamError>(&self, error: PackageWriterError, kind: E::Kind) -> E {
        // ODS retains the larger transport count for archive errors. Execution
        // always reports only the bytes the caller's sink acknowledged.
        let written = match self.format {
            Format::Ods => self.accepted().max(error.written().unwrap_or(0)),
            Format::Odt | Format::Odp => self.accepted(),
        };
        let kind = match &self.failure {
            Some(SinkFailure::Execution(error)) => {
                return E::execution(error.clone(), self.accepted());
            },
            Some(SinkFailure::Limit { observed }) => {
                return E::limit(
                    LocalLimit {
                        resource: "output bytes",
                        observed: *observed,
                        limit: self.maximum,
                    },
                    written,
                );
            },
            Some(SinkFailure::Sink) => E::SINK,
            None => kind,
        };
        if let Some(limit) = error.limit() {
            let resource = match limit.resource() {
                ArchiveResource::FileCount => "file count",
                ArchiveResource::MemberNameBytes => "member name bytes",
                ArchiveResource::MetadataBytes => "metadata bytes",
                ArchiveResource::OutputBytes => "output bytes",
                ArchiveResource::CompressedSize if self.format == Format::Ods => {
                    "compressed member bytes"
                },
                ArchiveResource::EntrySize if self.format == Format::Ods => {
                    "uncompressed member bytes"
                },
                ArchiveResource::TotalSize if self.format == Format::Ods => {
                    "total uncompressed bytes"
                },
                ArchiveResource::Other if self.format == Format::Ods => "package resource",
                ArchiveResource::CompressedSize => "compressed member size",
                ArchiveResource::EntrySize => "member bytes",
                ArchiveResource::TotalSize => "total member bytes",
                ArchiveResource::Other => "archive resource",
            };
            return E::limit(
                LocalLimit {
                    resource,
                    observed: limit.actual(),
                    limit: limit.maximum(),
                },
                written,
            );
        }
        // ODS exposes XML audit failures through its publication source chain.
        if self.format != Format::Ods
            && let Some(limit) = error.xml_limit()
        {
            let resource = match limit.resource() {
                XmlResource::Attributes => "XML attributes",
                XmlResource::Bytes => "XML bytes",
                XmlResource::Depth => "XML depth",
                XmlResource::Events => "XML events",
                XmlResource::TextBytes => "XML text bytes",
                XmlResource::TokenBytes => "XML token bytes",
                _ => "XML resource",
            };
            return E::limit(
                LocalLimit::new(resource, limit.actual(), limit.maximum()),
                written,
            );
        }
        E::publication(error, kind, written)
    }
}

/// Bound each borrowed write and its work charge while the provider polls
/// cancellation for each scalar it admits.
pub const MAX_PLAIN_TEXT_SPAN_BYTES: usize = 256;

/// Only a failed batch admission needs scalar writes. Keep the provider's
/// byte writer responsible for the exact first refused scalar.
pub enum PlainSpanResult<'a> {
    Written,
    Fallback(&'a str),
}

impl PlainSpanResult<'_> {
    pub fn or_scalars(
        self,
        mut write: impl FnMut(&[u8]) -> litchi_core::Result<()>,
    ) -> litchi_core::Result<()> {
        if let Self::Fallback(text) = self {
            for character in text.chars() {
                let mut encoded = [0_u8; 4];
                write(character.encode_utf8(&mut encoded).as_bytes())?;
            }
        }
        Ok(())
    }
}

/// Try a safe UTF-8 span. A length or work refusal leaves the counters and
/// failure slot untouched so the provider can retry at scalar boundaries.
/// Cancellation and I/O failures stop the fragment immediately.
pub fn write_plain_span<'text>(
    output: &mut dyn Write,
    context: &ExecutionContext,
    written: &mut usize,
    maximum: usize,
    failure: &mut Option<ProducerFailure>,
    text: &'text str,
) -> litchi_core::Result<PlainSpanResult<'text>> {
    let mut execution = |error: ExecutionError| {
        ProducerFailure::record(failure, ProducerFailure::Execution(error.clone()));
        Error::Other(error.to_string())
    };
    context.check().map_err(&mut execution)?;
    let Some(next) = written.checked_add(text.len()) else {
        return Ok(PlainSpanResult::Fallback(text));
    };
    if next > maximum {
        return Ok(PlainSpanResult::Fallback(text));
    }
    let Ok(amount) = u64::try_from(text.len()) else {
        return Ok(PlainSpanResult::Fallback(text));
    };
    match context.consume(Resource::Work, amount) {
        Ok(()) => {},
        Err(ExecutionError::ResourceLimit(_)) => return Ok(PlainSpanResult::Fallback(text)),
        Err(error) => return Err(execution(error)),
    }
    output.write_all(text.as_bytes())?;
    *written = next;
    Ok(PlainSpanResult::Written)
}
