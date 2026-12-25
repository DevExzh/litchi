//! Execution checks and accepted-prefix accounting at the caller's sink.

use std::{
    error::Error as StdError,
    fmt,
    io::{self, Write},
};

use litchi_core::{ExecutionContext, ExecutionError, Resource};

use super::Format;

pub struct BudgetedOutput<'a> {
    sink: &'a mut dyn Write,
    context: &'a ExecutionContext,
    accepted: u64,
    pub(super) maximum: u64,
    pub(super) format: Format,
    pub(super) failure: Option<SinkFailure>,
}

impl<'a> BudgetedOutput<'a> {
    pub fn new(
        sink: &'a mut dyn Write,
        context: &'a ExecutionContext,
        maximum: u64,
        format: Format,
    ) -> Self {
        Self {
            sink,
            context,
            maximum,
            format,
            accepted: 0,
            failure: None,
        }
    }

    pub fn accepted(&self) -> u64 {
        self.accepted
    }

    pub fn final_check(&self) -> Result<(), ExecutionError> {
        self.context.check()
    }

    fn execution(&mut self, error: ExecutionError) -> io::Error {
        self.record(SinkFailure::Execution(error.clone()));
        io::Error::other(BudgetedIoError(error, self.format))
    }

    // A retried Interrupted write leaves Sink recorded. A later failure of
    // equal priority replaces the previous one.
    fn record(&mut self, failure: SinkFailure) {
        if self
            .failure
            .as_ref()
            .is_none_or(|current| failure.priority() >= current.priority())
        {
            self.failure = Some(failure);
        }
    }
}

pub(super) enum SinkFailure {
    /// Cancellation or reservation failure overrides both local causes.
    Execution(ExecutionError),
    /// Preserve the rejected byte count even if cleanup fails at the sink.
    Limit { observed: u64 },
    /// A sink error or write of zero bytes. A later typed cause wins.
    Sink,
}

impl SinkFailure {
    const fn priority(&self) -> u8 {
        match self {
            Self::Execution(_) => 2,
            Self::Limit { .. } => 1,
            Self::Sink => 0,
        }
    }
}

#[derive(Debug)]
struct BudgetedIoError(ExecutionError, Format);

impl fmt::Display for BudgetedIoError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        self.0.fmt(f)
    }
}

impl StdError for BudgetedIoError {
    fn source(&self) -> Option<&(dyn StdError + 'static)> {
        if self.1 == Format::Ods {
            Some(&self.0)
        } else {
            None
        }
    }
}

impl Write for BudgetedOutput<'_> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if bytes.is_empty() {
            return Ok(0);
        }
        self.context
            .check()
            .map_err(|error| self.execution(error))?;
        let amount = u64::try_from(bytes.len()).map_err(|_| {
            io::Error::other(match self.format {
                Format::Odt => "output write exceeds u64",
                Format::Odp => "ODP output write exceeds u64",
                Format::Ods => "caller sink write length exceeds u64",
            })
        })?;
        let next = self.accepted.checked_add(amount).ok_or_else(|| {
            self.record(SinkFailure::Limit { observed: u64::MAX });
            self.format.counter_overflow()
        })?;
        if next > self.maximum {
            self.record(SinkFailure::Limit { observed: next });
            return Err(io::Error::other(match self.format {
                Format::Odt => "ODT output byte limit exceeded",
                Format::Odp => "ODP output byte limit exceeded",
                Format::Ods => "ODS output byte limit exceeded before sink write",
            }));
        }
        let reservation = self
            .context
            .reserve(Resource::OutputBytes, amount)
            .map_err(|error| self.execution(error))?;
        // A failed write acknowledges no bytes. Dropping the reservation
        // releases its full budget and leaves the accepted prefix unchanged.
        let written = self
            .sink
            .write(bytes)
            .inspect_err(|_| self.record(SinkFailure::Sink))?;
        if self.format == Format::Ods {
            debug_assert!(written <= bytes.len());
        }
        if written == 0 {
            self.record(SinkFailure::Sink);
        }
        let written_u64 = u64::try_from(written).map_err(|_| {
            io::Error::other(match self.format {
                Format::Odt => "sink count exceeds u64",
                Format::Odp => "ODP sink count exceeds u64",
                Format::Ods => "caller sink write count exceeds u64",
            })
        })?;
        if !reservation.commit(written_u64) {
            self.record(SinkFailure::Sink);
            return Err(io::Error::other(match self.format {
                Format::Odt => "output reservation commit failed",
                Format::Odp => "ODP output reservation commit failed",
                Format::Ods => "output reservation commit exceeded its reservation",
            }));
        }
        self.accepted = self.accepted.checked_add(written_u64).ok_or_else(|| {
            // An earlier limit refusal keeps the usage it observed.
            if !matches!(self.failure, Some(SinkFailure::Limit { .. })) {
                self.record(SinkFailure::Limit { observed: u64::MAX });
            }
            self.format.counter_overflow()
        })?;
        Ok(written)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.context
            .check()
            .map_err(|error| self.execution(error))?;
        self.sink
            .flush()
            .inspect_err(|_| self.record(SinkFailure::Sink))
    }
}

impl Format {
    fn counter_overflow(self) -> io::Error {
        io::Error::other(match self {
            Self::Odt => "accepted output counter overflow",
            Self::Odp => "ODP accepted output counter overflow",
            Self::Ods => "accepted output byte counter overflow",
        })
    }
}
