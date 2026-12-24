//! Limits a chart edit checks before it reads cells or stages markup.

use litchi_core::FileFormat;

use crate::error::{Error, Result};
use crate::transaction::{Error as TransactionError, LimitKind};
use crate::value::Scalar;

pub(crate) fn staged_limit(observed: usize, maximum: usize, format: FileFormat) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::StagedBytes,
        observed,
        maximum,
    })
    .with_format(format)
}

pub(crate) fn expanded_limit(observed: usize, maximum: usize, format: FileFormat) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    })
    .with_format(format)
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct StageLedger {
    observed: usize,
    pub(crate) maximum: usize,
    pub(crate) format: FileFormat,
}

impl StageLedger {
    pub(crate) const fn new(maximum: usize, format: FileFormat) -> Self {
        Self {
            observed: 0,
            maximum,
            format,
        }
    }

    pub(crate) fn ensure(&self, additional: usize, property: &'static str) -> Result<()> {
        let observed = self.observed.saturating_add(additional);
        if observed > self.maximum {
            return Err(
                staged_limit(observed, self.maximum, self.format).with_property_wire(property)
            );
        }
        Ok(())
    }

    pub(crate) fn add(&mut self, additional: usize, property: &'static str) -> Result<()> {
        self.ensure(additional, property)?;
        self.observed = self.observed.saturating_add(additional);
        Ok(())
    }
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct ExpansionLedger {
    observed: usize,
    pub(crate) maximum: usize,
    pub(crate) format: FileFormat,
}

impl ExpansionLedger {
    pub(crate) const fn new(maximum: usize, format: FileFormat) -> Self {
        Self {
            observed: 0,
            maximum,
            format,
        }
    }

    pub(crate) fn add(&mut self, additional: usize, property: &'static str) -> Result<()> {
        let observed = self.observed.saturating_add(additional);
        if observed > self.maximum {
            return Err(
                expanded_limit(observed, self.maximum, self.format).with_property_wire(property)
            );
        }
        self.observed = observed;
        Ok(())
    }
}

pub(crate) fn scalar_text_bytes(scalar: Option<Scalar<'_>>) -> usize {
    match scalar {
        Some(Scalar::Text(value) | Scalar::Token(value)) => value.len(),
        _ => 0,
    }
}
