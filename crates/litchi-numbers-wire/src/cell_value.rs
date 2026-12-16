//! Allocation-free semantic projection of one Numbers cell payload.
//!
//! The Numbers package adapters own sidecar lookup and formula rendering. This
//! module only interprets the source-backed BNC or pre-BNC value envelope, so
//! both readers share the same version dispatch, formula precedence, scalar
//! fallback, and comment-reference semantics.

use std::fmt;

use litchi_iwa_common::formula::FiniteF64;

use crate::pre_bnc::PreBncCellView;
use crate::{BncCellView, CachedScalar, Error as WireError, Limits, StoredValue};

/// A source-backed value classification with no sidecar resolution.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ValueSource {
    /// The cell has no value-bearing representation.
    Empty,
    /// A finite native Numbers scalar.
    Number(FiniteF64),
    /// A finite Apple-epoch date scalar.
    Date(FiniteF64),
    /// A native Boolean scalar.
    Boolean(bool),
    /// A finite duration scalar in seconds.
    Duration(FiniteF64),
    /// An interned string-table identifier.
    Text(u32),
    /// An interned rich-text identifier.
    RichText(u32),
    /// A formula-table identifier.
    Formula(u32),
    /// A formula error with its optional error-table identifier.
    Error(Option<u32>),
}

/// A formula's source-backed cached result before sidecar identifiers are
/// resolved by the package owner.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum CachedValueSource {
    Number(FiniteF64),
    Text(u32),
    RichText(u32),
    Boolean(bool),
    Date(FiniteF64),
    Duration(FiniteF64),
    Error(Option<u32>),
}

/// The value and comment reference projected from one cell payload.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CellValueSource {
    /// Source value classification. Sidecar identifiers are unresolved.
    pub value: ValueSource,
    /// Optional comment-table identifier, including identifier zero.
    pub comment_identifier: Option<u32>,
}

/// A typed failure while projecting a Numbers cell payload.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DecodeError {
    /// The caller supplied no cell payload.
    Empty,
    /// The first byte is not a supported pre-BNC or BNC version.
    UnsupportedVersion(u8),
    /// The v5 BNC envelope is malformed.
    Bnc(WireError),
    /// A version 0–4 pre-BNC envelope is malformed.
    PreBnc(WireError),
    /// A numeric BNC cell carried a Boolean, date, or duration scalar cache.
    MismatchedNumericScalar,
    /// The cell type is not represented by the shared source vocabulary.
    UnsupportedCellType(u8),
}

impl fmt::Display for DecodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Empty => formatter.write_str("Numbers cell storage is empty"),
            Self::UnsupportedVersion(version) => {
                write!(
                    formatter,
                    "unsupported Numbers cell storage version {version}"
                )
            },
            Self::Bnc(error) => write!(formatter, "invalid Numbers BNC cell: {error}"),
            Self::PreBnc(error) => write!(formatter, "invalid Numbers pre-BNC cell: {error}"),
            Self::MismatchedNumericScalar => {
                formatter.write_str("Numbers numeric BNC cell has a mismatched scalar encoding")
            },
            Self::UnsupportedCellType(cell_type) => {
                write!(formatter, "unsupported Numbers cell type {cell_type}")
            },
        }
    }
}

impl std::error::Error for DecodeError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Bnc(error) | Self::PreBnc(error) => Some(error),
            Self::Empty
            | Self::UnsupportedVersion(_)
            | Self::MismatchedNumericScalar
            | Self::UnsupportedCellType(_) => None,
        }
    }
}

/// Decode one Numbers cell into a source-backed value classification.
///
/// Valid input does not allocate and does not copy the source bytes. Formula
/// and comment identifiers are intentionally left unresolved for the concrete
/// package adapter. Formula identifiers take precedence over cached scalar
/// values in both storage generations.
pub fn decode_cell_value(source: &[u8], limits: &Limits) -> Result<CellValueSource, DecodeError> {
    limits
        .check_input(source.len())
        .map_err(|error| DecodeError::Bnc(error.into()))?;
    match source.first().copied() {
        None => Err(DecodeError::Empty),
        Some(0..=4) => decode_pre_bnc(source, limits),
        Some(5) => decode_bnc(source, limits),
        Some(version) => Err(DecodeError::UnsupportedVersion(version)),
    }
}

/// The primary format-list key of a modern cell with explicit decimal
/// metadata. Unsupported or conflicting format metadata yields no key.
#[must_use]
pub fn decimal_format_key(source: &[u8], limits: &Limits) -> Option<u32> {
    decimal_view(source, limits)?.format_identifier()
}

/// Exact unsigned digits and power of ten for a formatted numeric cell.
/// The sign is retained by the semantic scalar.
#[derive(Debug, Clone, Copy)]
pub struct FormattedDecimal {
    pub key: u32,
    pub coefficient: u128,
    pub exponent: i32,
}

/// Decode the stored decimal before conversion to binary floating point.
/// A binary-only scalar uses its shortest round-tripping decimal.
#[must_use]
pub fn formatted_decimal(source: &[u8], limits: &Limits) -> Option<FormattedDecimal> {
    let cell = decimal_view(source, limits)?;
    decimal_digits(&cell)
}

fn decimal_digits(cell: &BncCellView<'_>) -> Option<FormattedDecimal> {
    let key = cell.format_identifier()?;
    let bytes = match cell.field(crate::DECIMAL_FLAG) {
        Some(raw) => raw.try_into().ok()?,
        None => {
            let CachedScalar::Number(n) = cell.cached_scalar()? else {
                return None;
            };
            crate::decimal128_le(n.get()).ok()?
        },
    };
    let bits = u128::from_le_bytes(bytes);
    Some(FormattedDecimal {
        key,
        coefficient: bits & ((1u128 << 113) - 1),
        exponent: ((bits >> 113) & 0x3fff) as i32 - crate::DECIMAL128_EXPONENT_BIAS,
    })
}

fn decimal_view<'a>(source: &'a [u8], limits: &Limits) -> Option<BncCellView<'a>> {
    if source.first() != Some(&5)
        || source.get(crate::EXPLICIT_FORMAT_FLAGS_START..crate::EXPLICIT_FORMAT_FLAGS_END)?
            != crate::EXPLICIT_DECIMAL_FORMAT.to_le_bytes()
    {
        return None;
    }
    let cell = BncCellView::parse(source, limits).ok()?;
    if cell.cell_format_kind() == Some(crate::DECIMAL_CELL_FORMAT_KIND)
        && cell.has_only_decimal_format_metadata()
    {
        Some(cell)
    } else {
        None
    }
}

/// Decode the typed cache retained beside a formula, if the cell carries one.
///
/// This accessor keeps the compatibility value projection allocation-free and
/// lets a package owner resolve text and error identifiers through its own
/// sidecar tables.
pub fn formula_cache(
    source: &[u8],
    limits: &Limits,
) -> Result<Option<CachedValueSource>, DecodeError> {
    limits
        .check_input(source.len())
        .map_err(|error| DecodeError::Bnc(error.into()))?;
    match source.first().copied() {
        None => Err(DecodeError::Empty),
        Some(0..=4) => {
            let cell = PreBncCellView::parse(source, limits).map_err(DecodeError::PreBnc)?;
            Ok(cell
                .formula_identifier()
                .and_then(|_| pre_bnc_formula_cache(&cell)))
        },
        Some(5) => {
            let cell = BncCellView::parse(source, limits).map_err(DecodeError::Bnc)?;
            if !matches!(cell.stored_value(), StoredValue::Formula(_)) {
                return Ok(None);
            }
            formula_cache_from_bnc(&cell)
        },
        Some(version) => Err(DecodeError::UnsupportedVersion(version)),
    }
}

/// Decode a cell and its decimal display key from the same validated view.
/// A malformed or over-budget cell fails before any presentation fallback.
pub fn decode_cell_with_decimal(
    source: &[u8],
    limits: &Limits,
) -> Result<(CellValueSource, Option<FormattedDecimal>), DecodeError> {
    if source.first() != Some(&5) {
        return decode_cell_value(source, limits).map(|value| (value, None));
    }
    limits
        .check_input(source.len())
        .map_err(|error| DecodeError::Bnc(error.into()))?;
    let cell = BncCellView::parse(source, limits).map_err(DecodeError::Bnc)?;
    let value = decode_bnc_view(&cell)?;
    let decimal = if source
        .get(crate::EXPLICIT_FORMAT_FLAGS_START..crate::EXPLICIT_FORMAT_FLAGS_END)
        == Some(&crate::EXPLICIT_DECIMAL_FORMAT.to_le_bytes()[..])
        && cell.cell_format_kind() == Some(crate::DECIMAL_CELL_FORMAT_KIND)
        && cell.has_only_decimal_format_metadata()
    {
        decimal_digits(&cell)
    } else {
        None
    };
    Ok((value, decimal))
}

fn decode_bnc(source: &[u8], limits: &Limits) -> Result<CellValueSource, DecodeError> {
    let cell = BncCellView::parse(source, limits).map_err(DecodeError::Bnc)?;
    decode_bnc_view(&cell)
}

fn decode_bnc_view(cell: &BncCellView<'_>) -> Result<CellValueSource, DecodeError> {
    let comment_identifier = cell.comment_identifier();
    let stored_value = cell.stored_value();
    if let StoredValue::Formula(identifier) = stored_value {
        return Ok(CellValueSource {
            value: ValueSource::Formula(identifier),
            comment_identifier,
        });
    }

    let value = match stored_value {
        StoredValue::Empty => ValueSource::Empty,
        StoredValue::Number => decode_bnc_number(cell.cached_scalar())?,
        StoredValue::Text(identifier) => ValueSource::Text(identifier),
        StoredValue::RichText(identifier) => ValueSource::RichText(identifier),
        StoredValue::Date => ValueSource::Date(decode_bnc_date(cell.cached_scalar())?),
        StoredValue::Boolean => ValueSource::Boolean(decode_bnc_boolean(cell.cached_scalar())),
        StoredValue::Duration => ValueSource::Duration(decode_bnc_duration(cell.cached_scalar())?),
        StoredValue::Error => ValueSource::Error(cell.formula_error_identifier()),
        StoredValue::Formula(identifier) => ValueSource::Formula(identifier),
        StoredValue::Unsupported(cell_type) => {
            return Err(DecodeError::UnsupportedCellType(cell_type));
        },
    };
    Ok(CellValueSource {
        value,
        comment_identifier,
    })
}

fn decode_bnc_number(cached_scalar: Option<CachedScalar>) -> Result<ValueSource, DecodeError> {
    match cached_scalar {
        Some(CachedScalar::Number(value)) => Ok(ValueSource::Number(value)),
        Some(CachedScalar::Boolean(_) | CachedScalar::Date(_) | CachedScalar::Duration(_)) => {
            Err(DecodeError::MismatchedNumericScalar)
        },
        Some(CachedScalar::Unsupported(_)) | None => Ok(ValueSource::Number(zero_scalar()?)),
    }
}

fn decode_bnc_date(cached_scalar: Option<CachedScalar>) -> Result<FiniteF64, DecodeError> {
    match cached_scalar {
        Some(CachedScalar::Date(value)) => Ok(value),
        Some(
            CachedScalar::Number(_)
            | CachedScalar::Boolean(_)
            | CachedScalar::Duration(_)
            | CachedScalar::Unsupported(_),
        )
        | None => zero_scalar(),
    }
}

fn decode_bnc_boolean(cached_scalar: Option<CachedScalar>) -> bool {
    matches!(cached_scalar, Some(CachedScalar::Boolean(true)))
}

fn decode_bnc_duration(cached_scalar: Option<CachedScalar>) -> Result<FiniteF64, DecodeError> {
    match cached_scalar {
        Some(CachedScalar::Duration(value)) => Ok(value),
        Some(
            CachedScalar::Number(_)
            | CachedScalar::Boolean(_)
            | CachedScalar::Date(_)
            | CachedScalar::Unsupported(_),
        )
        | None => zero_scalar(),
    }
}

fn decode_pre_bnc(source: &[u8], limits: &Limits) -> Result<CellValueSource, DecodeError> {
    let cell = PreBncCellView::parse(source, limits).map_err(DecodeError::PreBnc)?;
    let comment_identifier = cell.comment_identifier();
    if let Some(identifier) = cell.formula_identifier() {
        return Ok(CellValueSource {
            value: ValueSource::Formula(identifier),
            comment_identifier,
        });
    }

    let value = match cell.cell_type() {
        0 => ValueSource::Empty,
        2 => ValueSource::Number(cell.number().unwrap_or(zero_scalar()?)),
        3 => cell
            .string_identifier()
            .map_or(ValueSource::Empty, ValueSource::Text),
        5 => ValueSource::Date(cell.date().unwrap_or(zero_scalar()?)),
        6 => ValueSource::Boolean(cell.number().is_some_and(|value| value.get() != 0.0)),
        7 => ValueSource::Duration(cell.number().unwrap_or(zero_scalar()?)),
        8 => ValueSource::Error(cell.formula_error_identifier()),
        9 => cell
            .rich_text_identifier()
            .map_or(ValueSource::Empty, ValueSource::RichText),
        cell_type => return Err(DecodeError::UnsupportedCellType(cell_type)),
    };
    Ok(CellValueSource {
        value,
        comment_identifier,
    })
}

fn formula_cache_from_bnc(
    cell: &BncCellView<'_>,
) -> Result<Option<CachedValueSource>, DecodeError> {
    if let Some(cache) = cell.cached_scalar() {
        let cache = match cache {
            CachedScalar::Number(value) => CachedValueSource::Number(value),
            CachedScalar::Boolean(value) => CachedValueSource::Boolean(value),
            CachedScalar::Date(value) => CachedValueSource::Date(value),
            CachedScalar::Duration(value) => CachedValueSource::Duration(value),
            // Text cells carry a string-list key instead of an inline scalar.
            CachedScalar::Unsupported(crate::CELL_TYPE_TEXT) => {
                return Ok(cell.formula_text_key().map(CachedValueSource::Text));
            },
            CachedScalar::Unsupported(crate::CELL_TYPE_RICH_TEXT_OR_NUMBER) => {
                return Ok(cell.rich_text_identifier().map(CachedValueSource::RichText));
            },
            CachedScalar::Unsupported(_) => return Ok(None),
        };
        return Ok(Some(cache));
    }
    Ok(cell
        .formula_text_key()
        .map(CachedValueSource::Text)
        .or_else(|| cell.rich_text_identifier().map(CachedValueSource::RichText))
        .or_else(|| {
            cell.formula_error_identifier()
                .map(|identifier| CachedValueSource::Error(Some(identifier)))
        }))
}

fn pre_bnc_formula_cache(cell: &PreBncCellView<'_>) -> Option<CachedValueSource> {
    match cell.cell_type() {
        2 => cell.number().map(CachedValueSource::Number),
        3 => cell.string_identifier().map(CachedValueSource::Text),
        5 => cell.date().map(CachedValueSource::Date),
        6 => cell
            .number()
            .map(|value| CachedValueSource::Boolean(value.get() != 0.0)),
        7 => cell.number().map(CachedValueSource::Duration),
        9 => cell.rich_text_identifier().map(CachedValueSource::RichText),
        8 => Some(CachedValueSource::Error(cell.formula_error_identifier())),
        _ => cell
            .number()
            .map(CachedValueSource::Number)
            .or_else(|| cell.date().map(CachedValueSource::Date))
            .or_else(|| cell.string_identifier().map(CachedValueSource::Text))
            .or_else(|| cell.rich_text_identifier().map(CachedValueSource::RichText))
            .or_else(|| {
                cell.formula_error_identifier()
                    .map(|id| CachedValueSource::Error(Some(id)))
            }),
    }
}

fn zero_scalar() -> Result<FiniteF64, DecodeError> {
    FiniteF64::new(0.0).map_err(|_| DecodeError::MismatchedNumericScalar)
}
