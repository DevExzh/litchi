//! Fixed-width changes to the unique linear value axis of an existing chart.

use super::{Limits, Location, ranges_with, selected_chart};
use crate::chart::wire::{AXIS, BEGIN, END, VALUE_RANGE, u16_at};
use crate::chart::{AxisKind, Scale};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;

/// Explicit bounds and tick intervals for the linear value axis of a chart.
/// An omitted property retains its existing value and automatic flag.
#[derive(Debug, Default, Clone, Copy, PartialEq)]
pub struct ValueAxisChange {
    /// Lower bound.
    pub minimum: Option<f64>,
    /// Upper bound.
    pub maximum: Option<f64>,
    /// Interval between major ticks.
    pub major_unit: Option<f64>,
    /// Interval between minor ticks.
    pub minor_unit: Option<f64>,
}

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "set chart scale",
        "the chart needs one unambiguous linear value axis with a ValueRange record",
    )
}

fn invalid() -> Error {
    Error::refused(
        RefusalKind::InvalidValue,
        "set chart scale",
        "use finite ordered bounds and positive tick intervals with the minor interval no larger than the major interval",
    )
}

fn checked(scale: &Scale, change: ValueAxisChange) -> Result<([f64; 4], u16)> {
    // A logarithmic axis stores exponents of its base.
    let log = scale.flags & 0x20 != 0;
    if log && (change.major_unit.is_some() || change.minor_unit.is_some()) {
        return Err(unsupported());
    }
    let mut fields = [scale.minimum, scale.maximum, scale.major, scale.minor];
    let mut flags = scale.flags;
    for (i, update) in [
        change.minimum,
        change.maximum,
        change.major_unit,
        change.minor_unit,
    ]
    .into_iter()
    .enumerate()
    {
        if let Some(value) = update {
            if (!value.is_normal() && value != 0.0) || (i >= 2 && value <= 0.0) {
                return Err(invalid());
            }
            if log && value <= 0.0 {
                return Err(Error::refused(
                    RefusalKind::InvalidValue,
                    "set chart scale",
                    "a logarithmic axis minimum must be greater than 0",
                ));
            }
            let value = if log { value.log10() } else { value };
            if fields[i] != value {
                fields[i] = value;
            }
            flags &= !(1 << i);
        }
    }
    if (flags & 3 == 0 && fields[0] >= fields[1]) || (flags & 12 == 0 && fields[2] < fields[3]) {
        return Err(invalid());
    }
    Ok((fields, flags))
}

/// The flags in ValueRange ([MS-XLS] 2.4.341) independently select the
/// automatic bounds and tick intervals. Retain the crossing and orientation.
pub(crate) fn scale_replacement(
    stream: &[u8],
    location: &Location,
    change: ValueAxisChange,
) -> Result<(usize, [u8; 42])> {
    let limits = Limits::default();
    let chart = selected_chart(stream, location, limits)?;
    let (at, bytes) = for_chart(&stream[chart.start..chart.end], &chart.entry.chart, change)?;
    Ok((chart.start + at, bytes))
}

pub(super) fn for_chart(
    input: &[u8],
    chart: &crate::chart::model::Chart,
    change: ValueAxisChange,
) -> Result<(usize, [u8; 42])> {
    let mut axes = chart
        .axes
        .iter()
        .filter(|a| a.kind == AxisKind::ValueOrVertical);
    let scale = axes
        .next()
        .and_then(|a| a.scale.as_ref())
        .ok_or_else(unsupported)?;
    if axes.next().is_some() {
        return Err(unsupported());
    }
    let (fields, flags) = checked(scale, change)?;
    let records = ranges_with(input, Limits::default().max_records_per_chart)?;
    let mut start = None;
    let mut depth = 0usize;
    let mut owner = None;
    for (i, r) in records.iter().enumerate() {
        let data = &input[r.body_start..r.body_end];
        match r.kind {
            AXIS if u16_at(data, 0)? == 1 => {
                if records.get(i + 1).is_none_or(|next| next.kind != BEGIN) {
                    return Err(unsupported());
                }
                owner = Some(depth + 1);
            },
            BEGIN => depth += 1,
            END => {
                if owner == Some(depth) {
                    owner = None;
                }
                depth = depth.checked_sub(1).ok_or_else(unsupported)?;
            },
            VALUE_RANGE if owner.is_some() => {
                if owner != Some(depth) || data.len() != 42 || start.is_some() {
                    return Err(unsupported());
                }
                start = Some(r.body_start);
            },
            // Excel keeps the bounds of other bases in an extended chain.
            0x089e if owner == Some(depth) && scale.flags & 0x20 != 0 => return Err(unsupported()),
            _ => {},
        }
    }
    let at = start.ok_or_else(unsupported)?;
    let mut bytes: [u8; 42] = input[at..at + 42].try_into().map_err(|_| unsupported())?;
    for (chunk, value) in bytes[..32].chunks_exact_mut(8).zip(fields) {
        chunk.copy_from_slice(&value.to_le_bytes());
    }
    bytes[40..].copy_from_slice(&flags.to_le_bytes());
    Ok((at, bytes))
}
