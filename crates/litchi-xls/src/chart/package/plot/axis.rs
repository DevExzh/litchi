//! Tick marks, labels, crossings and visibility of one chart axis.
use super::draft::Draft;
use super::read::{body, byte, join, split};
use super::{Range, Result, refusal};
use crate::chart::wire::{
    AXIS, AXIS_LINE, BEGIN, CAT_SER_RANGE, END, LINE_FORMAT, TICK, VALUE_RANGE, f64_at, u16_at,
    u32_at,
};
use litchi_core::edit::RefusalKind;
use litchi_core::mso_crc32;

const AXC_EXT: u16 = 0x1062;
const CAT_LAB: u16 = 0x0856;
const NUMBER_FORMAT: u16 = 0x104e;
const FONT: u16 = 0x1026;
const TEXT_STREAM: u16 = 0x08a5;
const TEXT_MORE: u16 = 0x087f;
const TOKENS: u16 = 0x089e;
/// The extended token for the interval of the labels.
const LABEL_SKIP: u16 = 0x51;
/// The extended tokens of a logarithmic scale.
const LOG_BASE: u16 = 0;
const MAXIMUM: u16 = 0x55;
const MINIMUM: u16 = 0x56;
/// Excel's "choose the angle" value of `a:bodyPr@rot`.
const AUTOMATIC: i32 = -60_000_000;

/// Where the other axis of the group meets an axis.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum AxisCrossing {
    /// At zero or the closest value in range.
    Automatic,
    /// At the largest value or the last category.
    Maximum,
    /// At a value, or at a category counted from one.
    At(f64),
}

/// Changes to one axis of an existing chart.
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub enum AxisChange {
    /// Show the axis with its line, ticks and labels. Hiding it removes the
    /// line, because Excel shows every axis that has one.
    Visible(bool),
    /// Major tick marks: none (0), inside (1), outside (2) or across (3).
    MajorTick(u8),
    /// Minor tick marks, with the same values.
    MinorTick(u8),
    /// Labels: none (0), at the low end (1), high end (2) or next to the axis (3).
    Labels(u8),
    /// Where the other axis meets this one.
    Crossing(AxisCrossing),
    /// Whether the value axis meets a category axis between two categories.
    Between(bool),
    /// Clockwise label angle in whole degrees from -90 to 90.
    Rotation(i8),
    /// Distance between labels and axis, from 0 to 1000 percent.
    LabelOffset(u16),
    /// Number of categories from one label to the next.
    LabelInterval(u16),
    /// Base 10 logarithmic (true) or linear scale.
    Logarithmic(bool),
    /// Explicit lower and upper bounds of a value axis. An omitted bound stays.
    Bounds([Option<f64>; 2]),
    /// Identifier of a workbook number format.
    NumberFormat(u16),
}

/// The settings of one axis, in the order of [`crate::builder::Chart::axes`].
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct AxisSettings {
    /// Whether Excel draws the axis.
    pub visible: bool,
    /// Major marks, minor marks and label position, valued as in [`AxisChange`].
    pub ticks: Option<[u8; 3]>,
    /// Where the other axis meets this one.
    pub crossing: Option<AxisCrossing>,
    /// Whether the value axis meets this category axis between categories.
    pub between: Option<bool>,
    /// Clockwise angle of the labels in degrees, unless Excel chooses it.
    pub rotation: Option<f64>,
    /// Distance between the labels and the axis in percent.
    pub label_offset: Option<u16>,
    /// Categories from one label to the next, unless Excel chooses it.
    pub label_interval: Option<u16>,
    /// Lower and upper bounds of a value axis, unless Excel chooses them. The
    /// bounds of a logarithmic axis are values, not exponents.
    pub bounds: [Option<f64>; 2],
    /// Base of a logarithmic scale.
    pub log_base: Option<f64>,
    /// Workbook number format, unless the labels follow the source cells.
    pub number_format: Option<u16>,
}

#[cold]
#[inline(never)]
fn unsupported() -> crate::Error {
    refusal("the axis has no editable BIFF record for this setting")
}

/// The records directly inside the collection that starts with `records[0]`.
#[inline(never)]
pub(super) fn children(records: &[Range]) -> Vec<&Range> {
    let mut depth = 0;
    let mut found = Vec::with_capacity(24);
    for r in records.iter().skip(1) {
        match r.kind {
            BEGIN => depth += 1,
            END if depth <= 1 => break,
            END => depth -= 1,
            _ if depth == 1 => found.push(r),
            _ if depth == 0 => break,
            _ => (),
        }
    }
    found
}

fn starts(records: &[Range]) -> impl Iterator<Item = usize> + '_ {
    (0..records.len()).filter(|&i| records[i].kind == AXIS)
}

pub(super) struct Axis<'a> {
    input: &'a [u8],
    /// The series axis of a 3-D chart, which has no text stream.
    series: bool,
    pub(super) records: Vec<&'a Range>,
}

impl<'a> Axis<'a> {
    #[inline(never)]
    pub(super) fn new(input: &'a [u8], records: &'a [Range], index: usize) -> Option<Self> {
        Some(Self::at(input, &records[starts(records).nth(index)?..]))
    }

    #[inline(never)]
    fn at(input: &'a [u8], records: &'a [Range]) -> Self {
        Self {
            input,
            series: records
                .first()
                .is_some_and(|r| body(input, r).first() == Some(&2)),
            records: children(records),
        }
    }

    #[inline(never)]
    fn find(&self, kind: u16) -> Option<&'a Range> {
        self.records.iter().copied().find(|r| r.kind == kind)
    }

    /// The payload of a record with this length; 0 accepts any Tick record.
    #[inline(never)]
    fn sized(&self, kind: u16, len: usize) -> Result<usize> {
        let r = self.find(kind).ok_or_else(unsupported)?;
        let size = r.end - r.body_start;
        (size == len || (len == 0 && size >= 26))
            .then_some(r.body_start)
            .ok_or_else(unsupported)
    }

    #[inline(never)]
    fn data(&self, kind: u16, len: usize) -> Option<&'a [u8]> {
        let r = self.find(kind)?;
        body(self.input, r).get(..len)
    }

    /// The LineFormat after the AxisLine with this identifier.
    #[inline(never)]
    pub(super) fn line(&self, id: u16) -> Option<(&'a Range, &'a Range)> {
        let owner = self.records.iter().position(|r| {
            r.kind == AXIS_LINE && u16_at(self.input, r.body_start).ok() == Some(id)
        })?;
        let format = self.records.get(owner + 1)?;
        (format.kind == LINE_FORMAT && format.end - format.body_start == 12)
            .then_some((self.records[owner], *format))
    }

    #[inline(never)]
    fn date(&self) -> bool {
        self.data(AXC_EXT, 18).is_some_and(|v| v[16] & 0x10 != 0)
    }

    /// The chain record, position and bytes of one of Excel's extended values.
    #[inline(never)]
    fn token(&self, tag: u16) -> Option<(&'a Range, usize, &'a [u8])> {
        self.records
            .iter()
            .copied()
            .filter(|r| r.kind == TOKENS)
            .find_map(|r| {
                let data = body(self.input, r);
                let end = 16 + u32_at(data, 12).ok()? as usize;
                let mut at = 20;
                while at + 4 <= end.min(data.len()) {
                    let size = match data[at] {
                        1 => 4,
                        2 | 6 => 6,
                        4 => 8,
                        3 => 16,
                        _ => return None,
                    };
                    if u16_at(data, at + 2).ok()? == tag {
                        return Some((r, r.body_start + at, data.get(at..at + size)?));
                    }
                    at += size;
                }
                None
            })
    }

    /// The number in one of Excel's extended values.
    fn double(&self, tag: u16) -> Option<f64> {
        let (_, _, v) = self.token(tag).filter(|(_, _, v)| v.len() == 16)?;
        f64_at(v, 8).ok()
    }

    /// The label text stream, when it is stored in a single record.
    #[inline(never)]
    fn stream(&self) -> Option<(&'a Range, &'a str)> {
        let r = self.find(TEXT_STREAM)?;
        let data = body(self.input, r).get(20..)?;
        (!self.records.iter().any(|r| r.kind == TEXT_MORE))
            .then(|| std::str::from_utf8(data).ok())?
            .map(|text| (r, text))
    }

    fn rotation(&self) -> Option<f64> {
        if self.find(TEXT_STREAM).is_some() {
            let (r, text) = self.stream()?;
            if !text.is_empty() {
                let angle: i32 = angle(text)?[1].parse().ok()?;
                return (angle != AUTOMATIC).then(|| f64::from(angle) / 60_000.0);
            }
            // An empty stream is automatic, unless its checksum is outdated.
            let tick = self.data(TICK, 30)?;
            if u32_at(body(self.input, r), 12).ok()? != 0 && tick[28] == 0 {
                return None;
            }
        }
        let tick = self.data(TICK, 26)?;
        if tick[24] & 0x20 != 0 {
            return None;
        }
        Some(match (tick.len(), self.data(TICK, 30)) {
            (_, Some(tick)) => match u16_at(tick, 28).ok()? {
                0 if self.series => return None,
                0 => 0.0,
                n @ 1..=90 => -f64::from(n),
                n @ 91..=180 => f64::from(n) - 90.0,
                _ => return None,
            },
            _ => match tick[24] >> 2 & 7 {
                0 => 0.0,
                2 => -90.0,
                3 => 90.0,
                _ => return None,
            },
        })
    }

    fn crossing(&self) -> Option<AxisCrossing> {
        use AxisCrossing::{At, Automatic, Maximum};
        if let Some(v) = self.data(VALUE_RANGE, 42) {
            let flags = v[40];
            return Some(if flags & 0x80 != 0 {
                Maximum
            } else if flags & 0x10 != 0 {
                Automatic
            } else {
                let at = f64_at(v, 32).ok()?;
                let at = if flags & 0x20 != 0 { power(at) } else { at };
                return at.is_finite().then_some(At(at));
            });
        }
        let range = self.data(CAT_SER_RANGE, 8)?;
        let at = u16_at(range, 0).ok()?;
        let extra = self.data(AXC_EXT, 18);
        Some(if range[6] & 2 != 0 {
            Maximum
        } else if extra.map_or(at <= 1, |v| v[16] & 0x40 != 0) {
            Automatic
        } else if let Some(v) = extra.filter(|v| v[16] & 0x10 != 0) {
            At(f64::from(u16_at(v, 14).ok()?))
        } else {
            At(f64::from(at))
        })
    }

    /// The explicit bounds and the logarithmic base.
    fn scale(&self) -> Option<([Option<f64>; 2], Option<f64>)> {
        let range = self.data(VALUE_RANGE, 42)?;
        let stored = [0, 1].map(|i| {
            let set = range[40] >> i & 1 == 0;
            set.then(|| f64_at(range, i * 8).ok())?
        });
        if range[40] & 0x20 == 0 {
            return Some((stored, None));
        }
        let real = [MINIMUM, MAXIMUM].map(|tag| self.double(tag).unwrap_or(f64::NAN));
        // Excel ignores a chain that does not fit every stored exponent.
        let fits = |i: usize| stored[i].is_none_or(|n| ceiling(real[i]) == n);
        let valid = fits(0) && fits(1);
        let bounds = [0, 1].map(|i| {
            let n = stored[i]?;
            let n = if valid { real[i] } else { power(n) };
            (n > 0.0 && n.is_finite()).then_some(n)
        });
        let base = self.double(LOG_BASE).filter(|_| valid);
        Some((bounds, Some(base.unwrap_or(10.0))))
    }

    #[inline(never)]
    fn settings(&self) -> AxisSettings {
        let labels = self.data(CAT_LAB, 12);
        let format = self.data(NUMBER_FORMAT, 2);
        let interval = self
            .data(CAT_SER_RANGE, 8)
            .and_then(|v| u16_at(v, 2).ok())
            .filter(|&n| {
                (n > 1 || labels.is_some()) && labels.is_none_or(|v| v[8] & 1 == 0) && !self.date()
            })
            .filter(|&n| {
                // Excel chooses the interval while its token repeats the value.
                let token = self.token(LABEL_SKIP);
                token.is_none_or(|(_, _, v)| u16_at(v, 4).ok() != Some(n))
            });
        let (bounds, log_base) = self.scale().unwrap_or_default();
        AxisSettings {
            visible: self.line(0).is_none_or(|(_, r)| {
                let data = body(self.input, r);
                byte(data, 8) & 4 != 0 || byte(data, 4) != 5
            }),
            ticks: self.data(TICK, 26).map(|v| [v[0], v[1], v[2]]),
            crossing: self.crossing(),
            between: self.data(CAT_SER_RANGE, 8).map(|v| v[6] & 1 != 0),
            rotation: self.rotation(),
            label_offset: labels.and_then(|v| u16_at(v, 4).ok()),
            label_interval: interval,
            bounds,
            log_base,
            number_format: format.and_then(|v| u16_at(v, 0).ok()),
        }
    }
}

/// The text up to the `rot` attribute of the text body properties, its value
/// and the text after it.
#[inline(never)]
fn angle(text: &str) -> Option<[&str; 3]> {
    let tag = text.split('<').find(|tag| tag.starts_with("a:bodyPr"))?;
    let (tag, _) = tag.split_once('>')?;
    let value = tag.split(' ').find_map(|v| v.strip_prefix("rot=\""))?;
    let (value, _) = value.split_once('"')?;
    let at = value.as_ptr().addr() - text.as_ptr().addr();
    Some([text.get(..at)?, value, text.get(at + value.len()..)?])
}

pub(in crate::chart) fn read(input: &[u8], records: &[Range]) -> Vec<AxisSettings> {
    starts(records)
        .map(|at| Axis::at(input, &records[at..]).settings())
        .collect()
}

#[inline(never)]
fn rotate(axis: &Axis<'_>, draft: &mut Draft<'_>, degrees: i8) -> Result<()> {
    let tick = axis.sized(TICK, 30)?;
    // [MS-XLS] Tick.trot counts down from the horizontal up to 90 and
    // clockwise angles from 91.
    let old = byte(axis.input, tick + 28);
    let new = if degrees > 0 {
        90 + degrees as u8
    } else {
        degrees.unsigned_abs()
    };
    let turned = match new {
        90 => 2 << 2,
        180 => 3 << 2,
        _ => 0,
    };
    draft.put(tick + 24, &[(byte(axis.input, tick + 24) & !0x3c) | turned]);
    draft.put(tick + 28, &[new, 0]);
    if axis.find(TEXT_STREAM).is_none() {
        return Ok(());
    }
    let (r, text) = axis.stream().ok_or_else(unsupported)?;
    let value = (i32::from(degrees) * 60_000).to_string();
    let text = match angle(text) {
        _ if text.is_empty() => String::new(),
        Some([head, _, tail]) => join(&[head, &value, tail]),
        None => {
            let (head, tail) = split(text, "<a:bodyPr").ok_or_else(unsupported)?;
            join(&[head, "<a:bodyPr rot=\"", &value, "\"", tail])
        },
    };
    // The text checksum covers the angle, followed by two alignment
    // words and the reading order. CRC is linear.
    let mut delta = [0; 10];
    delta[0] = old ^ new;
    let crc = u32_at(body(axis.input, r), 12)? ^ mso_crc32::compute(&delta);
    draft.stream(r, 12, crc, &text);
    Ok(())
}

#[inline(never)]
fn cross(axis: &Axis<'_>, draft: &mut Draft<'_>, to: AxisCrossing) -> Result<()> {
    use AxisCrossing::{At, Automatic, Maximum};
    if let Ok(at) = axis.sized(VALUE_RANGE, 42) {
        let flags = byte(axis.input, at + 40);
        let log = flags & 0x20 != 0;
        let (value, flags) = match to {
            Maximum => {
                draft.put(at + 40, &[flags | 0x80]);
                return Ok(());
            },
            Automatic => (0.0, flags | 0x10),
            At(n) if !storable(n) => return Err(refusal("cross an axis at a finite number")),
            At(n) if log && n < 0.0 => {
                return Err(refusal(
                    "a logarithmic axis can only be crossed at a positive value",
                ));
            },
            At(n) => (if log { crossed(n)? } else { n }, flags & !0x10),
        };
        // Excel refuses to open files with a negative zero.
        draft.put(at + 32, &(value + 0.0).to_le_bytes());
        draft.put(at + 40, &[flags & !0x80]);
        return Ok(());
    }
    let at = axis.sized(CAT_SER_RANGE, 8)?;
    let number = match to {
        Maximum => {
            draft.flag(at + 6, 2, true);
            return Ok(());
        },
        Automatic => 1,
        At(_) if axis.date() => {
            return Err(refusal(
                "a date axis in an XLS chart is crossed automatically or at its end",
            ));
        },
        At(n) if (1.0..=31_999.0).contains(&n) && n.fract() == 0.0 => n as u16,
        At(_) => {
            return Err(refusal(
                "a category axis is crossed at a category number from 1 to 31999",
            ));
        },
    };
    draft.put(at, &number.to_le_bytes());
    draft.flag(at + 6, 2, false);
    if let Ok(at) = axis.sized(AXC_EXT, 18) {
        draft.flag(at + 16, 0x40, to == Automatic);
    }
    Ok(())
}

/// Switch between a linear scale and one with base 10.
#[inline(never)]
fn logarithmic(
    axis: &Axis<'_>,
    draft: &mut Draft<'_>,
    old: &AxisSettings,
    base: Option<f64>,
) -> Result<()> {
    let at = axis
        .sized(VALUE_RANGE, 42)
        .map_err(|_| refusal("a logarithmic scale requires a value axis"))?;
    if byte(axis.input, at + 40) & 12 != 12 {
        return Err(refusal(
            "use automatic major and minor units when changing between a linear and a logarithmic scale",
        ));
    }
    let flags = scale(axis, draft, base, old.bounds, true)?;
    match old.crossing {
        Some(AxisCrossing::At(n)) => {
            let n = if base.is_some() { crossed(n)? } else { n };
            draft.put(at + 32, &(n + 0.0).to_le_bytes());
        },
        Some(AxisCrossing::Automatic | AxisCrossing::Maximum) => (),
        None => {
            draft.put(at + 32, &[0; 8]);
            draft.put(at + 40, &[flags | 0x10]);
        },
    }
    Ok(())
}

/// Whether Excel reads this number from a chart.
fn storable(n: f64) -> bool {
    n == 0.0 || n.is_normal()
}

/// Store the base and the explicit bounds of a scale. A new kind of scale
/// clears the automatic values, which are in the unit of the old one.
/// Returns the new flags.
#[inline(never)]
fn scale(
    axis: &Axis<'_>,
    draft: &mut Draft<'_>,
    base: Option<f64>,
    bounds: [Option<f64>; 2],
    switched: bool,
) -> Result<u8> {
    let at = axis.sized(VALUE_RANGE, 42)?;
    let mut flags = byte(axis.input, at + 40) & !0x20;
    for i in 0..5 {
        // The crossing also has no value of its own at the end of the axis.
        let unused = flags >> i & 1 != 0 || i == 4 && flags & 0x80 != 0;
        if unused && (switched || !f64_at(axis.input, at + i * 8)?.is_finite()) {
            draft.put(at + i * 8, &[0; 8]);
        }
    }
    let mut chain = vec![0; 20];
    let mut push = |tag: u16, n: f64| {
        chain.extend_from_slice(&[3, 0, tag as u8, 0, 0, 0, 0, 0]);
        chain.extend_from_slice(&n.to_le_bytes());
    };
    let mut extended = base.is_some_and(|n| n != 10.0);
    for (i, tag) in [(1, MAXIMUM), (0, MINIMUM)] {
        let Some(mut n) = bounds[i] else {
            // A stored bound without a usable value becomes automatic.
            if flags >> i & 1 == 0 {
                draft.put(at + i * 8, &[0; 8]);
                flags |= 1 << i;
            }
            continue;
        };
        if base.is_some() {
            if n <= 0.0 {
                return Err(refusal(if i == 0 {
                    "a logarithmic axis minimum must be greater than 0"
                } else {
                    "a logarithmic axis maximum must be greater than 0"
                }));
            }
            // Excel drops the fraction of an exponent and takes other bounds
            // from its extended chain, which then holds every explicit bound.
            push(tag, n);
            extended |= exponent(n).is_err();
            n = ceiling(n);
        }
        // Excel refuses to open files with a negative zero.
        draft.put(at + i * 8, &(n + 0.0).to_le_bytes());
        flags &= !(1 << i);
    }
    if let Some(n) = base {
        flags |= 0x20;
        if n != 10.0 {
            push(LOG_BASE, n);
        }
    }
    draft.put(at + 40, &[flags]);
    let mut records = axis.records.iter();
    let old = records.find(|r| r.kind == TOKENS && byte(axis.input, r.body_start + 18) == 1);
    if !extended {
        if let Some(r) = old {
            draft.replace(r.start, r.end, &[]);
        }
        return Ok(flags);
    }
    let (start, end) = match old {
        Some(r) => (r.start, r.end),
        None => {
            let mut records = axis.records.iter();
            let block = records.rfind(|r| r.kind == 0x0853).ok_or_else(|| {
                refusal(
                    "this chart stores the bounds of a logarithmic axis only as powers of ten, such as 1 or 1000",
                )
            })?;
            (block.start, block.start)
        },
    };
    chain[..2].copy_from_slice(&TOKENS.to_le_bytes());
    let size = chain.len() as u8 - 16;
    chain[12] = size;
    chain[18] = 1;
    chain.extend_from_slice(&[0; 4]);
    draft.records(start, end, &[(TOKENS, &chain)]);
    Ok(flags)
}

/// Ten to a stored exponent, exact for whole exponents.
fn power(n: f64) -> f64 {
    if n.fract() == 0.0 && n.abs() < 400.0 {
        // Multiplication is inexact from 10^23 on.
        format!("1e{n}").parse().unwrap_or(f64::NAN)
    } else {
        10_f64.powf(n)
    }
}

/// The exponent of a bound, rounded up as Excel stores it, without a
/// negative zero.
fn ceiling(n: f64) -> f64 {
    exponent(n).unwrap_or_else(|_| n.log10().ceil()) + 0.0
}

/// The exponent of a crossing. Excel stores this number for zero and negative
/// crossings, and crosses the axis at its lower end.
fn crossed(n: f64) -> Result<f64> {
    if n <= 0.0 {
        Ok(f64::from(i32::MIN))
    } else {
        exponent(n)
    }
}

/// The whole exponent of a power of ten.
#[inline(never)]
fn exponent(n: f64) -> Result<f64> {
    let whole = n.log10().round();
    let exact = n > 0.0 && n.is_finite() && power(whole) == n;
    exact.then_some(whole).ok_or_else(|| {
        refusal("Excel crosses a logarithmic axis only at a power of ten, such as 0.1 or 100")
    })
}

pub(super) fn patch(
    draft: &mut Draft<'_>,
    records: &[Range],
    palette: &crate::Palette,
    index: usize,
    change: AxisChange,
) -> Result<()> {
    use AxisChange::*;
    let axis = Axis::new(draft.input, records, index).ok_or_else(unsupported)?;
    let old = axis.settings();
    match change {
        Visible(on) if old.visible == on => (),
        Visible(on) => match axis.line(0) {
            Some((_, r)) if on => {
                draft.flag(r.body_start + 8, 4, true);
                // Excel shows labels only with a font. Use that of another axis.
                let mut fonts = records.iter().skip_while(|r| r.kind != AXIS);
                if let (None, Some(tick), Some(font)) = (
                    axis.find(FONT),
                    axis.find(TICK),
                    fonts.find(|r| r.kind == FONT),
                ) {
                    let font = body(draft.input, font);
                    draft.records(tick.end, tick.end, &[(FONT, font)]);
                }
            },
            // Excel hides an axis that has neither the flag nor a line.
            Some((_, line)) => {
                let old = super::line::Existing {
                    line,
                    shape: super::line::stream(draft.input, &axis.records, 0)?,
                    area: &[],
                };
                super::line::restyle(draft, palette, old, None, 0)?;
            },
            None => {
                let mut owners = axis.records.iter().rev();
                let owner = owners
                    .find(|r| matches!(r.kind, NUMBER_FORMAT | TICK | FONT))
                    .ok_or_else(unsupported)?;
                let line = super::line::classic(palette, None, 0, false)?;
                super::line::insert(draft, owner.end, AXIS_LINE, 0, &line);
            },
        },
        MajorTick(n @ 0..=3) => draft.put(axis.sized(TICK, 0)?, &[n]),
        MinorTick(n @ 0..=3) => draft.put(axis.sized(TICK, 0)? + 1, &[n]),
        Labels(n @ 0..=3) => draft.put(axis.sized(TICK, 0)? + 2, &[n]),
        Crossing(v) if old.crossing == Some(v) => (),
        Crossing(to) => return cross(&axis, draft, to),
        Between(on) => draft.flag(axis.sized(CAT_SER_RANGE, 8)? + 6, 1, on),
        Rotation(n) if old.rotation == Some(f64::from(n)) => (),
        Rotation(n @ -90..=90) => return rotate(&axis, draft, n),
        LabelOffset(n @ 0..=1000) => draft.put(axis.sized(CAT_LAB, 12)? + 4, &n.to_le_bytes()),
        LabelInterval(n) if old.label_interval == Some(n) => (),
        LabelInterval(_) if axis.date() => {
            return Err(refusal("a date axis has no label interval in categories"));
        },
        LabelInterval(n @ 1..=31_999) => {
            draft.put(axis.sized(CAT_SER_RANGE, 8)? + 2, &n.to_le_bytes());
            if let Ok(at) = axis.sized(CAT_LAB, 12) {
                draft.flag(at + 8, 1, false);
            }
            if let Some((chain, at, _)) = axis.token(LABEL_SKIP) {
                let data = body(draft.input, chain);
                let size = u32_at(data, 12)?;
                if size <= 12 {
                    draft.replace(chain.start, chain.end, &[]);
                } else {
                    draft.put(chain.start + 2, &(data.len() as u16 - 8).to_le_bytes());
                    draft.put(chain.body_start + 12, &(size - 8).to_le_bytes());
                    draft.replace(at, at + 8, &[]);
                }
            }
        },
        Logarithmic(on) if old.log_base == on.then_some(10.0) => (),
        Logarithmic(on) => return logarithmic(&axis, draft, &old, on.then_some(10.0)),
        Bounds([min, max]) => {
            let bounds = [min.or(old.bounds[0]), max.or(old.bounds[1])];
            if bounds == old.bounds {
                return Ok(());
            }
            if matches!(bounds, [Some(a), Some(b)] if a >= b)
                || bounds.iter().flatten().any(|&n| !storable(n))
            {
                return Err(crate::Error::refused(
                    RefusalKind::InvalidValue,
                    "set chart plot",
                    "use finite bounds with a minimum below the maximum",
                ));
            }
            return scale(&axis, draft, old.log_base, bounds, false).map(drop);
        },
        NumberFormat(id) => match axis.sized(NUMBER_FORMAT, 2) {
            Ok(at) => draft.put(at, &id.to_le_bytes()),
            Err(_) => {
                let at = axis.find(TICK).ok_or_else(unsupported)?.start;
                draft.records(at, at, &[(NUMBER_FORMAT, &id.to_le_bytes())]);
            },
        },
        _ => return Err(refusal("the axis setting is out of range")),
    }
    Ok(())
}
