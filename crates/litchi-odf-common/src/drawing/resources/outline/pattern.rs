//! ODF dashes have one gap and up to two consecutive runs of equal dashes.
use std::fmt::Write;

/// A rectangular dash pattern in percentages of stroke width or fixed inches.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Pattern {
    // PowerPoint saves absolute lengths to five decimal places in inches.
    inches: bool,
    lengths: [u32; 2],
    counts: [u16; 2],
    gap: u32,
}

impl Pattern {
    fn checked(self) -> Option<Self> {
        // Bound expansion of a shared resource in node and batch projections.
        (self.gap > 0 && self.counts[0] > 0 && self.counts[0].checked_add(self.counts[1])? <= 32)
            .then_some(self)
    }

    pub(super) fn measure(text: &str, inches: bool) -> Option<u32> {
        let raw = text.strip_suffix(if inches { "in" } else { "%" })?;
        Self::scaled(raw.parse().ok()?, inches)
    }

    pub(super) fn scaled(value: f64, inches: bool) -> Option<u32> {
        let n = value * if inches { 100_000. } else { 1. };
        let rounded = n.round() as u32;
        // Allow only floating-point conversion noise at the final decimal.
        (n >= 0. && (n - f64::from(rounded)).abs() < 1e-6 && (inches || rounded <= 65535))
            .then_some(rounded)
    }

    fn length(self, n: u32) -> String {
        if self.inches {
            format!("{}in", f64::from(n) / 100_000.)
        } else {
            format!("{n}%")
        }
    }

    pub(super) fn from_odf(numbers: [Option<u32>; 5], inches: bool) -> Option<Self> {
        let [first, second, long, short, gap] = numbers;
        let counts = [
            u16::try_from(first?).ok()?,
            u16::try_from(second.unwrap_or_default()).ok()?,
        ];
        Self {
            inches,
            counts,
            lengths: [long?, if counts[1] == 0 { 0 } else { short? }],
            gap: gap?,
        }
        .checked()
    }

    /// Read comma-separated dash and gap pairs in a single unit.
    pub fn parse(text: &str) -> Option<Self> {
        let inches = text.trim_end().ends_with("in");
        let mut parts = text.split(',').map(|s| Self::measure(s.trim(), inches));
        let mut pattern = Self {
            inches,
            lengths: [parts.next()??, 0],
            counts: [1, 0],
            gap: parts.next()??,
        };
        let mut run = 0;
        while let Some(length) = parts.next() {
            let length = length?;
            if parts.next()?? != pattern.gap {
                return None;
            }
            if pattern.lengths[run] != length {
                if run == 1 {
                    return None;
                }
                run = 1;
                pattern.lengths[run] = length;
            }
            pattern.counts[run] = pattern.counts[run].checked_add(1)?;
        }
        pattern.checked()
    }

    // Carry the definition through the ordinary graphic-property splice.
    // Decode only our canonical numeric names when collecting resources.
    pub(super) fn name(self) -> String {
        let [a, b] = self.counts;
        let [x, y] = self.lengths;
        let unit = if self.inches { "In" } else { "" };
        format!("LitchiPattern{unit}_{a}_{x}_{b}_{y}_{}", self.gap)
    }

    pub(super) fn from_name(name: &str) -> Option<Self> {
        let fields = name.strip_prefix("LitchiPattern")?;
        let (unit, fields) = fields.split_once('_')?;
        let mut fields = fields.split('_').map(|s| s.parse::<u32>().ok());
        let [a, x, b, y, gap] = std::array::from_fn(|_| fields.next().flatten());
        let pattern = Self {
            inches: unit == "In",
            counts: [u16::try_from(a?).ok()?, u16::try_from(b?).ok()?],
            lengths: [x?, y?],
            gap: gap?,
        }
        .checked()?;
        (pattern.name() == name).then_some(pattern)
    }

    pub(super) fn write(self, name: &str, out: &mut String) {
        let [a, b] = self.counts;
        let [x, y] = self.lengths;
        let _ = write!(
            out,
            r#"<draw:stroke-dash xmlns:draw="{}" draw:name="{name}" draw:style="rect" draw:dots1="{a}" draw:dots1-length="{}""#,
            super::DRAWNS,
            self.length(x)
        );
        if b != 0 {
            let _ = write!(
                out,
                r#" draw:dots2="{b}" draw:dots2-length="{}""#,
                self.length(y)
            );
        }
        let _ = write!(out, r#" draw:distance="{}"/>"#, self.length(self.gap));
    }
}

impl std::fmt::Display for Pattern {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let mut sep = "";
        let gap = self.length(self.gap);
        for (length, count) in self.lengths.into_iter().zip(self.counts) {
            let dash = self.length(length);
            for _ in 0..count {
                write!(f, "{sep}{dash},{gap}")?;
                sep = ",";
            }
        }
        Ok(())
    }
}
