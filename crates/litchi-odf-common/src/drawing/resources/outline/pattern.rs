//! Relative ODF dashes have one gap and up to two consecutive runs of equal dashes.
use std::fmt::Write;

/// A rectangular dash pattern measured in whole percentages of stroke width.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Pattern {
    lengths: [u16; 2],
    counts: [u16; 2],
    gap: u16,
}

impl Pattern {
    fn checked(self) -> Option<Self> {
        // Bound expansion of a shared resource in node and batch projections.
        (self.gap > 0 && self.counts[0] > 0 && self.counts[0].checked_add(self.counts[1])? <= 32)
            .then_some(self)
    }

    pub(super) fn from_odf(values: [Option<f64>; 5]) -> Option<Self> {
        let integer = |n: f64| (n == f64::from(n as u16)).then_some(n as u16);
        let [first, second, long, short, gap] = values;
        let counts = [integer(first?)?, integer(second.unwrap_or_default())?];
        Self {
            counts,
            lengths: [
                integer(long?)?,
                if counts[1] == 0 { 0 } else { integer(short?)? },
            ],
            gap: integer(gap?)?,
        }
        .checked()
    }

    /// Read comma-separated pairs of dash and gap percentages.
    pub fn parse(text: &str) -> Option<Self> {
        let mut parts = text
            .split(',')
            .map(|s| s.trim().strip_suffix('%')?.parse::<u16>().ok());
        let mut pattern = Self {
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
        format!("LitchiPattern_{a}_{x}_{b}_{y}_{}", self.gap)
    }

    pub(super) fn from_name(name: &str) -> Option<Self> {
        let mut fields = name
            .strip_prefix("LitchiPattern_")?
            .split('_')
            .map(|s| s.parse().ok());
        let [a, x, b, y, gap] = std::array::from_fn(|_| fields.next().flatten());
        let pattern = Self {
            counts: [a?, b?],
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
            r#"<draw:stroke-dash xmlns:draw="{}" draw:name="{name}" draw:style="rect" draw:dots1="{a}" draw:dots1-length="{x}%""#,
            super::DRAWNS
        );
        if b != 0 {
            let _ = write!(out, r#" draw:dots2="{b}" draw:dots2-length="{y}%""#);
        }
        let _ = write!(out, r#" draw:distance="{}%"/>"#, self.gap);
    }
}

impl std::fmt::Display for Pattern {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let mut sep = "";
        for (length, count) in self.lengths.into_iter().zip(self.counts) {
            for _ in 0..count {
                write!(f, "{sep}{length}%,{}%", self.gap)?;
                sep = ",";
            }
        }
        Ok(())
    }
}
