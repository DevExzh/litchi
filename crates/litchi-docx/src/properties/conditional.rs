//! Conditional table style regions (ECMA-376 §17.4, `CT_Cnf`).
use super::{Context, value::on_off};
use quick_xml::events::BytesStart;

pub(super) static FLAGS: [&str; 12] = [
    "firstRow",
    "lastRow",
    "firstColumn",
    "lastColumn",
    "oddVBand",
    "evenVBand",
    "oddHBand",
    "evenHBand",
    "firstRowFirstColumn",
    "firstRowLastColumn",
    "lastRowFirstColumn",
    "lastRowLastColumn",
];

/// Direct conditional formatting regions for a row or cell (`w:cnfStyle`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ConditionalStyle {
    mask: u16,
    inconsistent: bool,
}

impl ConditionalStyle {
    /// Read up to twelve binary digits in schema order, padding on the right with zeros.
    #[must_use]
    pub fn from_bits(bits: &str) -> Option<Self> {
        if !(1..=12).contains(&bits.len()) || !bits.bytes().all(|b| matches!(b, b'0' | b'1')) {
            return None;
        }
        Some(Self {
            mask: u16::from_str_radix(bits, 2).ok()? << (12 - bits.len()),
            inconsistent: false,
        })
    }

    /// The twelve region bits, starting with the first row in the high bit.
    #[must_use]
    pub const fn mask(self) -> u16 {
        self.mask
    }

    pub(super) fn read(
        context: &Context<'_>,
        element: &BytesStart<'_>,
    ) -> crate::Result<Option<Self>> {
        let (mut raw, mut present, mut enabled) = (None, 0, 0);
        context.attributes(element, |name, text| {
            if name == b"val" {
                raw = Self::from_bits(&text).map(Self::mask);
            } else if let Some(i) = FLAGS.iter().position(|s| s.as_bytes() == name)
                && let Some(on) = on_off(&text)
            {
                let bit = 0x800 >> i;
                present |= bit;
                if on {
                    enabled |= bit;
                }
            }
        })?;
        let mask = raw.unwrap_or(enabled);
        Ok(Some(Self {
            mask,
            inconsistent: mask & present != enabled,
        }))
    }
}
