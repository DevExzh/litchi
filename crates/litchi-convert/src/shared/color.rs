//! Colour mapping.
//!
//! The OLE2 formats store colours as `COLORREF` values (`0x00BBGGRR`) or as
//! indices into a fixed palette; the OOXML formats store hex RGB or ARGB
//! strings. [`litchi_core::RGBColor`] is the neutral value between them.

use litchi_core::RGBColor;

/// A `COLORREF` (`0x00BBGGRR`) as RGB.
pub(crate) const fn from_colorref(value: u32) -> RGBColor {
    let [red, green, blue, _] = value.to_le_bytes();
    RGBColor::new(red, green, blue)
}

/// RGB as a `COLORREF` (`0x00BBGGRR`).
pub(crate) const fn to_colorref(color: RGBColor) -> u32 {
    u32::from_le_bytes([color.r, color.g, color.b, 0])
}

/// Parses `RRGGBB` or `AARRGGBB`, ignoring the alpha byte.
pub(crate) fn parse_hex(hex: &str) -> Option<RGBColor> {
    let rgb = match hex.len() {
        6 => hex,
        8 => hex.get(2..)?,
        _ => return None,
    };
    let value = u32::from_str_radix(rgb, 16).ok()?;
    let [blue, green, red, _] = value.to_le_bytes();
    Some(RGBColor::new(red, green, blue))
}

/// `RRGGBB`, upper case, as WordprocessingML and DrawingML write it.
pub(crate) fn rgb_hex(color: RGBColor) -> String {
    format!("{:02X}{:02X}{:02X}", color.r, color.g, color.b)
}

/// `FFRRGGBB`, upper case, as SpreadsheetML writes it.
pub(crate) fn argb_hex(color: RGBColor) -> String {
    format!("FF{}", rgb_hex(color))
}

/// The index of the palette entry nearest to `color` by squared RGB
/// distance, and whether it matches exactly. `None` for an empty palette.
pub(crate) fn nearest(color: RGBColor, palette: &[RGBColor]) -> Option<(usize, bool)> {
    let distance = |entry: &RGBColor| {
        let channel = |a: u8, b: u8| u32::from(a.abs_diff(b)).pow(2);
        channel(color.r, entry.r) + channel(color.g, entry.g) + channel(color.b, entry.b)
    };
    palette
        .iter()
        .enumerate()
        .min_by_key(|(_, entry)| distance(entry))
        .map(|(index, entry)| (index, distance(entry) == 0))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn colorref_and_hex_round_trip() {
        let color = RGBColor::new(0x12, 0x34, 0x56);
        assert_eq!(to_colorref(color), 0x0056_3412);
        assert_eq!(from_colorref(0x0056_3412), color);
        assert_eq!(rgb_hex(color), "123456");
        assert_eq!(argb_hex(color), "FF123456");
        assert_eq!(parse_hex("123456"), Some(color));
        assert_eq!(parse_hex("80123456"), Some(color));
        assert_eq!(parse_hex("12345"), None);
    }

    #[test]
    fn nearest_palette_entry() {
        let palette = [RGBColor::new(0, 0, 0), RGBColor::new(255, 0, 0)];
        assert_eq!(
            nearest(RGBColor::new(250, 10, 0), &palette),
            Some((1, false))
        );
        assert_eq!(nearest(RGBColor::new(0, 0, 0), &palette), Some((0, true)));
        assert_eq!(nearest(RGBColor::new(0, 0, 0), &[]), None);
    }
}
