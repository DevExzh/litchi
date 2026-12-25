//! Built-in number formats and the default indexed palette shared by BIFF8,
//! BIFF12 and SpreadsheetML.

use litchi_core::RGBColor;

/// The first id a custom number format may use.
pub const FIRST_CUSTOM: u16 = 164;

/// The code of a built-in number format id ([MS-XLSB] 2.4.648, ECMA-376
/// §18.8.30), in the en-US locale.
pub const fn builtin_code(id: u16) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "\"$\"#,##0_);\\(\"$\"#,##0\\)",
        6 => "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)",
        7 => "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)",
        8 => "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "m/d/yyyy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        37 => "#,##0_);(#,##0)",
        38 => "#,##0_);[Red](#,##0)",
        39 => "#,##0.00_);(#,##0.00)",
        40 => "#,##0.00_);[Red](#,##0.00)",
        41 => "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
        42 => "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
        43 => "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
        44 => "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

/// Whether `id` is a built-in number format id (0..=163) that needs no
/// FORMAT record of its own.
pub const fn is_builtin_id(id: u16) -> bool {
    id < FIRST_CUSTOM
}

/// The 64 entries of the default indexed palette: 0-7 the fixed EGA
/// colours, 8-63 the default BIFF8 palette.
pub static DEFAULT_PALETTE: [(u8, u8, u8); 64] = [
    (0x00, 0x00, 0x00),
    (0xFF, 0xFF, 0xFF),
    (0xFF, 0x00, 0x00),
    (0x00, 0xFF, 0x00),
    (0x00, 0x00, 0xFF),
    (0xFF, 0xFF, 0x00),
    (0xFF, 0x00, 0xFF),
    (0x00, 0xFF, 0xFF),
    (0x00, 0x00, 0x00),
    (0xFF, 0xFF, 0xFF),
    (0xFF, 0x00, 0x00),
    (0x00, 0xFF, 0x00),
    (0x00, 0x00, 0xFF),
    (0xFF, 0xFF, 0x00),
    (0xFF, 0x00, 0xFF),
    (0x00, 0xFF, 0xFF),
    (0x80, 0x00, 0x00),
    (0x00, 0x80, 0x00),
    (0x00, 0x00, 0x80),
    (0x80, 0x80, 0x00),
    (0x80, 0x00, 0x80),
    (0x00, 0x80, 0x80),
    (0xC0, 0xC0, 0xC0),
    (0x80, 0x80, 0x80),
    (0x99, 0x99, 0xFF),
    (0x99, 0x33, 0x66),
    (0xFF, 0xFF, 0xCC),
    (0xCC, 0xFF, 0xFF),
    (0x66, 0x00, 0x66),
    (0xFF, 0x80, 0x80),
    (0x00, 0x66, 0xCC),
    (0xCC, 0xCC, 0xFF),
    (0x00, 0x00, 0x80),
    (0xFF, 0x00, 0xFF),
    (0xFF, 0xFF, 0x00),
    (0x00, 0xFF, 0xFF),
    (0x80, 0x00, 0x80),
    (0x80, 0x00, 0x00),
    (0x00, 0x80, 0x80),
    (0x00, 0x00, 0xFF),
    (0x00, 0xCC, 0xFF),
    (0xCC, 0xFF, 0xFF),
    (0xCC, 0xFF, 0xCC),
    (0xFF, 0xFF, 0x99),
    (0x99, 0xCC, 0xFF),
    (0xFF, 0x99, 0xCC),
    (0xCC, 0x99, 0xFF),
    (0xFF, 0xCC, 0x99),
    (0x33, 0x66, 0xFF),
    (0x33, 0xCC, 0xCC),
    (0x99, 0xCC, 0x00),
    (0xFF, 0xCC, 0x00),
    (0xFF, 0x99, 0x00),
    (0xFF, 0x66, 0x00),
    (0x66, 0x66, 0x99),
    (0x96, 0x96, 0x96),
    (0x00, 0x33, 0x66),
    (0x33, 0x99, 0x66),
    (0x00, 0x33, 0x00),
    (0x33, 0x33, 0x00),
    (0x99, 0x33, 0x00),
    (0x99, 0x33, 0x66),
    (0x33, 0x33, 0x99),
    (0x33, 0x33, 0x33),
];

/// The default palette entry `index` (0..=63) as RGB.
pub fn default_color(index: usize) -> Option<RGBColor> {
    DEFAULT_PALETTE
        .get(index)
        .map(|(red, green, blue)| RGBColor::new(*red, *green, *blue))
}

/// The default Office 2007 theme colours: dk1, lt1, dk2, lt2, accent1-6,
/// hlink, folHlink.
pub static DEFAULT_THEME: [(u8, u8, u8); 12] = [
    (0x00, 0x00, 0x00),
    (0xFF, 0xFF, 0xFF),
    (0x1F, 0x49, 0x7D),
    (0xEE, 0xEC, 0xE1),
    (0x4F, 0x81, 0xBD),
    (0xC0, 0x50, 0x4D),
    (0x9B, 0xBB, 0x59),
    (0x80, 0x64, 0xA2),
    (0x4B, 0xAC, 0xC6),
    (0xF7, 0x96, 0x46),
    (0x00, 0x00, 0xFF),
    (0x80, 0x00, 0x80),
];

/// Applies a SpreadsheetML tint (thousandths, -1000..=1000) to a colour
/// through HLS luminance, as ECMA-376 §18.8.19 describes.
pub fn apply_tint(color: RGBColor, tint: i16) -> RGBColor {
    if tint == 0 {
        return color;
    }
    let tint = f64::from(tint.clamp(-1000, 1000)) / 1000.0;
    let (hue, lightness, saturation) = to_hls(color);
    let lightness = if tint < 0.0 {
        lightness * (1.0 + tint)
    } else {
        lightness * (1.0 - tint) + tint
    };
    from_hls(hue, lightness, saturation)
}

fn to_hls(color: RGBColor) -> (f64, f64, f64) {
    let r = f64::from(color.r) / 255.0;
    let g = f64::from(color.g) / 255.0;
    let b = f64::from(color.b) / 255.0;
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let lightness = (max + min) / 2.0;
    if (max - min).abs() < f64::EPSILON {
        return (0.0, lightness, 0.0);
    }
    let delta = max - min;
    let saturation = if lightness < 0.5 {
        delta / (max + min)
    } else {
        delta / (2.0 - max - min)
    };
    let hue = if (max - r).abs() < f64::EPSILON {
        ((g - b) / delta).rem_euclid(6.0)
    } else if (max - g).abs() < f64::EPSILON {
        (b - r) / delta + 2.0
    } else {
        (r - g) / delta + 4.0
    } / 6.0;
    (hue, lightness, saturation)
}

fn from_hls(hue: f64, lightness: f64, saturation: f64) -> RGBColor {
    let channel = |value: f64| -> u8 {
        let scaled = (value * 255.0).round().clamp(0.0, 255.0);
        // The clamp keeps the value in u8 range.
        #[allow(
            clippy::cast_possible_truncation,
            clippy::cast_sign_loss,
            reason = "clamped to 0..=255 above"
        )]
        let byte = scaled as u8;
        byte
    };
    if saturation == 0.0 {
        let value = channel(lightness);
        return RGBColor::new(value, value, value);
    }
    let q = if lightness < 0.5 {
        lightness * (1.0 + saturation)
    } else {
        lightness + saturation - lightness * saturation
    };
    let p = 2.0 * lightness - q;
    let component = |mut t: f64| {
        t = t.rem_euclid(1.0);
        if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 0.5 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        }
    };
    RGBColor::new(
        channel(component(hue + 1.0 / 3.0)),
        channel(component(hue)),
        channel(component(hue - 1.0 / 3.0)),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn wire_codes_keep_escapes_and_leave_locale_ids_unmapped() {
        assert_eq!(builtin_code(5), Some(r##""$"#,##0_);\("$"#,##0\)"##));
        assert_eq!(builtin_code(59), None);
        assert_eq!(crate::number_format::builtin(59), Some("0"));
    }

    #[test]
    fn builtin_formats_and_tints() {
        assert_eq!(builtin_code(0), Some("General"));
        assert_eq!(builtin_code(49), Some("@"));
        assert_eq!(builtin_code(23), None);
        let white = RGBColor::new(255, 255, 255);
        assert_eq!(apply_tint(white, -500), RGBColor::new(128, 128, 128));
        let black = RGBColor::new(0, 0, 0);
        assert_eq!(apply_tint(black, 500), RGBColor::new(128, 128, 128));
        let blue = RGBColor::new(0x4F, 0x81, 0xBD);
        assert_eq!(apply_tint(blue, 0), blue);
    }
}
