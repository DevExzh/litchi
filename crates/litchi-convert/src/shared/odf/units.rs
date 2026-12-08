//! `OpenDocument` lengths and the integer units of the family models.
//!
//! An ODF length is a decimal number followed by a unit: `cm`, `mm`, `in`
//! (or `inch`), `pt`, `pc` or `px` (ODF 1.3 part 3, 18.3.18 `length`, and
//! XSL-FO 5.9.13; a CSS pixel is 1/96 inch). Every one of these units is an
//! integral number of EMUs, the DrawingML unit of the slide model, so a
//! parsed length is held exactly in EMUs scaled by a power of ten, and
//! converted to EMUs, twips, half-points or points with one rounding at
//! the end, reported through [`Rounded`].
//!
//! Lengths written back out use `cm` or `pt` with up to six decimals, fine
//! enough that parsing the text and rounding to the source unit gives the
//! source value back.

use super::super::units::{EMU_PER_INCH, EMU_PER_POINT, EMU_PER_TWIP, Rounded};

/// EMUs per centimetre.
const EMU_PER_CM: i64 = 360_000;
/// EMUs per millimetre.
const EMU_PER_MM: i64 = 36_000;
/// EMUs per pica (twelve points).
const EMU_PER_PICA: i64 = 152_400;
/// EMUs per CSS pixel (1/96 inch).
const EMU_PER_PIXEL: i64 = 9_525;
/// EMUs per half-point.
const EMU_PER_HALF_POINT: i64 = 6_350;
/// The most fraction digits a parsed length keeps; further digits are
/// rounded away (they are far below one EMU for every unit).
const MAX_FRACTION_DIGITS: usize = 9;

/// A unit of an `OpenDocument` length.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Unit {
    Centimetre,
    Millimetre,
    Inch,
    Point,
    Pica,
    Pixel,
}

impl Unit {
    const fn emu(self) -> i64 {
        match self {
            Self::Centimetre => EMU_PER_CM,
            Self::Millimetre => EMU_PER_MM,
            Self::Inch => EMU_PER_INCH,
            Self::Point => EMU_PER_POINT,
            Self::Pica => EMU_PER_PICA,
            Self::Pixel => EMU_PER_PIXEL,
        }
    }

    fn parse(text: &str) -> Option<Self> {
        Some(match text.to_ascii_lowercase().as_str() {
            "cm" => Self::Centimetre,
            "mm" => Self::Millimetre,
            "in" | "inch" => Self::Inch,
            "pt" => Self::Point,
            "pc" => Self::Pica,
            "px" => Self::Pixel,
            _ => return None,
        })
    }
}

/// A parsed length, exactly: `scaled_emu / 10^scale` EMUs.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Length {
    scaled_emu: i128,
    scale: u32,
    unit: Unit,
}

impl Length {
    /// The unit the length was written in.
    pub(crate) const fn unit(self) -> Unit {
        self.unit
    }

    /// The length in units of `per_unit` EMUs, rounded half away from zero.
    fn convert(self, per_unit: i64) -> Option<Rounded> {
        let denominator = 10_i128
            .checked_pow(self.scale)?
            .checked_mul(i128::from(per_unit))?;
        let quotient = self.scaled_emu / denominator;
        let remainder = self.scaled_emu % denominator;
        let away = remainder.unsigned_abs() * 2 >= denominator.unsigned_abs();
        let quotient = match (away, self.scaled_emu < 0) {
            (true, false) => quotient + 1,
            (true, true) => quotient - 1,
            (false, _) => quotient,
        };
        Some(Rounded {
            value: i64::try_from(quotient).ok()?,
            rounded: remainder != 0,
        })
    }

    /// The length in EMUs; `None` when it does not fit an `i64`.
    pub(crate) fn emu(self) -> Option<Rounded> {
        self.convert(1)
    }

    /// The length in twips (twentieths of a point).
    pub(crate) fn twips(self) -> Option<Rounded> {
        self.convert(EMU_PER_TWIP)
    }

    /// The length in half-points.
    pub(crate) fn half_points(self) -> Option<Rounded> {
        self.convert(EMU_PER_HALF_POINT)
    }

    /// The length in points.
    pub(crate) fn points(self) -> Option<Rounded> {
        self.convert(EMU_PER_POINT)
    }
}

/// Parses an `OpenDocument` length such as `2.5cm`, `-0.25in` or `12pt`.
///
/// Leading and trailing whitespace is ignored; the unit is matched without
/// regard to case. `None` for a number without a unit, an unknown unit, an
/// exponent, or a value whose EMU count does not fit 96 bits.
pub(crate) fn parse_length(text: &str) -> Option<Length> {
    let text = text.trim();
    let split = text
        .find(|character: char| character.is_ascii_alphabetic())
        .filter(|&index| index > 0)?;
    let (number, unit) = text.split_at(split);
    let unit = Unit::parse(unit)?;
    let (negative, digits) = match number.as_bytes().first()? {
        b'-' => (true, &number[1..]),
        b'+' => (false, &number[1..]),
        _ => (false, number),
    };
    let (whole, fraction) = digits.split_once('.').unwrap_or((digits, ""));
    if whole.is_empty() && fraction.is_empty() {
        return None;
    }
    if !whole
        .bytes()
        .chain(fraction.bytes())
        .all(|byte| byte.is_ascii_digit())
    {
        return None;
    }
    let mut mantissa: i128 = 0;
    for byte in whole.bytes() {
        mantissa = mantissa
            .checked_mul(10)?
            .checked_add(i128::from(byte - b'0'))?;
    }
    let mut scale = 0;
    let mut kept = fraction.bytes();
    for byte in kept.by_ref().take(MAX_FRACTION_DIGITS) {
        mantissa = mantissa
            .checked_mul(10)?
            .checked_add(i128::from(byte - b'0'))?;
        scale += 1;
    }
    // Digits beyond the kept ones round the last kept digit.
    if kept.next().is_some_and(|byte| byte >= b'5') {
        mantissa = mantissa.checked_add(1)?;
    }
    if mantissa > 1_i128 << 96 {
        return None;
    }
    let scaled_emu = mantissa.checked_mul(i128::from(unit.emu()))?;
    Some(Length {
        scaled_emu: if negative { -scaled_emu } else { scaled_emu },
        scale,
        unit,
    })
}

/// `numerator / denominator` written as a decimal with at most six
/// fraction digits (rounded half away from zero, trailing zeros dropped),
/// followed by `unit`.
fn decimal(numerator: i64, denominator: i64, unit: &str) -> String {
    const DIGITS: i128 = 1_000_000;
    let scaled = i128::from(numerator) * DIGITS;
    let denominator = i128::from(denominator);
    let mut micro = scaled / denominator;
    if (scaled % denominator).unsigned_abs() * 2 >= denominator.unsigned_abs() {
        micro += if scaled < 0 { -1 } else { 1 };
    }
    let sign = if micro < 0 { "-" } else { "" };
    let micro = micro.unsigned_abs();
    let whole = micro / DIGITS.unsigned_abs();
    let fraction = micro % DIGITS.unsigned_abs();
    if fraction == 0 {
        return format!("{sign}{whole}{unit}");
    }
    let fraction = format!("{fraction:06}");
    format!("{sign}{whole}.{}{unit}", fraction.trim_end_matches('0'))
}

/// EMUs as centimetres, such as `2.54cm`.
pub(crate) fn emu_to_cm(emu: i64) -> String {
    decimal(emu, EMU_PER_CM, "cm")
}

/// Twips as centimetres, such as `2.54cm` for 1440 twips.
pub(crate) fn twips_to_cm(twips: i64) -> String {
    decimal(twips.saturating_mul(EMU_PER_TWIP), EMU_PER_CM, "cm")
}

/// Twips as points, such as `12.05pt`; exact.
pub(crate) fn twips_to_pt(twips: i64) -> String {
    decimal(twips, 20, "pt")
}

/// Half-points as points, such as `10.5pt`; exact.
pub(crate) fn half_points_to_pt(half_points: i64) -> String {
    decimal(half_points, 2, "pt")
}

#[cfg(test)]
mod tests {
    use super::*;

    fn exact(value: i64) -> Option<Rounded> {
        Some(Rounded {
            value,
            rounded: false,
        })
    }

    fn rounded(value: i64) -> Option<Rounded> {
        Some(Rounded {
            value,
            rounded: true,
        })
    }

    #[test]
    fn every_unit_parses_to_its_emu_count() {
        for (text, emu) in [
            ("1cm", 360_000),
            ("10mm", 360_000),
            ("1in", 914_400),
            ("1inch", 914_400),
            ("72pt", 914_400),
            ("6pc", 914_400),
            ("96px", 914_400),
            ("2.54CM", 914_400),
            (" 0.5in ", 457_200),
            ("+3pt", 38_100),
            (".5pt", 6_350),
            ("5.pt", 63_500),
        ] {
            assert_eq!(
                parse_length(text).and_then(Length::emu),
                exact(emu),
                "{text}"
            );
        }
    }

    #[test]
    fn negative_lengths_keep_their_sign_and_round_away_from_zero() {
        let length = parse_length("-0.25in").unwrap();
        assert_eq!(length.emu(), exact(-228_600));
        assert_eq!(length.twips(), exact(-360));
        // -0.0001cm is -36 EMUs: -0.0567 twips rounds to zero, inexactly.
        assert_eq!(parse_length("-0.0001cm").unwrap().twips(), rounded(0));
        // -0.03cm is -10800 EMUs = -17.007 twips.
        assert_eq!(parse_length("-0.03cm").unwrap().twips(), rounded(-17));
        // -0.025pt is half a twip and rounds away from zero.
        assert_eq!(parse_length("-0.025pt").unwrap().twips(), rounded(-1));
    }

    #[test]
    fn conversions_report_rounding() {
        let length = parse_length("1cm").unwrap();
        assert_eq!(length.unit(), Unit::Centimetre);
        // 360000 / 635 = 566.93 twips.
        assert_eq!(length.twips(), rounded(567));
        assert_eq!(length.points(), rounded(28));
        assert_eq!(length.half_points(), rounded(57));
        let length = parse_length("10.5pt").unwrap();
        assert_eq!(length.half_points(), exact(21));
        assert_eq!(length.twips(), exact(210));
        assert_eq!(length.points(), rounded(11));
        // A fraction beyond nine digits is rounded, not dropped.
        assert_eq!(parse_length("0.0000000006in").unwrap().emu(), rounded(0));
        assert_eq!(
            parse_length("1.0000000004in").unwrap().emu(),
            exact(914_400)
        );
    }

    #[test]
    fn malformed_lengths_are_refused() {
        for text in [
            "",
            "cm",
            "1",
            "1 cm",
            "1e3cm",
            "1.2.3cm",
            "--1cm",
            "1em",
            "1%",
            "-cm",
            ".cm",
            "99999999999999999999999999999999999cm",
        ] {
            assert_eq!(parse_length(text), None, "{text}");
        }
    }

    #[test]
    fn written_lengths_parse_back_to_the_same_unit_value() {
        assert_eq!(emu_to_cm(914_400), "2.54cm");
        assert_eq!(emu_to_cm(0), "0cm");
        assert_eq!(emu_to_cm(-360_000), "-1cm");
        assert_eq!(twips_to_cm(1440), "2.54cm");
        assert_eq!(twips_to_pt(241), "12.05pt");
        assert_eq!(twips_to_pt(-10), "-0.5pt");
        assert_eq!(half_points_to_pt(21), "10.5pt");
        for emu in [
            1,
            7,
            35,
            36,
            12_345,
            914_399,
            -1,
            -9_525,
            i64::from(i32::MAX),
        ] {
            let text = emu_to_cm(emu);
            assert_eq!(
                parse_length(&text).unwrap().emu().unwrap().value,
                emu,
                "{text}"
            );
        }
        for twips in [1, 3, 7, 1439, -11, 32_767] {
            let text = twips_to_cm(twips);
            let back = parse_length(&text).unwrap().twips().unwrap().value;
            assert_eq!(back, twips, "{text}");
            let text = twips_to_pt(twips);
            assert_eq!(parse_length(&text).unwrap().twips(), exact(twips), "{text}");
        }
    }
}
