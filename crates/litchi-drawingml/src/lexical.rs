//! Lexical values of attributes used in DrawingML formatting.
//!
//! XML references are decoded before applying the attribute type's whitespace
//! facet. Strings such as names, typefaces and bullet characters retain spaces.

use std::borrow::Cow;

use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, attributes::Attribute};

use crate::{Error, Result};

#[derive(Clone, Copy, PartialEq)]
enum Domain {
    String,
    Token,
    Integer,
    Boolean,
    Color,
    Percentage,
    Coordinate,
}

fn domain(element: &[u8], name: &[u8]) -> Domain {
    match (element, name) {
        (b"srgbClr", b"val") | (b"sysClr", b"lastClr") => Domain::Color,
        (b"spcPts", b"val") | (b"cNvPr", b"id") | (b"ph", b"idx") => Domain::Integer,
        (
            b"spcPct" | b"alpha" | b"alphaMod" | b"alphaOff" | b"shade" | b"tint" | b"lumMod"
            | b"lumOff" | b"satMod" | b"satOff" | b"sat" | b"lum" | b"hueMod" | b"red" | b"redMod"
            | b"redOff" | b"green" | b"greenMod" | b"greenOff" | b"blue" | b"blueMod" | b"blueOff",
            b"val",
        )
        | (b"gs", b"pos")
        | (b"srcRect" | b"fillRect" | b"tileRect", b"l" | b"t" | b"r" | b"b")
        | (
            _,
            b"fontScale" | b"lnSpcReduction" | b"baseline" | b"bright" | b"contrast" | b"amt"
            | b"lim",
        ) => Domain::Percentage,
        (b"off" | b"chOff", b"x" | b"y")
        | (b"gridCol", b"w")
        | (b"tr", b"h")
        | (_, b"lIns" | b"rIns" | b"bIns" | b"tIns")
        | (b"tcPr", b"marL" | b"marR" | b"marT" | b"marB") => Domain::Coordinate,
        (
            _,
            b"w" | b"cx" | b"cy" | b"rot" | b"spc" | b"sz" | b"kern" | b"numCol" | b"lvl" | b"marL"
            | b"marR" | b"indent" | b"gridSpan" | b"rowSpan" | b"startAt",
        ) => Domain::Integer,
        (
            _,
            b"flipH" | b"flipV" | b"rtl" | b"b" | b"i" | b"hMerge" | b"vMerge" | b"bandRow"
            | b"bandCol" | b"firstRow" | b"lastRow" | b"firstCol" | b"lastCol",
        ) => Domain::Boolean,
        (b"schemeClr" | b"sysClr" | b"prstClr" | b"prstDash", b"val")
        | (
            _,
            b"anchor" | b"wrap" | b"vert" | b"algn" | b"cap" | b"cmpd" | b"cstate" | b"prst" | b"u"
            | b"strike",
        )
        | (b"buAutoNum" | b"headEnd" | b"tailEnd" | b"pt" | b"cxn", b"type") => Domain::Token,
        _ => Domain::String,
    }
}

/// Encode a validated attribute value for insertion inside either XML quote
/// delimiter. Character references retain tabs and line endings on readback.
pub fn escape_attribute(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    for ch in value.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '\'' => out.push_str("&apos;"),
            '"' => out.push_str("&quot;"),
            '\t' => out.push_str("&#9;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            _ => out.push(ch),
        }
    }
    out
}

/// Strip surrounding XML Schema whitespace from a scalar lexical form.
pub fn scalar(value: &str) -> &str {
    value.trim_matches([' ', '\t', '\n', '\r'])
}

/// Read an XML Schema integer and narrow it only after resolving its sign.
/// This admits negative zero for unsigned types and rejects negative values.
///
/// # Errors
/// Returns an error for a malformed integer or a value outside the destination type.
pub fn integer<T: TryFrom<i128>>(value: &str) -> Result<T> {
    scalar(value)
        .parse::<i128>()
        .ok()
        .and_then(|n| T::try_from(n).ok())
        .ok_or_else(|| Error::Invalid("invalid or out-of-range XML integer".into()))
}

/// Read a floating point XML number. Callers decide whether non-finite
/// values are allowed by the owning element.
///
/// # Errors
/// Returns an error if the value is not a number.
pub fn number(value: &str) -> Result<f64> {
    scalar(value)
        .parse()
        .map_err(|_| Error::Invalid("invalid XML number".into()))
}

/// Chart scale, gap and overlap use whole percentages in both dialects.
/// A plain chart value of 125 has the same meaning as `125%`.
pub(crate) fn chart_percentage<T: TryFrom<i128>>(value: &str) -> Result<T> {
    let value = scalar(value);
    let Some(decimal) = value.strip_suffix('%') else {
        return integer(value);
    };
    let (_, _, fraction) =
        decimal_parts(decimal).ok_or_else(|| Error::Invalid("invalid chart percentage".into()))?;
    if fraction.bytes().any(|d| d != b'0') {
        return Err(Error::Invalid("chart percentage must be integral".into()));
    }
    let n = percentage(value)? / 1000;
    T::try_from(i128::from(n)).map_err(|_| Error::Invalid("chart percentage out of range".into()))
}

/// Parse either XML Schema spelling of each boolean value.
pub fn boolean(value: &str) -> Option<bool> {
    match scalar(value) {
        "true" | "1" => Some(true),
        "false" | "0" => Some(false),
        _ => None,
    }
}

/// Read a flag from a vocabulary that also accepts `on` and `off`.
pub fn on_off(value: &str) -> Option<bool> {
    match scalar(value) {
        "on" => Some(true),
        "off" => Some(false),
        _ => boolean(value),
    }
}

/// Parse a signed DrawingML percentage in thousandths of one percent.
///
/// # Errors
/// Returns an error for an invalid or out-of-range lexical form.
pub fn percentage(value: &str) -> Result<i32> {
    percentage_in(value, i32::MIN, i32::MAX)
}

/// Read an XML percentage within inclusive bounds expressed in thousandths.
/// Check the exact decimal against the bounds before rounding to the nearest
/// thousandth. A bare XML integer already uses thousandths of a percent.
///
/// # Errors
/// Returns an error if the value is malformed or outside the specified range.
pub fn percentage_in(value: &str, min: i32, max: i32) -> Result<i32> {
    let invalid = || Error::Invalid("invalid or out-of-range DrawingML percentage".into());
    let value = scalar(value);
    let Some(decimal) = value.strip_suffix('%') else {
        let n = integer::<i32>(value)?;
        return (min..=max).contains(&n).then_some(n).ok_or_else(invalid);
    };
    // Office also writes whitespace between the amount and the percent sign.
    let (negative, whole, fraction) = decimal_parts(scalar(decimal)).ok_or_else(invalid)?;
    let mut magnitude = if whole.is_empty() {
        0
    } else {
        integer::<i64>(whole)?
    };
    let mut digits = fraction.bytes().map(|b| i64::from(b - b'0'));
    for _ in 0..3 {
        magnitude = magnitude
            .checked_mul(10)
            .and_then(|n| n.checked_add(digits.next().unwrap_or(0)))
            .ok_or_else(invalid)?;
    }
    let sign = if negative { -1 } else { 1 };
    let truncated = i32::try_from(sign * magnitude).map_err(|_| invalid())?;
    let next = digits.next().unwrap_or(0);
    let remainder = next != 0 || digits.any(|n| n != 0);
    if !(min..=max).contains(&truncated)
        || (remainder && ((negative && truncated == min) || (!negative && truncated == max)))
    {
        return Err(invalid());
    }
    Ok(truncated + if next >= 5 { sign as i32 } else { 0 })
}

/// Older text producers can leave a decimal point and percent sign
/// without any digits. Treat that as an absent optional measure. It is
/// neither an explicit zero nor a reason to discard the surrounding run.
pub(crate) fn text_percentage(value: &str, min: i32, max: i32) -> Result<Option<i32>> {
    if let Some(amount) = scalar(value).strip_suffix('%') {
        let amount = scalar(amount);
        if amount.strip_prefix(['+', '-']).unwrap_or(amount) == "." {
            return Ok(None);
        }
    }
    percentage_in(value, min, max).map(Some)
}

/// Read a percentage in percent units, retaining fractional precision.
pub fn percent_value(value: &str) -> Option<f64> {
    let v = scalar(value);
    let n = match v.strip_suffix('%') {
        Some(decimal) => {
            let decimal = scalar(decimal);
            decimal_parts(decimal)?;
            decimal.parse::<f64>().ok()?
        },
        None => f64::from(integer::<i32>(v).ok()?) / 1000.0,
    };
    n.is_finite().then_some(n)
}

/// Read a percentage in percent units. Bounds are in thousandths and apply
/// to the exact source decimal, before any floating point rounding.
pub fn percent_value_in(value: &str, min: i32, max: i32) -> Option<f64> {
    percentage_in(value, min, max).ok()?;
    percent_value(value)
}

/// Decode a gradient stop as a fraction of the full gradient. Legacy
/// producers also use floating-point numbers in thousandths of a percent.
/// A nonnumeric token has no position.
///
/// # Errors
/// Returns an error for a numeric position outside the full gradient.
pub fn gradient_position(value: &str) -> Result<Option<f64>> {
    let value = scalar(value);
    let outside = || Error::Invalid("gradient stop outside the gradient domain".into());
    if let Some(decimal) = value.strip_suffix('%') {
        if decimal_parts(scalar(decimal)).is_none() {
            return Ok(None);
        }
        return percent_value_in(value, 0, 100_000)
            .map(|n| Some(n / 100.0))
            .ok_or_else(outside);
    }
    let Ok(n) = number(value) else {
        return Ok(None);
    };
    if !(0.0..=100_000.0).contains(&n) {
        return Err(outside());
    }
    Ok(Some(n / 100_000.0))
}

/// Validate an XML Schema decimal without a floating-point conversion.
pub(crate) fn is_decimal(value: &str) -> bool {
    decimal_parts(scalar(value)).is_some()
}

fn decimal_parts(decimal: &str) -> Option<(bool, &str, &str)> {
    let digits = decimal.strip_prefix(['+', '-']).unwrap_or(decimal);
    let (whole, fraction) = digits.split_once('.').unwrap_or((digits, ""));
    if (whole.is_empty() && fraction.is_empty())
        || !whole
            .bytes()
            .chain(fraction.bytes())
            .all(|c| c.is_ascii_digit())
    {
        return None;
    }
    Some((decimal.starts_with('-'), whole, fraction))
}

fn normalize<'a>(element: &[u8], name: &[u8], value: Cow<'a, str>) -> Cow<'a, str> {
    let kind = domain(element, name);
    if kind == Domain::String {
        return value;
    }
    let trimmed = scalar(&value);
    if kind == Domain::Token && (trimmed.contains("  ") || trimmed.contains(['\t', '\r', '\n'])) {
        return Cow::Owned(
            trimmed
                .split([' ', '\t', '\r', '\n'])
                .filter(|word| !word.is_empty())
                .collect::<Vec<_>>()
                .join(" "),
        );
    }
    if trimmed.len() == value.len() {
        return value;
    }
    match value {
        Cow::Borrowed(s) => Cow::Borrowed(scalar(s)),
        Cow::Owned(s) => Cow::Owned(scalar(&s).to_owned()),
    }
}

/// Decode a string attribute, including XML references and line endings.
/// Identifiers such as relationship IDs must retain their string value.
///
/// # Errors
/// Returns an error for malformed character data or references.
pub fn string<'a>(attr: &Attribute<'a>, decoder: Decoder) -> Result<Cow<'a, str>> {
    attr.decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, decoder)
        .map_err(|_| Error::Xml("malformed drawing attribute".into()))
}

/// Decode the value span of an already located UTF-8 XML attribute.
/// The span excludes the quotes and is retained separately by splice editors.
///
/// # Errors
/// Returns an error for malformed UTF-8 or references.
pub fn spanned_string(value: &[u8]) -> Result<Cow<'_, str>> {
    let attr = Attribute::from((b"".as_slice(), value));
    attr.normalized_value(quick_xml::XmlVersion::Explicit1_0)
        .map_err(|_| Error::Xml("malformed drawing attribute".into()))
}

/// Decode an attribute being visited by a bounded XML reader.
///
/// # Errors
/// Returns an error for malformed character data or references.
pub fn decode<'a>(element: &[u8], attr: &Attribute<'a>, decoder: Decoder) -> Result<Cow<'a, str>> {
    let value = string(attr, decoder)?;
    Ok(normalize(element, attr.key.as_ref(), value))
}

/// Look up a checked, unqualified attribute and decode its lexical value.
///
/// # Errors
/// Returns an error for malformed attributes or references.
pub fn attribute(
    tag: &BytesStart<'_>,
    name: &[u8],
    decoder: Decoder,
) -> std::result::Result<Option<String>, litchi_ooxml_common::XmlError> {
    let value = litchi_ooxml_common::xml::unqualified_attribute_value(tag, name, decoder)?;
    Ok(value.map(|v| normalize(tag.local_name().as_ref(), name, Cow::Owned(v)).into_owned()))
}

/// Read a numeric attribute for a generic drawing tree. Coordinates resolve
/// to EMUs and percentages to thousandths of one percent.
///
/// # Errors
/// Returns an error for malformed or out-of-range values.
pub fn numeric_attribute(element: &[u8], name: &[u8], value: &str) -> Result<i64> {
    match domain(element, name) {
        Domain::Percentage => percentage(value).map(i64::from),
        Domain::Coordinate => crate::coordinate::Coordinate::parse_emu(value)
            .map_err(|_| Error::Invalid("invalid drawing coordinate".into())),
        _ => integer(value),
    }
}

/// Compare two already XML-decoded values in the owning attribute's domain.
pub fn equivalent(element: &[u8], name: &[u8], left: &str, right: &str) -> bool {
    if left == right {
        return true;
    }
    if name == b"val"
        && matches!(
            element,
            b"gapWidth" | b"overlap" | b"lblOffset" | b"depthPercent" | b"hPercent" | b"thickness"
        )
    {
        return chart_percentage::<i32>(left)
            .ok()
            .zip(chart_percentage::<i32>(right).ok())
            .is_some_and(|(a, b)| a == b);
    }
    let kind = domain(element, name);
    if kind == Domain::String {
        return false;
    }
    let (left, right) = (scalar(left), scalar(right));
    if left == right {
        return true;
    }
    match kind {
        Domain::Integer => integer::<i128>(left)
            .ok()
            .zip(integer::<i128>(right).ok())
            .is_some_and(|(a, b)| a == b),
        Domain::Boolean => boolean(left)
            .zip(boolean(right))
            .is_some_and(|(a, b)| a == b),
        Domain::Color => crate::color::Rgb::parse(left)
            .ok()
            .zip(crate::color::Rgb::parse(right).ok())
            .is_some_and(|(a, b)| a == b),
        Domain::Percentage => percentage(left)
            .ok()
            .zip(percentage(right).ok())
            .is_some_and(|(a, b)| a == b),
        Domain::Coordinate => crate::coordinate::Coordinate::parse_emu(left)
            .ok()
            .zip(crate::coordinate::Coordinate::parse_emu(right).ok())
            .is_some_and(|(a, b)| a == b),
        Domain::Token => {
            normalize(element, name, Cow::Borrowed(left))
                == normalize(element, name, Cow::Borrowed(right))
        },
        Domain::String => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn percentage_precision_does_not_bypass_owner_bounds() {
        for value in [" +080.000000% ", "00080000", "80%", "80 %"] {
            assert_eq!(percentage_in(value, 0, 100_000).unwrap(), 80_000);
        }
        assert_eq!(percentage("-0.0005%").unwrap(), -1);
        assert_eq!(percentage("2147483.647000%").unwrap(), i32::MAX);
        for invalid in [
            "1e3%",
            ".%",
            "100.000001%",
            "-0.0001%",
            "100001",
            "12345678901234567890123%",
        ] {
            assert!(percentage_in(invalid, 0, 100_000).is_err(), "{invalid}");
        }
    }

    #[test]
    fn chart_gap_and_overlap_are_whole_percentages() {
        for value in ["125%", "125.0000%", "+00125"] {
            assert_eq!(chart_percentage::<u32>(value).unwrap(), 125);
        }
        assert_eq!(chart_percentage::<i32>("-0%").unwrap(), 0);
        assert!(chart_percentage::<u32>("1.001%").is_err());
    }

    #[test]
    fn integers_check_the_signed_value_before_narrowing() {
        assert_eq!(integer::<u32>(" -000 ").unwrap(), 0);
        assert_eq!(integer::<u8>("+00255").unwrap(), 255);
        assert!(integer::<u8>("256").is_err());
        assert!(integer::<u32>("-1").is_err());
        assert!(integer::<u32>("+ 1").is_err());
        assert!(integer::<i64>("1.0").is_err());
        assert_eq!(integer::<u64>("18446744073709551615").unwrap(), u64::MAX);
    }

    #[test]
    fn decoding_respects_the_attribute_type_and_xml_whitespace() {
        let mut reader = quick_xml::Reader::from_str(r#"<a:ea typeface="  A&#x9;B  "/>"#);
        let quick_xml::events::Event::Empty(tag) = reader.read_event().unwrap() else {
            unreachable!()
        };
        assert_eq!(
            attribute(&tag, b"typeface", reader.decoder())
                .unwrap()
                .as_deref(),
            Some("  A\tB  ")
        );
        assert!(!equivalent(b"ea", b"typeface", "001", "1"));
        assert!(!equivalent(b"ln", b"w", "x", "y"));
        assert!(equivalent(b"spcPct", b"val", " 80.0% ", "0080000"));
        assert!(equivalent(b"bodyPr", b"lIns", "1in", "914400"));
        assert!(!equivalent(b"ext", b"cx", "1in", "914400"));
        assert_eq!(boolean("\u{a0}true"), None);
    }
}
