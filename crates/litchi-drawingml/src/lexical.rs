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
            | b"lumOff" | b"satMod" | b"satOff",
            b"val",
        )
        | (b"srcRect", b"l" | b"t" | b"r" | b"b")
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
            b"anchor" | b"wrap" | b"vert" | b"algn" | b"cap" | b"cmpd" | b"cstate" | b"prst"
            | b"lang" | b"u" | b"strike",
        )
        | (b"buAutoNum" | b"headEnd" | b"tailEnd", b"type") => Domain::Token,
        _ => Domain::String,
    }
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

/// Parse either XML Schema spelling of each boolean value.
pub fn boolean(value: &str) -> Option<bool> {
    match scalar(value) {
        "true" | "1" => Some(true),
        "false" | "0" => Some(false),
        _ => None,
    }
}

/// Parse a signed DrawingML percentage in thousandths of one percent.
///
/// # Errors
/// Returns an error for an invalid or out-of-range lexical form.
pub fn percentage(value: &str) -> Result<i32> {
    let value = scalar(value);
    crate::color::parse_scaled(value, "percentage").or_else(|error| {
        let scaled = (percent_value(value).ok_or(error)? * 1000.0).round();
        if (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&scaled) {
            Ok(scaled as i32)
        } else {
            Err(Error::Invalid(
                "DrawingML percentage is out of range".into(),
            ))
        }
    })
}

/// Read a percentage in percent units, retaining fractional precision.
pub fn percent_value(value: &str) -> Option<f64> {
    let v = scalar(value);
    let n = match v.strip_suffix('%') {
        Some(decimal) => {
            let digits = decimal.strip_prefix(['+', '-']).unwrap_or(decimal);
            let (whole, fraction) = digits.split_once('.').unwrap_or((digits, ""));
            if digits.is_empty()
                || (whole.is_empty() && fraction.is_empty())
                || !whole
                    .bytes()
                    .chain(fraction.bytes())
                    .all(|c| c.is_ascii_digit())
            {
                return None;
            }
            decimal.parse::<f64>().ok()?
        },
        None => f64::from(v.parse::<i32>().ok()?) / 1000.0,
    };
    n.is_finite().then_some(n)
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

/// Decode an attribute being visited by a bounded XML reader.
///
/// # Errors
/// Returns an error for malformed character data or references.
pub fn decode<'a>(element: &[u8], attr: &Attribute<'a>, decoder: Decoder) -> Result<Cow<'a, str>> {
    let value = attr
        .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, decoder)
        .map_err(|_| Error::Xml("malformed DrawingML attribute".into()))?;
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

/// Compare two already XML-decoded values in the owning attribute's domain.
pub fn equivalent(element: &[u8], name: &[u8], left: &str, right: &str) -> bool {
    if left == right {
        return true;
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
