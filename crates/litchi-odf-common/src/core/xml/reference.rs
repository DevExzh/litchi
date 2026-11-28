//! Entity and character references in XML character data.
//!
//! quick-xml reports a reference such as `&amp;`, `&lt;`, `&#233;` or
//! `&#xE9;` as its own `Event::GeneralRef`, separate from the surrounding
//! `Event::Text`. A reader that collects text must decode every reference
//! event, or the characters it stands for silently vanish (`Fish &amp; chips`
//! would read `Fish  chips`).
//!
//! ODF parts carry no document type declaration that could define further
//! entities, so only the five predefined XML entities and numeric character
//! references are meaningful. Any other entity name is reported as an error
//! rather than dropped or passed through.

use litchi_core::{Error, Result};
use quick_xml::events::BytesRef;

/// Decode one general reference from XML character data.
///
/// The five predefined entities (`amp`, `lt`, `gt`, `quot`, `apos`) and
/// decimal or hexadecimal character references are accepted.
///
/// # Errors
///
/// Returns [`Error::InvalidFormat`] for an undeclared entity name, a malformed
/// numeric reference, or a code point that is not an XML 1.0 character.
pub fn decode_reference(reference: &BytesRef<'_>) -> Result<char> {
    decode_reference_name(reference.as_ref())
}

/// Decode one general reference from XML character data and append it to
/// `output`.
///
/// # Errors
///
/// As for [`decode_reference`], plus [`Error::Allocation`] when `output`
/// cannot grow.
pub fn push_reference(output: &mut String, reference: &BytesRef<'_>) -> Result<()> {
    let character = decode_reference(reference)?;
    output
        .try_reserve(character.len_utf8())
        .map_err(|source| Error::Allocation {
            resource: "ODF XML character reference",
            source,
        })?;
    output.push(character);
    Ok(())
}

/// Decode the bytes between `&` and `;` of one general reference.
///
/// # Errors
///
/// As for [`decode_reference`].
pub fn decode_reference_name(name: &[u8]) -> Result<char> {
    match name {
        b"amp" => return Ok('&'),
        b"lt" => return Ok('<'),
        b"gt" => return Ok('>'),
        b"quot" => return Ok('"'),
        b"apos" => return Ok('\''),
        _ => {},
    }
    let shown = String::from_utf8_lossy(name);
    let value = if let Some(hexadecimal) = name.strip_prefix(b"#x") {
        parse_digits(hexadecimal, 16)
    } else if let Some(decimal) = name.strip_prefix(b"#") {
        parse_digits(decimal, 10)
    } else {
        return Err(Error::InvalidFormat(format!(
            "undeclared XML entity reference '&{shown};'; only amp, lt, gt, quot, apos and numeric character references are defined"
        )));
    };
    value
        .and_then(char::from_u32)
        .filter(|character| is_xml_character(*character))
        .ok_or_else(|| Error::InvalidFormat(format!("invalid XML character reference '&{shown};'")))
}

fn parse_digits(digits: &[u8], radix: u32) -> Option<u32> {
    if digits.is_empty() || !digits.iter().all(|byte| char::from(*byte).is_digit(radix)) {
        return None;
    }
    let digits = std::str::from_utf8(digits).ok()?;
    u32::from_str_radix(digits, radix).ok()
}

const fn is_xml_character(character: char) -> bool {
    matches!(character, '\u{9}' | '\u{A}' | '\u{D}')
        || matches!(character as u32, 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x1_0000..=0x10_FFFF)
}

#[cfg(test)]
mod tests {
    use super::*;
    use quick_xml::Reader;
    use quick_xml::events::Event;

    /// Collect the character data of `xml` the way a text reader should.
    fn text_of(xml: &str) -> Result<String> {
        let mut reader = Reader::from_str(xml);
        let mut output = String::new();
        loop {
            match reader.read_event() {
                Ok(Event::Text(text)) => output.push_str(&text.decode().unwrap()),
                Ok(Event::GeneralRef(reference)) => push_reference(&mut output, &reference)?,
                Ok(Event::Eof) => return Ok(output),
                Ok(_) => {},
                Err(error) => panic!("{error}"),
            }
        }
    }

    #[test]
    fn decodes_predefined_entities_and_character_references() {
        assert_eq!(
            text_of(
                "<p>Fish &amp; chips, 5 &lt; 6 &gt; 4, &quot;caf&#233;&apos; &#xE9;&#x1F600;</p>"
            )
            .unwrap(),
            "Fish & chips, 5 < 6 > 4, \"café' é\u{1F600}"
        );
    }

    #[test]
    fn rejects_undeclared_entities_and_invalid_character_references() {
        for name in [
            &b"nbsp"[..],
            b"#",
            b"#x",
            b"#xZZ",
            b"#12a",
            b"#0",
            b"#xD800",
            b"#x110000",
            b"#99999999999",
        ] {
            assert!(
                matches!(decode_reference_name(name), Err(Error::InvalidFormat(_))),
                "accepted &{};",
                String::from_utf8_lossy(name)
            );
        }
        let error = text_of("<p>a&nbsp;b</p>").unwrap_err().to_string();
        assert!(error.contains("&nbsp;"), "{error}");
    }
}
