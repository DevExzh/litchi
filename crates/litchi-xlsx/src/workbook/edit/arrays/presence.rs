//! Test for an array owner without decoding cells or shared strings.

use crate::raw::namespace::is_spreadsheetml_name;
use litchi_ooxml_common::{mce::process_ooxml, xml::unqualified_attribute_value};
use quick_xml::{events::Event, reader::NsReader};

/// An attributed f element must have whitespace after its local name.
/// Check up to the next tag since a quoted attribute can contain '>'.
/// Leave character references, prefixes and markup context to the XML reader.
fn candidate(mut xml: &[u8]) -> bool {
    while let Some(i) = memchr::memchr(b'f', xml) {
        let start = matches!(xml[..i].last(), Some(b'<' | b':'));
        xml = &xml[i + 1..];
        if start && xml.first().is_some_and(u8::is_ascii_whitespace) {
            let end = memchr::memchr(b'<', xml).unwrap_or(xml.len());
            let (tag, rest) = xml.split_at(end);
            if memchr::memmem::find(tag, b"array").is_some() || memchr::memchr(b'&', tag).is_some()
            {
                return true;
            }
            xml = rest;
        }
    }
    false
}

pub(super) fn has_array(xml: &[u8]) -> bool {
    if !candidate(xml) {
        return false;
    }
    let Ok(processed) = process_ooxml(xml) else {
        return false;
    };
    let mut reader = NsReader::from_reader(processed.as_ref());
    let path: [&[u8]; 5] = [b"worksheet", b"sheetData", b"row", b"c", b"f"];
    let mut depth = 0;
    loop {
        let decoder = reader.decoder();
        let Ok((ns, event)) = reader.read_resolved_event() else {
            return false;
        };
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                if is_spreadsheetml_name(&ns, tag.name(), path[depth]) {
                    if depth == path.len() - 1 {
                        if matches!(
                            unqualified_attribute_value(tag, b"t", decoder)
                                .ok()
                                .flatten()
                                .as_deref(),
                            Some("array")
                        ) {
                            return true;
                        }
                    } else if matches!(event, Event::Start(_)) {
                        depth += 1;
                        continue;
                    }
                }
                if matches!(event, Event::Start(_)) && reader.read_to_end(tag.name()).is_err() {
                    return false;
                }
            },
            Event::End(_) if depth > 0 => depth -= 1,
            Event::Eof => return false,
            _ => {},
        }
    }
}
