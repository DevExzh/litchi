//! Avoid loading untouched worksheets that have no formula inputs.

use crate::raw::namespace::is_spreadsheetml_name;
use litchi_ooxml_common::mce::process_ooxml;
use quick_xml::{events::Event, reader::NsReader};

fn candidate(mut xml: &[u8]) -> bool {
    while let Some(i) = memchr::memchr(b'f', xml) {
        let start = matches!(xml[..i].last(), Some(b'<' | b':'));
        xml = &xml[i + 1..];
        if start
            && xml
                .first()
                .is_some_and(|b| b.is_ascii_whitespace() || matches!(b, b'>' | b'/'))
        {
            return true;
        }
    }
    false
}

pub(crate) fn has_formula(xml: &[u8]) -> bool {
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
        let Ok((ns, event)) = reader.read_resolved_event() else {
            return false;
        };
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                if is_spreadsheetml_name(&ns, tag.name(), path[depth]) {
                    if depth == path.len() - 1 {
                        // An unescaped string literal has no dependencies.
                        if matches!(event, Event::Start(_)) {
                            let tail = reader.get_ref();
                            if tail.first() == Some(&b'"')
                                && let Some(end) = memchr::memchr(b'<', tail)
                                && tail[end..].starts_with(b"</")
                                && end >= 2
                                && tail[end - 1] == b'"'
                                && memchr::memchr2(b'"', b'&', &tail[1..end - 1]).is_none()
                            {
                                reader.read_to_end(tag.name()).ok();
                                continue;
                            }
                        }
                        return true;
                    }
                    if matches!(event, Event::Start(_)) {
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

// Prove that every formula is a reference to a local cell, optionally
// followed by arithmetic on an integer. Limit this shortcut to one or two
// column letters and at most six row digits so even unbound names that
// resemble out-of-grid addresses take the full binder path.
pub(super) fn local_only(mut xml: &[u8], presence: &std::sync::OnceLock<bool>) -> bool {
    let mut found = false;
    while let Some(at) = memchr::memchr(b'f', xml) {
        match xml[..at].last() {
            Some(b'<') => {},
            Some(b':') => return false,
            _ => {
                xml = &xml[at + 1..];
                continue;
            },
        }
        let Some(mut text) = xml[at + 1..].strip_prefix(b">") else {
            return false;
        };
        if !text.first().is_some_and(u8::is_ascii_uppercase) {
            return false;
        }
        text = &text[1..];
        if text.first().is_some_and(u8::is_ascii_uppercase) {
            text = &text[1..];
        }
        let [b'1'..=b'9', rest @ ..] = text else {
            return false;
        };
        let digits = rest.iter().take_while(|c| c.is_ascii_digit()).count();
        if digits > 5 {
            return false;
        }
        let mut rest = &rest[digits..];
        if let [b'+' | b'-' | b'*' | b'/' | b'^', b'0'..=b'9', suffix @ ..] = rest {
            rest = &suffix[suffix.iter().take_while(|c| c.is_ascii_digit()).count()..];
        }
        let Some(tail) = rest.strip_prefix(b"</f>") else {
            return false;
        };
        found = true;
        xml = tail;
    }
    if !found {
        // No formula tag on this sheet. Reuse this proof until its XML changes.
        presence.get_or_init(|| false);
    }
    true
}
