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
