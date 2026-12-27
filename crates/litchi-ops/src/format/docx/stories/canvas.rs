//! Drawing canvases in the original markup of the main part.
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;

const CANVAS: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";

/// Call `found` with the block of each canvas, named as in a path: the unit
/// and the number from one. Markup compatibility can hide a canvas from the
/// blocks a document offers, so this reads what the file has. The scan stops
/// at markup that is not well-formed.
pub(super) fn each(xml: &[u8], found: &mut dyn FnMut(&'static str, usize)) {
    // Word declares the namespace in every document and uses it in few.
    let used = memchr::memmem::find_iter(xml, b"wpc").any(|at| {
        let before = at.checked_sub(1).and_then(|i| xml.get(i));
        let after = xml.get(at + 3);
        matches!(before, Some(b'<' | b':'))
            && after.is_some_and(|c| matches!(c, b'>' | b'/') || c.is_ascii_whitespace())
    });
    if used {
        scan(xml, found);
    }
}

fn scan(xml: &[u8], found: &mut dyn FnMut(&'static str, usize)) -> Option<()> {
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let mut counts = [0_usize; 4];
    let mut place = ("block", 0);
    let mut depth = 0_usize;
    // The open wrappers between the body and its blocks. After a branch the
    // count goes back: the next one describes the same blocks again.
    let mut wrappers: Vec<Option<[usize; 4]>> = Vec::new();
    loop {
        let event = reader.read_event().ok()?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let open = matches!(event, Event::Start(_));
                if depth == 2 + wrappers.len() {
                    match wrapper(tag) {
                        Some(branch) if open => wrappers.push(branch.then_some(counts)),
                        Some(_) => {},
                        None => place = block(tag, &mut counts),
                    }
                }
                if tag.local_name().as_ref() == b"wpc"
                    && matches!(reader.resolver().resolve_element(tag.name()).0,
                        ResolveResult::Bound(uri) if uri.as_ref() == CANVAS)
                {
                    found(place.0, place.1);
                }
                depth += usize::from(open);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1)?;
                if !wrappers.is_empty()
                    && depth == 1 + wrappers.len()
                    && let Some(before) = wrappers.pop()?
                {
                    counts = before;
                }
            },
            Event::Eof => return Some(()),
            _ => {},
        }
    }
}

/// Whether the element only wraps blocks, and is a branch among others.
fn wrapper(tag: &BytesStart<'_>) -> Option<bool> {
    match tag.local_name().as_ref() {
        b"customXml" | b"AlternateContent" | b"Fallback" => Some(false),
        b"Choice" => Some(true),
        _ => None,
    }
}

fn block(tag: &BytesStart<'_>, counts: &mut [usize; 4]) -> (&'static str, usize) {
    let (kind, unit) = match tag.local_name().as_ref() {
        b"p" => (0, "p"),
        b"tbl" => (1, "tbl"),
        b"sdt" => (2, "block"),
        _ => (3, "block"),
    };
    counts[kind] += 1;
    (unit, counts[kind])
}

#[cfg(test)]
mod tests {
    use super::*;

    fn places(body: &str) -> Vec<String> {
        let uri = std::str::from_utf8(CANVAS).unwrap();
        let xml = format!(
            r#"<w:document xmlns:w="w" xmlns:c="{uri}" xmlns:wpc="other"><w:body>{body}</w:body></w:document>"#
        );
        let mut places = Vec::new();
        each(xml.as_bytes(), &mut |unit, n| {
            places.push(format!("{unit}[{n}]"))
        });
        places
    }

    #[test]
    fn a_canvas_is_found_by_its_namespace_in_its_block() {
        for (body, expected) in [
            ("<w:p><c:wpc/></w:p>", &["p[1]"][..]),
            ("<w:p><wpc:wpc/></w:p>", &[]),
            ("<w:p/><w:p></w:p><w:p><c:wpc></c:wpc></w:p>", &["p[3]"]),
            (
                "<w:p/><w:tbl/><w:tbl><w:p/><w:p><c:wpc/></w:p></w:tbl><w:p><c:wpc/></w:p>",
                &["tbl[2]", "p[2]"],
            ),
            (
                "<w:customXml><w:p/><w:p><c:wpc/></w:p></w:customXml><w:p><c:wpc/></w:p>",
                &["p[2]", "p[3]"],
            ),
            (
                "<w:p/><w:AlternateContent><w:Choice><w:p><c:wpc/></w:p></w:Choice><w:Fallback><w:p/></w:Fallback></w:AlternateContent><w:p><c:wpc/></w:p>",
                &["p[2]", "p[3]"],
            ),
        ] {
            assert_eq!(places(body), expected, "{body}");
        }
    }
}
