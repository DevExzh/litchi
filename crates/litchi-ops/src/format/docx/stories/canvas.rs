//! Drawing canvases in the original markup of the main part.
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;

const CANVAS: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
const WORD: &[u8] = super::WORD.as_bytes();
const STRICT_WORD: &[u8] = b"http://purl.oclc.org/ooxml/wordprocessingml/main";

/// The block that holds a canvas, as a path names it: unit and number.
type Place = (&'static str, usize);

/// Count the canvases, and name the block of the first one in a main part.
/// There is no name where the numbers of the blocks depend on the choice
/// among alternatives, or where a wrapper around blocks comes first.
pub(super) fn find(xml: &[u8]) -> (usize, Option<Place>) {
    // Word declares the namespace in every document and uses it in few.
    let used = memchr::memmem::find_iter(xml, b"wpc").any(|at| {
        let before = at.checked_sub(1).and_then(|i| xml.get(i));
        let after = xml.get(at + 3);
        matches!(before, Some(b'<' | b':'))
            && after.is_some_and(|c| matches!(c, b'>' | b'/') || c.is_ascii_whitespace())
    });
    let mut found = (0, None);
    if used {
        scan(xml, &mut found);
    }
    found
}

fn scan(xml: &[u8], found: &mut (usize, Option<Place>)) -> Option<()> {
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let (mut paragraphs, mut tables) = (0, 0);
    let mut place = None;
    let mut certain = true;
    let mut depth = 0_usize;
    loop {
        let event = reader.read_event().ok()?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let (uri, name) = reader.resolver().resolve_element(tag.name());
                let ResolveResult::Bound(uri) = uri else {
                    return None;
                };
                // The document and its body are around every block.
                if depth == 2 {
                    certain &=
                        matches!(uri.as_ref(), WORD | STRICT_WORD) && name.as_ref() != b"customXml";
                    place = match name.as_ref() {
                        b"p" => {
                            paragraphs += 1;
                            Some(("p", paragraphs))
                        },
                        b"tbl" => {
                            tables += 1;
                            Some(("tbl", tables))
                        },
                        _ => None,
                    };
                }
                if uri.as_ref() == CANVAS && name.as_ref() == b"wpc" {
                    if found.0 == 0 {
                        found.1 = place.filter(|_| certain);
                    }
                    found.0 += 1;
                }
                depth += usize::from(matches!(event, Event::Start(_)));
            },
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Eof => return Some(()),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_canvas_is_found_by_its_namespace_in_its_block() {
        for (body, expected) in [
            ("<w:p><c:wpc/></w:p>", (1, Some(("p", 1)))),
            ("<w:p><wpc:wpc/></w:p>", (0, None)),
            (
                "<w:p/><w:p></w:p><w:p><wpc:wpc/><c:wpc></c:wpc></w:p>",
                (1, Some(("p", 3))),
            ),
            (
                "<w:p/><w:tbl/><w:tbl><w:p/><w:p><c:wpc/></w:p></w:tbl><w:p><c:wpc/></w:p>",
                (2, Some(("tbl", 2))),
            ),
            (
                "<w:customXml><w:p/></w:customXml><w:p><c:wpc/></w:p>",
                (1, None),
            ),
            (
                "<m:AlternateContent><m:Choice><w:p/><w:p/></m:Choice></m:AlternateContent><w:p><c:wpc/></w:p>",
                (1, None),
            ),
        ] {
            let [word, canvas] = [WORD, CANVAS].map(|uri| std::str::from_utf8(uri).unwrap());
            let xml = format!(
                r#"<w:document xmlns:w="{word}" xmlns:c="{canvas}" xmlns:wpc="other" xmlns:m="m"><w:body>{body}</w:body></w:document>"#
            );
            assert_eq!(find(xml.as_bytes()), expected, "{body}");
        }
    }
}
