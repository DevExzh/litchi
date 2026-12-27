//! Drawing canvases in the original markup of the main part.
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;

use super::WORD;

const CANVAS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

/// The block that holds a canvas, as a path names it: unit and number.
type Place = (&'static str, usize);

/// Whether the markup can have a canvas. Word declares the namespace in every
/// document and uses it in few.
pub(super) fn may_hold(xml: &[u8]) -> bool {
    memchr::memmem::find_iter(xml, b"wpc").any(|at| {
        let before = at.checked_sub(1).and_then(|i| xml.get(i));
        let after = xml.get(at + 3);
        matches!(before, Some(b'<' | b':'))
            && after.is_some_and(|c| matches!(c, b'>' | b'/') || c.is_ascii_whitespace())
    })
}

/// Count the canvases, and name the block of the first one in a main part.
/// There is no name where the numbers of the blocks depend on the choice
/// among alternatives, or where a wrapper around blocks comes first. Damaged
/// markup has no count.
pub(super) fn find(xml: &[u8]) -> Option<(usize, Option<Place>)> {
    let mut found = (0, None);
    if !may_hold(xml) {
        return Some(found);
    }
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
                let uri = match &uri {
                    ResolveResult::Bound(uri) => uri.as_ref(),
                    _ => b"",
                };
                // The document and its body are around every block.
                if depth == 2 {
                    certain &=
                        (is(uri, WORD) || is(uri, STRICT_WORD)) && name.as_ref() != b"customXml";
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
                if name.as_ref() == b"wpc" && is(uri, CANVAS) {
                    if found.0 == 0 {
                        found.1 = place.filter(|_| certain);
                    }
                    found.0 += 1;
                }
                depth += usize::from(matches!(event, Event::Start(_)));
            },
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Eof => return (depth == 0).then_some(found),
            _ => {},
        }
    }
}

/// A declaration can spell its namespace with references.
fn is(uri: &[u8], expected: &str) -> bool {
    uri == expected.as_bytes()
        || uri.contains(&b'&')
            && std::str::from_utf8(uri)
                .is_ok_and(|uri| quick_xml::escape::unescape(uri).is_ok_and(|uri| uri == expected))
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
                "<w:p><a><b/></a></w:p><w:p><c:wpc/></w:p>",
                (1, Some(("p", 2))),
            ),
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
            let xml = format!(
                r#"<w:document xmlns:w="{WORD}" xmlns:c="{CANVAS}" xmlns:wpc="other" xmlns:m="m"><w:body>{body}</w:body></w:document>"#
            );
            assert_eq!(find(xml.as_bytes()), Some(expected), "{body}");
        }
    }

    #[test]
    fn the_namespace_can_be_spelled_with_references() {
        for uri in [
            CANVAS.replace("Canvas", "Canv&#97;s"),
            CANVAS.replace("Canvas", "Canv&#x61;s"),
        ] {
            let xml = format!(r#"<c:wpc xmlns:c="{uri}"/>"#);
            assert_eq!(find(xml.as_bytes()), Some((1, None)), "{uri}");
        }
    }

    #[test]
    fn damaged_markup_has_no_count() {
        let start = format!(r#"<c:wpc xmlns:c="{CANVAS}">"#);
        for xml in [start.clone(), format!("{start}</a>"), format!("{start}<")] {
            assert_eq!(find(xml.as_bytes()), None, "{xml}");
        }
        assert_eq!(find(b"<a>"), Some((0, None)));
    }
}
