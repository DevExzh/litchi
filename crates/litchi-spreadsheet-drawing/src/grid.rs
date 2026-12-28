//! Drawing and control references affected by worksheet grid edits.
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;

/// Whether a part may contain DrawingML or VML formulas.
pub fn is_drawing(ty: &str, name: &str) -> bool {
    ty.contains("drawing")
        || ty.contains("vmlDrawing")
        || name.ends_with(".vml")
        || name.contains("/drawings/")
}

/// Whether an edit moves the cells between two zero-based corners, given as
/// first row, first column, last row and last column.
pub type Moves<'a> = &'a dyn Fn((u32, u32, u32, u32)) -> bool;

/// The first hyperlink of a worksheet or drawing to cells that an edit of
/// `sheet` moves. Producers store such links with either target mode.
pub fn moved_link<'a>(
    relationships: &'a litchi_opc::Relationships,
    sheet: &str,
    moves: Moves<'_>,
) -> Option<&'a str> {
    relationships
        .iter()
        .filter(|r| r.reltype().ends_with("/hyperlink"))
        .map(|r| r.target_ref())
        .find(|target| target.starts_with('#') && is_moved(target, sheet, moves))
}

/// Whether the target of a link, such as `#Sheet1!A1`, moves. A link to a
/// defined name follows it.
pub fn is_moved(target: &str, sheet: &str, moves: Moves<'_>) -> bool {
    let target = decode(target.trim_start_matches('#'));
    let mut cells = target.as_str();
    // Without a sheet the cells are taken to be on the edited one.
    if let Some((name, rest)) = target.rsplit_once('!') {
        let bare = name.strip_prefix('\'').and_then(|n| n.strip_suffix('\''));
        let name = bare.map_or_else(|| name.to_owned(), |n| n.replace("''", "'"));
        if name.to_lowercase() != sheet.to_lowercase() {
            return false;
        }
        cells = rest;
    }
    litchi_sheet::formula::text::parse_range(cells).is_some_and(moves)
}

/// Replace `%20` and the like.
fn decode(text: &str) -> String {
    let mut out = Vec::with_capacity(text.len());
    let mut rest = text.as_bytes();
    while let [byte, tail @ ..] = rest {
        let code = tail
            .get(..2)
            .filter(|_| *byte == b'%')
            .and_then(|hex| std::str::from_utf8(hex).ok())
            .and_then(|hex| u8::from_str_radix(hex, 16).ok());
        out.push(code.unwrap_or(*byte));
        rest = if code.is_some() { &tail[2..] } else { tail };
    }
    String::from_utf8(out).unwrap_or_else(|_| text.to_owned())
}

// Even an empty worksheet can have a drawing part. Only anchors need
// moving. Ordinary shapes often carry empty macro and textlink attributes.
/// Check drawing anchors, if the edited sheet `local`ly owns the drawing, and
/// links on any sheet.
///
/// # Errors
/// Returns the first obstacle to moving worksheet coordinates.
pub fn drawing(
    bytes: &[u8],
    local: bool,
    sheet: &str,
    moves: Moves<'_>,
) -> Result<(), &'static str> {
    let mut reader = quick_xml::Reader::from_reader(bytes);
    let reason = "drawing or control formula";
    loop {
        match reader.read_event().map_err(|_| reason)? {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = tag.local_name();
                if local && name.as_ref().ends_with(b"Anchor") {
                    return Err("cannot shift drawing anchors");
                }
                if name.as_ref().starts_with(b"Fmla") {
                    return Err(reason);
                }
                // Check every occurrence. Even a repeated attribute with
                // a nonempty link must prevent the edit.
                for attr in tag.unchecked_attributes() {
                    let attr = attr.map_err(|_| reason)?;
                    let key = attr.key.local_name();
                    let key = key.as_ref();
                    if !attr.value.is_empty()
                        && (key.starts_with(b"fmla")
                            || key == b"textlink"
                            || key == b"macro"
                            || key == b"linkedCell"
                            || key == b"listFillRange"
                            || key == b"href"
                                && attr.value.starts_with(b"#")
                                && attr
                                    .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                                    .is_ok_and(|link| is_moved(&link, sheet, moves)))
                    {
                        return Err(reason);
                    }
                }
            },
            Event::Eof => return Ok(()),
            Event::DocType(_) => return Err(reason),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn controls_in_vml_and_duplicate_links_are_checked_on_other_sheets() {
        let check = |xml: &[u8]| drawing(xml, false, "Data", &|(row, ..)| row > 0);
        assert!(check(br#"<v:shape><x:FmlaLink>Data!A1</x:FmlaLink></v:shape>"#).is_err());
        assert!(check(br#"<sp textlink="" textlink="Data!B2"/>"#).is_err());
        assert!(check(b"<v:shape href='#Data!B2'/>").is_err());
        assert!(check(b"<v:shape href='#Data!B1'/>").is_ok());
        assert!(check(b"<v:shape href='https://example.com/#b'/>").is_ok());
        assert!(check(br#"<xdr:twoCellAnchor><sp textlink=""/></xdr:twoCellAnchor>"#).is_ok());
    }

    #[test]
    fn a_link_moves_only_with_its_cells() {
        for (target, sheet, moved) in [
            ("#Data!A5", "Data", true),
            ("#data!$A$1:$B$5", "Data", true),
            ("#Data!A1", "Data", false),
            ("#Other!A5", "Data", false),
            ("#Spot", "Data", false),
            ("#Data!Spot", "Data", false),
            ("#A5", "Data", true),
            ("#'It''s here'!A5", "It's here", true),
            ("#My%20Data!A5", "My Data", true),
            ("#50%!A5", "50%", true),
        ] {
            let found = is_moved(target, sheet, &|(_, _, last, _)| last > 0);
            assert_eq!(found, moved, "{target}");
        }
    }
}
