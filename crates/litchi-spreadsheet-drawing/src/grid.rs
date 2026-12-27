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

/// The first hyperlink of a worksheet or drawing to cells of its own workbook.
/// Producers store such links with either target mode.
pub fn internal_link(relationships: &litchi_opc::Relationships) -> Option<&str> {
    relationships
        .iter()
        .find(|r| {
            r.reltype().ends_with("/hyperlink")
                && (!r.is_external() || r.target_ref().starts_with('#'))
        })
        .map(|r| r.target_ref())
}

// Even an empty worksheet can have a drawing part. Only anchors need
// moving. Ordinary shapes often carry empty macro and textlink attributes.
/// Check drawing anchors on the shifted sheet and links on any sheet.
///
/// # Errors
/// Returns the first obstacle to moving worksheet coordinates.
pub fn drawing(bytes: &[u8], local: bool) -> Result<(), &'static str> {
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
                            || (key == b"href" && attr.value.starts_with(b"#")))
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
        assert!(
            drawing(
                br#"<v:shape><x:FmlaLink>Data!A1</x:FmlaLink></v:shape>"#,
                false
            )
            .is_err()
        );
        assert!(drawing(br#"<sp textlink="" textlink="Data!B2"/>"#, false).is_err());
        assert!(drawing(b"<v:shape href='#Data!B2'/>", false).is_err());
        assert!(drawing(b"<v:shape href='https://example.com/#b'/>", false).is_ok());
        assert!(
            drawing(
                br#"<xdr:twoCellAnchor><sp textlink=""/></xdr:twoCellAnchor>"#,
                false
            )
            .is_ok()
        );
    }
}
