//! Which kinds of content a worksheet part holds, from its tags alone.

use litchi_opc::Relationships;
use litchi_opc::constants::relationship_type as rt;
use litchi_sheet::content::Content;

/// Walk the tags of a worksheet once. Nothing is decoded, so a damaged item
/// hides no other kind.
pub(crate) fn probe(xml: &[u8], rels: &Relationships) -> Content {
    let mut content = Content::default();
    for rel in rels.iter() {
        match rel.reltype() {
            rt::COMMENTS | rt::STRICT_COMMENTS => content.notes = true,
            rt::THREADED_COMMENTS => content.threads = true,
            _ => {},
        }
    }
    // Saved custom views repeat the panes and page settings of the sheet.
    let mut custom = false;
    let mut cursor = 0;
    while let Some(found) = memchr::memchr(b'<', &xml[cursor..]) {
        let start = cursor + found + 1;
        let end = memchr::memchr(b'>', &xml[start..]).map_or(xml.len(), |n| start + n);
        cursor = end;
        let tag = &xml[start..end];
        let length = tag
            .iter()
            .position(|b| b.is_ascii_whitespace())
            .unwrap_or(tag.len());
        let (name, attributes) = tag.split_at(length);
        let name = name.strip_suffix(b"/").unwrap_or(name);
        let close = name.first() == Some(&b'/');
        let local = name
            .iter()
            .rposition(|b| matches!(b, b':' | b'/'))
            .map_or(name, |at| &name[at + 1..]);
        if local == b"customSheetViews" {
            custom = !close;
        }
        if close || custom {
            continue;
        }
        let value = |name| attribute(attributes, name);
        match local {
            b"pane" => content.panes = true,
            b"sheetView" => {
                content.view |= flag(attributes, b"showGridLines") == Some(false)
                    || flag(attributes, b"showRowColHeaders") == Some(false)
                    || flag(attributes, b"rightToLeft") == Some(true)
                    || value(b"zoomScale").is_some_and(|zoom| zoom != b"100");
            },
            b"cfRule" => {
                content.conditional_formatting |= value(b"type") != Some(b"dataBar");
            },
            b"dataValidation" => content.validation = true,
            b"hyperlink" => content.hyperlinks = true,
            b"mergeCell" => content.merges = true,
            b"sheetProtection" => content.protection |= flag(attributes, b"sheet") == Some(true),
            b"brk" => content.breaks = true,
            b"pageSetup" | b"printOptions" | b"headerFooter" => content.page = true,
            b"pageMargins" => {
                const DEFAULT: [(&[u8], &[u8]); 6] = [
                    (b"left", b"0.7"),
                    (b"right", b"0.7"),
                    (b"top", b"0.75"),
                    (b"bottom", b"0.75"),
                    (b"header", b"0.3"),
                    (b"footer", b"0.3"),
                ];
                content.page |= DEFAULT
                    .iter()
                    .any(|(name, usual)| value(name).is_some_and(|v| v != *usual));
            },
            _ => {},
        }
    }
    content
}

#[inline(never)]
fn flag(attributes: &[u8], name: &[u8]) -> Option<bool> {
    match attribute(attributes, name)? {
        b"1" | b"true" | b"on" => Some(true),
        b"0" | b"false" | b"off" => Some(false),
        _ => None,
    }
}

/// The raw value of an attribute in the text after an element name.
fn attribute<'a>(mut text: &'a [u8], name: &[u8]) -> Option<&'a [u8]> {
    loop {
        let equals = memchr::memchr(b'=', text)?;
        let key = text[..equals].trim_ascii();
        let rest = text[equals + 1..].trim_ascii_start();
        let (quote, rest) = rest.split_first()?;
        let end = memchr::memchr(*quote, rest)?;
        if key == name {
            return Some(&rest[..end]);
        }
        text = &rest[end + 1..];
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn content(xml: &str) -> Content {
        probe(
            xml.as_bytes(),
            &Relationships::new("/xl/worksheets".to_owned()),
        )
    }

    #[test]
    fn plain_sheets_hold_nothing_to_report() {
        let xml = r#"<worksheet><sheetViews><sheetView tabSelected="1" zoomScale="100" workbookViewId="0"><selection activeCell="A1"/></sheetView></sheetViews><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>pane mergeCell</t></is></c></row></sheetData><sheetProtection sheet="0"/><conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"/></conditionalFormatting><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><customSheetViews><customSheetView><pane xSplit="1"/><pageSetup orientation="landscape"/></customSheetView></customSheetViews></worksheet>"#;
        assert_eq!(content(xml), Content::default());
    }

    #[test]
    fn every_kind_is_found_by_its_tag() {
        type Flag = fn(&Content) -> bool;
        let cases: [(&str, Flag); 13] = [
            ("<x:pane ySplit='1'/>", |c| c.panes),
            (r#"<sheetView showGridLines="0">"#, |c| c.view),
            (r#"<sheetView zoomScale="80"/>"#, |c| c.view),
            (r#"<cfRule type="cellIs" priority="1">"#, |c| {
                c.conditional_formatting
            }),
            ("<x14:dataValidation\n type=\"list\">", |c| c.validation),
            (r#"<hyperlink ref="A1"/>"#, |c| c.hyperlinks),
            (r#"<mergeCell ref="A1:B1"/>"#, |c| c.merges),
            (r#"<sheetProtection password="CC1A" sheet="1"/>"#, |c| {
                c.protection
            }),
            (r#"<brk id="3"/>"#, |c| c.breaks),
            (r#"<pageSetup orientation="landscape"/>"#, |c| c.page),
            ("<headerFooter>", |c| c.page),
            ("<printOptions gridLines=\"1\"/>", |c| c.page),
            (r#"<pageMargins left="1"/>"#, |c| c.page),
        ];
        for (tag, flag) in cases {
            let found = content(&format!("<worksheet>{tag}<broken"));
            assert!(flag(&found), "{tag}: {found:?}");
        }
    }
}
