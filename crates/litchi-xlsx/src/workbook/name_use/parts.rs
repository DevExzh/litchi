//! Name operands outside the cell, rule and chart models.

use super::refused;
use crate::error::{Result, invalid, malformed};
use crate::raw::worksheet::MAX_XML_DEPTH;
use litchi_ooxml_common::xml::{decode_xml_reference, unqualified_attribute_value};
use litchi_opc::constants::content_type as ct;
use litchi_sheet::names::NameScope;
use quick_xml::events::Event;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Surface {
    Chart,
    Cache,
    Xml,
    Opaque,
}

pub(super) fn surface(ty: &str) -> Option<Surface> {
    match ty {
        ct::SML_PIVOT_CACHE_DEFINITION => Some(Surface::Cache),
        ct::SML_TABLE
        | ct::SML_PIVOT_TABLE
        | ct::OFC_DRAWING
        | ct::OFC_VML_DRAWING
        | "application/vnd.ms-excel.controlproperties+xml"
        | super::super::data_model::CONNECTIONS_CONTENT_TYPE
        | ct::SML_EXTERNAL_LINK => Some(Surface::Xml),
        // These sources can have provider-specific or binary bindings
        // outside the formula grammar. A directory change cannot be proved.
        super::super::data_model::DATA_MODEL_CONTENT_TYPE
        | crate::QUERY_TABLE_CONTENT_TYPE
        | crate::slicer_cache::SLICER_CACHE_CONTENT_TYPE
        | crate::timelines::TIMELINE_CACHE_CONTENT_TYPE
        | "application/vnd.ms-excel.TimelineCache+xml" => Some(Surface::Opaque),
        _ if litchi_spreadsheet_drawing::chart::is_chart(ty) => Some(Surface::Chart),
        _ => None,
    }
}

/// Inspect XML formula bodies and attributes. The workbook directory owns
/// an unqualified pivot source unless the source identifies a worksheet.
/// ExternalBook's definedNames and cached cells belong to the external book.
pub(super) fn changed(
    xml: &[u8],
    scope: NameScope,
    sheet: impl Fn(&str) -> Option<usize>,
    used: impl Fn(NameScope, &str) -> bool,
) -> Result<bool> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let decoder = reader.decoder();
    let mut depth = 0usize;
    let mut body = None;
    let mut text = String::new();
    loop {
        let event = reader.read_event().map_err(malformed)?;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let tag = local.as_ref();
                let attr = |name: &[u8]| unqualified_attribute_value(&e, name, decoder);
                match tag {
                    b"worksheetSource" | b"rangeSet" => {
                        if let Some(name) = attr(b"name")? {
                            let source = match attr(b"sheet")? {
                                Some(tab) => NameScope::Sheet(sheet(&tab).ok_or_else(|| {
                                    refused("the pivot source uses an unresolved sheet scope")
                                })?),
                                None => NameScope::Workbook,
                            };
                            if used(source, &name) {
                                return Ok(true);
                            }
                        }
                    },
                    b"oleLink" | b"ddeLink" => {
                        return Err(refused(
                            "an external OLE or DDE link has opaque name dependencies",
                        ));
                    },
                    b"f"
                    | b"formula"
                    | b"calculatedColumnFormula"
                    | b"totalsRowFormula"
                    | b"FmlaLink"
                    | b"FmlaRange"
                    | b"FmlaMacro"
                    | b"FmlaPict"
                    | b"FmlaTxbx"
                        if open =>
                    {
                        if body.is_some() {
                            return Err(refused("nested formula content cannot be resolved"));
                        }
                        body = Some(depth);
                        text.clear();
                    },
                    _ => {},
                }
                let attrs: &[&[u8]] = match tag {
                    b"hyperlink" => &[b"location"],
                    b"parameter" => &[b"cell"],
                    b"rangePr" => &[b"sourceName"],
                    b"cacheField" | b"calculatedItem" | b"calculatedMember"
                    | b"calculatedMeasure" => &[b"formula"],
                    b"controlPr" | b"formControlPr" | b"ocxPr" => &[
                        b"linkedCell",
                        b"listFillRange",
                        b"fmlaLink",
                        b"fmlaRange",
                        b"fmlaTxbx",
                        b"fmlaGroup",
                        b"macro",
                    ],
                    b"sp" | b"pic" | b"graphicFrame" => &[b"fmla", b"textlink", b"macro"],
                    _ => &[],
                };
                for key in attrs {
                    if attr(key)?.is_some_and(|name| used(scope, &name)) {
                        return Ok(true);
                    }
                }
                if open {
                    depth += 1;
                    if depth > MAX_XML_DEPTH {
                        return Err(invalid("name dependency XML is too deep"));
                    }
                }
            },
            Event::Text(v) if body.is_some() => text.push_str(&v.decode().map_err(malformed)?),
            Event::CData(v) if body.is_some() => text.push_str(&v.decode().map_err(malformed)?),
            Event::GeneralRef(v) if body.is_some() => text.push_str(&decode_xml_reference(&v)?),
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("unexpected XML closing tag"))?;
                if body == Some(depth) {
                    if used(scope, &text) {
                        return Ok(true);
                    }
                    body = None;
                }
            },
            Event::Eof if depth != 0 => return Err(invalid("incomplete name dependency XML")),
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
}
