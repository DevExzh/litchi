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
    Table,
    Vml,
    Cache,
    Xml,
    Opaque,
}

pub(super) fn surface(ty: &str) -> Option<Surface> {
    match ty {
        ct::SML_PIVOT_CACHE_DEFINITION => Some(Surface::Cache),
        ct::SML_TABLE => Some(Surface::Table),
        ct::OFC_VML_DRAWING => Some(Surface::Vml),
        ct::SML_PIVOT_TABLE
        | ct::DML_CHARTSHAPES
        | ct::OFC_DRAWING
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

pub(super) fn table_display_name(xml: &[u8]) -> Result<String> {
    crate::part_edit::core_edit_names(xml, &[b"table"])?;
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader.read_event().map_err(malformed)? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"table" => {
                return unqualified_attribute_value(&e, b"displayName", reader.decoder())?
                    .filter(|name| !name.is_empty())
                    .ok_or_else(|| refused("the table has no unambiguous display name"));
            },
            Event::Decl(_) | Event::Comment(_) | Event::Text(_) | Event::PI(_) => {},
            _ => return Err(refused("the table has no readable root")),
        }
    }
}

fn html_void(name: &[u8]) -> bool {
    const VOID: &[&[u8]] = &[
        b"area", b"base", b"br", b"col", b"embed", b"hr", b"img", b"input", b"link", b"meta",
        b"param", b"source", b"track", b"wbr",
    ];
    VOID.iter().any(|tag| name.eq_ignore_ascii_case(tag))
}

/// Inspect XML formula bodies and attributes. The workbook directory owns
/// an unqualified pivot source unless the source identifies a worksheet.
/// ExternalBook's definedNames and cached cells belong to the external book.
pub(super) fn changed(
    catalog: &super::CatalogChange<'_>,
    surface: Surface,
    xml: &[u8],
    scope: NameScope,
    sheet: impl Fn(&str) -> Option<usize>,
    used: impl Fn(NameScope, &str) -> bool,
) -> Result<bool> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let vml = surface == Surface::Vml;
    let opaque = || refused("cannot resolve a formula dependency in the VML drawing");
    // A VML text box can contain unclosed HTML void elements. Pair every
    // other tag explicitly so a broken close cannot hide a following Fmla*.
    let mut stack = Vec::<Vec<u8>>::new();
    let mut textbox = None;
    if vml {
        reader.config_mut().check_end_names = false;
        reader.config_mut().allow_unmatched_ends = true;
    }
    let decoder = reader.decoder();
    let mut consolidate = false;
    let mut refs = false;
    let mut depth = 0usize;
    let mut body = None;
    let mut text = String::new();
    loop {
        let event = reader
            .read_event()
            .map_err(|error| if vml { opaque() } else { malformed(error) })?;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let tag = local.as_ref();
                if vml {
                    if body.is_some() {
                        return Err(opaque());
                    }
                    if textbox.is_some() && html_void(e.name().as_ref()) {
                        continue;
                    }
                    if open {
                        if tag == b"textbox" && textbox.replace(depth).is_some() {
                            return Err(opaque());
                        }
                        stack.push(e.name().as_ref().to_vec());
                    }
                }
                if depth == 1 {
                    consolidate = open && tag == b"dataConsolidate";
                }
                if depth == 2 {
                    refs = open && consolidate && tag == b"dataRefs";
                }
                let attr = |name: &[u8]| unqualified_attribute_value(&e, name, decoder);
                match tag {
                    // A compatibility branch can wrap any of the three
                    // consolidation elements. Never skip a possible consumer
                    // merely because its physical depth differs.
                    b"dataRef" if depth != 3 || !refs => {
                        return Err(refused("cannot resolve an alternate consolidation source"));
                    },
                    b"worksheetSource" | b"rangeSet" | b"dataRef" => {
                        if let Some(name) = attr(b"name")? {
                            let source = match attr(b"sheet")? {
                                Some(tab) => NameScope::Sheet(sheet(&tab).ok_or_else(|| {
                                    refused("the name source uses an unresolved sheet scope")
                                })?),
                                None => NameScope::Workbook,
                            };
                            if catalog.changed_name(source, &name) {
                                return Ok(true);
                            }
                        }
                    },
                    b"oleLink" | b"ddeLink" => {
                        return Err(refused(
                            "an external OLE or DDE link has opaque name dependencies",
                        ));
                    },
                    b"f" | b"formula" | b"calculatedColumnFormula" | b"totalsRowFormula"
                        if open =>
                    {
                        if body.is_some() {
                            return Err(refused("nested formula content cannot be resolved"));
                        }
                        body = Some(depth);
                        text.clear();
                    },
                    _ if tag.starts_with(b"Fmla") && open => {
                        if body.replace(depth).is_some() {
                            return Err(refused("nested VML formula content cannot be resolved"));
                        }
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
            Event::End(end) => {
                if vml {
                    if textbox.is_some() && html_void(end.name().as_ref()) {
                        continue;
                    }
                    if stack.pop().as_deref() != Some(end.name().as_ref()) {
                        return Err(opaque());
                    }
                    if textbox == Some(stack.len()) {
                        textbox = None;
                    }
                }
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
            Event::Eof if vml && depth != 0 => return Err(opaque()),
            Event::Eof if depth != 0 => return Err(invalid("incomplete name dependency XML")),
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
}
