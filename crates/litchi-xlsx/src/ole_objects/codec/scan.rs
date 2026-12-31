//! Select the worksheet's OLE markup and decode it one entry at a time.
//! Namespace declarations and compatibility directives on the root still
//! apply to the collection. Cell text never consumes the object budget.

use super::super::model::{
    MAX_DEPTH, MAX_NODES, MAX_OBJECTS, MAX_XML_BYTES, OleObject, OleObjectAnchor,
    OleObjectConformance, OleObjectMarker, OleObjectProperties, OleObjectRelationshipKind,
    OleObjects, X14, validate_value,
};
use super::{
    LimitKind, Node, Result, crate_conformance, invalid, limit, make_node, optional, parse_bool,
    required, xml_error,
};
use crate::part_edit::WorksheetLayout;
use litchi_ooxml_common::mce::{Capabilities, Limits, process_markup_compatibility};
use quick_xml::{NsReader, Reader, events::Event};

fn project(xml: &[u8], layout: Option<&WorksheetLayout>) -> Result<Vec<u8>> {
    let mut reader = Reader::from_reader(xml);
    let root = loop {
        match reader.read_event().map_err(xml_error)? {
            Event::Start(tag) => break tag,
            Event::Empty(_) if xml.len() <= MAX_XML_BYTES => return Ok(xml.to_vec()),
            Event::Empty(_) => return Err(limit(LimitKind::XmlBytes, xml.len(), MAX_XML_BYTES)),
            Event::Decl(_) | Event::Comment(_) => {},
            Event::Text(t) if t.as_ref().iter().all(u8::is_ascii_whitespace) => {},
            _ => return Err(invalid("expected worksheet root")),
        }
    };
    let end = xml.len() - reader.get_ref().len();
    if end > MAX_XML_BYTES {
        return Err(limit(LimitKind::XmlBytes, end, MAX_XML_BYTES));
    }
    let mut selected = xml[..end].to_vec();
    let mut keep = |part: &[u8]| -> Result<()> {
        let len = selected.len().saturating_add(part.len());
        if len > MAX_XML_BYTES {
            return Err(limit(LimitKind::XmlBytes, len, MAX_XML_BYTES));
        }
        selected.extend_from_slice(part);
        Ok(())
    };
    if let Some(layout) = layout {
        // The edit already located every direct worksheet child.
        for child in &layout.children {
            if child.name == b"oleObjects" {
                keep(&xml[child.span.clone()])?;
            }
        }
    } else {
        loop {
            let start = xml.len() - reader.get_ref().len();
            let event = reader.read_event().map_err(xml_error)?;
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if matches!(event, Event::Start(_)) {
                        reader.read_to_end(tag.name()).map_err(xml_error)?;
                    }
                    let part = &xml[start..xml.len() - reader.get_ref().len()];
                    if tag.local_name().as_ref() == b"oleObjects"
                        || (tag.local_name().as_ref() == b"AlternateContent"
                            && memchr::memmem::find(part, b"oleObjects").is_some())
                    {
                        keep(part)?;
                    }
                },
                Event::End(_) => break,
                Event::Eof => return Err(invalid("unterminated worksheet")),
                Event::Comment(_) => {},
                Event::Text(t) if t.as_ref().iter().all(u8::is_ascii_whitespace) => {},
                _ => return Err(invalid("unexpected worksheet content")),
            }
        }
        loop {
            match reader.read_event().map_err(xml_error)? {
                Event::Eof => break,
                Event::Comment(_) => {},
                Event::Text(t) if t.as_ref().iter().all(u8::is_ascii_whitespace) => {},
                _ => return Err(invalid("content after worksheet root")),
            }
        }
    }
    selected.extend_from_slice(b"</");
    selected.extend_from_slice(root.name().as_ref());
    selected.push(b'>');
    Ok(selected)
}

pub(in crate::ole_objects) fn objects(
    xml: &[u8],
    layout: Option<&WorksheetLayout>,
) -> Result<Option<OleObjects>> {
    let selected = project(xml, layout)?;
    let mut caps = Capabilities::ooxml_baseline();
    caps.understand_namespace(X14);
    let limits = Limits {
        max_input_bytes: MAX_XML_BYTES,
        max_output_bytes: MAX_XML_BYTES,
        max_depth: MAX_DEPTH,
        ..Default::default()
    };
    let processed = process_markup_compatibility(&selected, &caps, &limits)?.xml;
    let mut scan = Scan::new(processed.as_ref());
    let root = scan.root()?;
    let dialect = crate_conformance(&root)?;
    let mut found = None;
    while scan.child(dialect.sml(), &["oleObjects"])?.is_some() {
        if found.is_some() {
            return Err(invalid("worksheet has multiple oleObjects collections"));
        }
        let mut list = OleObjects::default();
        while let Some(tag) = scan.child(dialect.sml(), &["oleObject"])? {
            if list.objects.len() >= MAX_OBJECTS {
                return Err(limit(
                    LimitKind::Objects,
                    list.objects.len() + 1,
                    MAX_OBJECTS,
                ));
            }
            list.objects.push(scan.object(&tag, dialect)?);
        }
        validate_value(&list, false)?;
        found = Some(list);
    }
    Ok(found)
}

pub(in crate::ole_objects) fn conformance(xml: &[u8]) -> Result<OleObjectConformance> {
    crate_conformance(&Scan::new(xml).root()?)
}

struct Scan<'a> {
    reader: NsReader<&'a [u8]>,
    strings: usize,
    nodes: usize,
}

impl<'a> Scan<'a> {
    fn new(xml: &'a [u8]) -> Self {
        let mut reader = NsReader::from_reader(xml);
        reader.config_mut().expand_empty_elements = true;
        Self {
            reader,
            strings: 0,
            nodes: 0,
        }
    }
    fn root(&mut self) -> Result<Node> {
        loop {
            match self.reader.read_event().map_err(xml_error)? {
                Event::Start(tag) => {
                    return make_node(&self.reader, &tag, self.reader.decoder(), &mut self.strings);
                },
                Event::Decl(_) | Event::Comment(_) => {},
                Event::Text(t) if t.as_ref().iter().all(u8::is_ascii_whitespace) => {},
                _ => return Err(invalid("expected worksheet root")),
            }
        }
    }

    // Consume the next matching direct child or the parent's closing tag.
    fn child(&mut self, ns: &str, names: &[&str]) -> Result<Option<Node>> {
        loop {
            match self.reader.read_event().map_err(xml_error)? {
                Event::Start(tag) => {
                    self.nodes += 1;
                    if self.nodes > MAX_NODES {
                        return Err(limit(LimitKind::Nodes, self.nodes, MAX_NODES));
                    }
                    let node =
                        make_node(&self.reader, &tag, self.reader.decoder(), &mut self.strings)?;
                    if node.namespace == ns && names.contains(&node.name.as_str()) {
                        return Ok(Some(node));
                    }
                    self.reader.read_to_end(tag.name()).map_err(xml_error)?;
                },
                Event::End(_) => return Ok(None),
                Event::Comment(_) => {},
                Event::Text(t) if t.as_ref().iter().all(u8::is_ascii_whitespace) => {},
                _ => return Err(invalid("unexpected worksheet object markup")),
            }
        }
    }

    fn object(&mut self, tag: &Node, dialect: OleObjectConformance) -> Result<OleObject> {
        let mut properties = None;
        while let Some(p) = self.child(dialect.sml(), &["objectPr"])? {
            if properties.is_some() {
                return Err(invalid("oleObject has multiple objectPr elements"));
            }
            let boolean = |name| flag(&p, name);
            properties = Some(OleObjectProperties {
                preview_relationship_id: required(&p, dialect.rel(), "id")?.to_owned(),
                preview: None,
                default_size: boolean("defaultSize")?,
                print: boolean("print")?,
                disabled: boolean("disabled")?,
                ui_object: boolean("uiObject")?,
                auto_fill: boolean("autoFill")?,
                auto_line: boolean("autoLine")?,
                auto_pict: boolean("autoPict")?,
                dde: boolean("dde")?,
                macro_name: optional(&p, "", "macro").map(str::to_owned),
                alt_text: optional(&p, "", "altText").map(str::to_owned),
                anchor: self.anchor(dialect)?,
            });
        }
        Ok(OleObject {
            program_id: optional(tag, "", "progId").map(str::to_owned),
            data_or_view_aspect: optional(tag, "", "dvAspect").map(str::parse).transpose()?,
            link: optional(tag, "", "link").map(str::to_owned),
            update: optional(tag, "", "oleUpdate").map(str::parse).transpose()?,
            auto_load: flag(tag, "autoLoad")?,
            shape_id: required(tag, "", "shapeId")?
                .parse()
                .map_err(|_| invalid("invalid oleObject shapeId"))?,
            relationship_id: required(tag, dialect.rel(), "id")?.to_owned(),
            relationship_kind: OleObjectRelationshipKind::OleObject,
            target: None,
            properties,
        })
    }

    fn anchor(&mut self, dialect: OleObjectConformance) -> Result<OleObjectAnchor> {
        let Some(a) = self.child(dialect.sml(), &["anchor"])? else {
            return Err(invalid("missing object anchor"));
        };
        let mut from = None;
        let mut to = None;
        while let Some(marker) = self.child(dialect.sml(), &["from", "to"])? {
            let slot = if marker.name == "from" {
                &mut from
            } else {
                &mut to
            };
            if slot.replace(self.marker(dialect)?).is_some() {
                return Err(invalid("duplicate object anchor marker"));
            }
        }
        if self.child(dialect.sml(), &["anchor"])?.is_some() {
            return Err(invalid("duplicate object anchor"));
        }
        Ok(OleObjectAnchor {
            move_with_cells: flag(&a, "moveWithCells")?,
            size_with_cells: flag(&a, "sizeWithCells")?,
            from: from.ok_or_else(|| invalid("missing object start marker"))?,
            to: to.ok_or_else(|| invalid("missing object end marker"))?,
        })
    }

    fn marker(&mut self, dialect: OleObjectConformance) -> Result<OleObjectMarker> {
        let fields = ["col", "colOff", "row", "rowOff"];
        let mut values = [None; 4];
        let bad = || invalid("invalid or missing object marker coordinate");
        while let Some(node) = self.child(dialect.xdr(), &fields)? {
            let index = fields
                .iter()
                .position(|&k| k == node.name)
                .ok_or_else(bad)?;
            let mut text = String::new();
            loop {
                match self.reader.read_event().map_err(xml_error)? {
                    Event::Text(t) => text.push_str(&t.decode().map_err(xml_error)?),
                    Event::GeneralRef(r) => {
                        text.push_str(&crate::part_edit::entity(r.as_ref()).ok_or_else(bad)?)
                    },
                    Event::Comment(_) => {},
                    Event::End(_) => break,
                    _ => return Err(bad()),
                }
                if text.len() > super::MAX_STRING_BYTES {
                    return Err(bad());
                }
            }
            let value = text.trim().parse::<i64>().map_err(|_| bad())?;
            if values[index].replace(value).is_some() {
                return Err(bad());
            }
        }
        let [Some(col), Some(column_offset), Some(row), Some(row_offset)] = values else {
            return Err(bad());
        };
        Ok(OleObjectMarker {
            column: u32::try_from(col).map_err(|_| bad())?,
            column_offset,
            row: u32::try_from(row).map_err(|_| bad())?,
            row_offset,
        })
    }
}

fn flag(node: &Node, key: &str) -> Result<Option<bool>> {
    optional(node, "", key)
        .map(|v| parse_bool(v, key))
        .transpose()
}

// A control's Office 2010 choice and its bare fallback share one VML shape.
// Keep the physical span of the anchored branch, even if the drawing lists
// its shapes in a different order.
pub(in crate::ole_objects) struct Control {
    pub span: std::ops::Range<usize>,
    pub anchor: Option<OleObjectAnchor>,
    pub relationship: String,
}

pub(in crate::ole_objects) fn controls(
    xml: &[u8],
    rels: &litchi_opc::Relationships,
) -> Result<std::collections::HashMap<u32, Control>> {
    let mut scan = Scan::new(xml);
    let dialect = crate_conformance(&scan.root()?)?;
    let mut found = std::collections::HashMap::<u32, Control>::new();
    let bad = || invalid("ambiguous worksheet control");
    let mut depth = 1usize;
    while depth != 0 {
        let start = xml.len() - scan.reader.get_ref().len();
        match scan.reader.read_event().map_err(xml_error)? {
            Event::Start(t) => {
                let local = t.local_name();
                if depth == 1 && !matches!(local.as_ref(), b"controls" | b"AlternateContent") {
                    scan.reader.read_to_end(t.name()).map_err(xml_error)?;
                    continue;
                }
                scan.nodes += 1;
                if scan.nodes > MAX_NODES || depth >= MAX_DEPTH {
                    return Err(bad());
                }
                let node = make_node(&scan.reader, &t, scan.reader.decoder(), &mut scan.strings)?;
                if node.namespace == "http://schemas.openxmlformats.org/markup-compatibility/2006"
                    && matches!(
                        local.as_ref(),
                        b"AlternateContent" | b"Choice" | b"Fallback"
                    )
                    || node.namespace == dialect.sml() && node.name == "controls"
                {
                    depth += 1;
                    continue;
                }
                if node.namespace != dialect.sml() || node.name != "control" {
                    return Err(bad());
                }
                let id = required(&node, "", "shapeId")?.parse().map_err(|_| bad())?;
                let relationship = required(&node, dialect.rel(), "id")?;
                let rel = rels.get(relationship).ok_or_else(bad)?;
                if rel.is_external()
                    || !matches!(
                        rel.reltype().rsplit('/').next(),
                        Some("ctrlProp" | "control")
                    )
                {
                    return Err(bad());
                }
                let anchor = if scan.child(dialect.sml(), &["controlPr"])?.is_some() {
                    let anchor = scan.anchor(dialect)?;
                    if scan.child(dialect.sml(), &["controlPr"])?.is_some() {
                        return Err(bad());
                    }
                    Some(anchor)
                } else {
                    None
                };
                let span = start..xml.len() - scan.reader.get_ref().len();
                if let Some(other) = found.get_mut(&id) {
                    if other.relationship != relationship
                        || other.anchor.is_some() == anchor.is_some()
                    {
                        return Err(bad());
                    }
                    if anchor.is_some() {
                        other.span = span;
                        other.anchor = anchor;
                    }
                } else {
                    if found.len() >= crate::form_control::OwnerLimits::default().max_controls() {
                        return Err(bad());
                    }
                    found.insert(
                        id,
                        Control {
                            span,
                            anchor,
                            relationship: relationship.to_owned(),
                        },
                    );
                }
            },
            Event::End(_) => depth -= 1,
            Event::Comment(_) | Event::Text(_) => {},
            _ => return Err(bad()),
        }
    }
    Ok(found)
}

#[cfg(test)]
#[test]
fn bare_active_x_entries_each_own_their_worksheet_span() {
    let file = include_bytes!(
        "../../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/tdf111980_radioButtons.xlsx"
    );
    let book = crate::Package::from_bytes(file).unwrap();
    let part = book
        .opc()
        .get_part(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let controls = controls(part.blob(), part.rels()).unwrap();
    assert_eq!(controls.len(), 5);
    for (id, control) in controls {
        let body = std::str::from_utf8(&part.blob()[control.span]).unwrap();
        assert!(body.contains(&format!("shapeId=\"{id}\"")));
        assert_eq!(body.matches("<control ").count(), 1);
        assert!(control.anchor.is_none());
    }
}
