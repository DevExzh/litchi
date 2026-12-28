//! Worksheet controls and their workbook-level bindings.
use crate::error::{Result, malformed};
use crate::pivot::reader::reports::attribute;
use crate::sheet::key;
use crate::slicer_cache::SLICER_CACHE_RELATIONSHIP_TYPE;
use litchi_opc::{PackURI, Relationships};
use quick_xml::{NsReader, events::Event, name::ResolveResult};
use std::{collections::HashMap, sync::Arc};

/// The cache information shared by slicers on a sheet.
#[derive(Debug, Default)]
pub struct Binding {
    pub field: String,
    /// Present for a cache connected to a single report.
    pub pivot_table: Option<String>,
    tab: Option<u32>,
    pub(crate) connected: bool,
    pub(crate) table: bool,
    pub(crate) table_id: Option<u32>,
    pub pivot_cache_id: Option<u32>,
    pub item_count: Option<u32>,
    /// All the buttons in a tabular cache are selected.
    pub all_selected: bool,
}

/// A slicer view with its optional cache and frame.
#[derive(Debug)]
pub struct Control {
    pub view: super::Slicer,
    pub binding: Option<Arc<Binding>>,
    pub position: Option<crate::Address>,
    /// Can be added to a new copy of the report on this sheet.
    pub recreatable: bool,
}

/// A change to the presentation of a slicer. Omitted properties are preserved.
#[derive(Debug, Default)]
pub struct Change {
    pub name: Option<String>,
    pub caption: Option<String>,
    pub column_count: Option<u32>,
    pub row_height: Option<u32>,
    pub style: Option<String>,
    pub position: Option<crate::Address>,
    /// Can be added to a new copy of the report on this sheet.
    pub recreatable: bool,
}

// Cache data may contain millions of item labels. Read only the attributes
// needed by the sheet and share the result between views of the same cache.
pub(crate) fn binding(xml: &[u8], target: Option<(u32, &str)>) -> Result<(String, Binding)> {
    let mut reader = NsReader::from_reader(xml);
    let mut name = String::new();
    let mut value = Binding::default();
    let mut pivots = 0;
    loop {
        let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
        if let Event::Start(tag) | Event::Empty(tag) = &event
            && tag.local_name().as_ref() == b"tableSlicerCache"
        {
            let table = matches!(&ns,ResolveResult::Bound(n) if n.as_ref()==b"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main");
            if table || matches!(ns, ResolveResult::Unknown(_) | ResolveResult::Unbound) {
                value.table |= table;
                value.table_id = attribute(tag, b"tableId").and_then(|s| s.parse().ok());
            }
        }
        if !matches!(event, Event::Eof)
            && !matches!(ns,ResolveResult::Bound(n) if n.as_ref()==crate::slicer_cache::X14.as_bytes())
        {
            continue;
        }
        match event {
            Event::Start(tag) | Event::Empty(tag) => match tag.local_name().as_ref() {
                b"slicerCacheDefinition" => {
                    name = attribute(&tag, b"name").unwrap_or_default();
                    value.field = attribute(&tag, b"sourceName").unwrap_or_default();
                },
                b"pivotTable" => {
                    pivots += 1;
                    let tab = attribute(&tag, b"tabId").and_then(|v| v.parse().ok());
                    value.tab = tab;
                    value.pivot_table = attribute(&tag, b"name");
                    if let Some((id, name)) = target {
                        value.connected |= tab == Some(id)
                            && value
                                .pivot_table
                                .as_ref()
                                .is_some_and(|p| crate::sheet::equivalent(p, name));
                    }
                },
                b"tabular" => {
                    value.pivot_cache_id =
                        attribute(&tag, b"pivotCacheId").and_then(|id| id.parse().ok());
                    value.item_count = Some(0);
                    value.all_selected = true;
                },
                b"i" => {
                    let Some(n) = &mut value.item_count else {
                        continue;
                    };
                    *n += 1;
                    value.all_selected &=
                        matches!(attribute(&tag, b"s").as_deref(), Some("1" | "true"));
                },
                _ => {},
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if pivots != 1 {
        value.pivot_table = None;
    }
    Ok((name, value))
}

type PartReader<'a> = dyn Fn(&PackURI, &mut dyn FnMut(&[u8]) -> Result<()>) -> Result<()> + 'a;

// A damaged optional part should lose only the properties it supplies.
// Keep cancellation, I/O failures and resource limits visible.
fn optional(result: Result<()>) -> Result<()> {
    use crate::Error;
    match result {
        Err(
            Error::Package(litchi_opc::OpcError::PartNotFound(_))
            | Error::Invalid(_)
            | Error::Xml(litchi_ooxml_common::XmlError::Malformed(_)),
        ) => Ok(()),
        other => other,
    }
}

pub(crate) fn controls(
    views: Vec<super::Slicer>,
    tab: u32,
    workbook: &Relationships,
    sheet: &Relationships,
    read: &PartReader<'_>,
) -> Result<Vec<Control>> {
    let mut bindings = HashMap::new();
    let mut positions = HashMap::new();
    for rel in workbook
        .iter()
        .filter(|r| r.reltype() == SLICER_CACHE_RELATIONSHIP_TYPE && !r.is_external())
    {
        let Ok(uri) = rel.target_partname() else {
            continue;
        };
        optional(read(&uri, &mut |xml| {
            let (name, b) = binding(xml, None)?;
            bindings.insert(key(&name), Arc::new(b));
            Ok(())
        }))?;
    }
    if let Ok(Some(uri)) = litchi_spreadsheet_drawing::objects::drawing_of(sheet) {
        optional(read(&uri, &mut |xml| {
            positions = crate::pivot::positions(xml)?;
            Ok(())
        }))?;
    }
    Ok(views
        .into_iter()
        .map(|view| {
            let frame = positions.remove(&view.name);
            let binding = bindings.get(&key(&view.cache)).cloned();
            Control {
                position: frame.map(|(at, _)| at),
                recreatable: frame.is_some_and(|(_, standard)| standard)
                    && binding.as_ref().is_some_and(|b| {
                        b.tab == Some(tab) && b.pivot_table.is_some() && b.all_selected
                    })
                    && view.can_create(),
                binding,
                view,
            }
        })
        .collect())
}
