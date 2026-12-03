//! Workbook cache registration and worksheet-owned PivotTable parts.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};

use super::opc::{PartSpec, Rel};
use crate::Result;
use crate::error::invalid;
use crate::pivot::cache::{Definition, Records};
use crate::pivot::writer::{TableDefinition, TableLayout, write_pivot_table_with_layout};
use crate::pivot::{write_pivot_cache_definition, write_pivot_cache_records};

/// Pivot caches and worksheet views for a newly authored workbook.
/// Several views may use the same workbook cache ID.
#[derive(Default)]
pub struct PivotParts {
    caches: BTreeMap<u32, CacheParts>,
    tables: BTreeMap<usize, Vec<PartSpec>>,
    table_count: usize,
    max_xml_attributes: Option<usize>,
}

struct CacheParts {
    parts: Vec<PartSpec>,
    field_count: usize,
    referenced: bool,
    source_sheet: Option<String>,
}

impl PivotParts {
    /// Stage cache definitions and views under a per-part XML attribute limit.
    /// An over-budget part returns a typed limit error before registration.
    ///
    /// # Errors
    ///
    /// Returns an invalid-limit error above the XLSX publication ceiling.
    pub fn with_xml_attribute_limit(maximum: usize) -> Result<Self> {
        if maximum > crate::XML_ATTRIBUTE_CEILING {
            return Err(crate::Error::InvalidLimit {
                kind: crate::LimitKind::XmlAttributes,
                value: maximum as u64,
                maximum: crate::XML_ATTRIBUTE_CEILING as u64,
            });
        }
        Ok(Self {
            max_xml_attributes: Some(maximum),
            ..Self::default()
        })
    }

    /// Discard caches left without a successfully registered view.
    pub fn retain_referenced_caches(&mut self) {
        self.caches.retain(|_, cache| cache.referenced);
    }

    /// Register an in-workbook worksheet cache and its optional saved records. The writer assigns the
    /// records relationship and record count. Without records the cache will
    /// refresh from its source on load.
    ///
    /// # Errors
    ///
    /// Rejects duplicate cache IDs, invalid definitions, or records whose
    /// width or shared-item indexes disagree with the cache fields.
    pub fn add_cache(
        &mut self,
        id: u32,
        definition: Definition,
        records: Option<&Records>,
    ) -> Result<()> {
        self.add_worksheet_cache(id, definition, records, None)
    }

    /// Register a worksheet cache whose source belongs to another workbook.
    /// The target is an external URI reference, retained without resolving it.
    ///
    /// # Errors
    ///
    /// Rejects an empty target, an invalid cache definition or inconsistent records.
    pub fn add_external_cache(
        &mut self,
        id: u32,
        definition: Definition,
        records: Option<&Records>,
        target: &str,
    ) -> Result<()> {
        if target.is_empty() || target.chars().any(|c| c.is_control() || c == ' ') {
            return Err(invalid(
                "external PivotCache requires an encoded workbook URI",
            ));
        }
        self.add_worksheet_cache(id, definition, records, Some(target))
    }

    fn add_worksheet_cache(
        &mut self,
        id: u32,
        mut definition: Definition,
        records: Option<&Records>,
        target: Option<&str>,
    ) -> Result<()> {
        if self.caches.contains_key(&id) {
            return Err(invalid("duplicate workbook PivotCache ID"));
        }
        if definition.source_type != "worksheet"
            || definition.source_relationship_id.is_some()
            || definition.source_connection_id.is_some()
        {
            return Err(invalid(
                "PivotCache requires a worksheet source with writer-assigned relationships",
            ));
        }
        if definition.source_name.as_deref().is_none_or(str::is_empty)
            && (definition.source_ref.as_deref().is_none_or(str::is_empty)
                || definition
                    .source_worksheet
                    .as_deref()
                    .is_none_or(str::is_empty))
        {
            return Err(invalid(
                "worksheet PivotCache requires a defined name or a sheet and range",
            ));
        }
        let mut parts = Vec::new();
        let mut rels = Vec::new();
        definition.id = None;
        definition.save_data = records.is_some();
        if let Some(records) = records {
            for (column, field) in definition
                .cache_fields
                .iter_mut()
                .filter(|f| f.database_field)
                .enumerate()
            {
                if field.shared_items.is_empty()
                    && field.inline_value_types.is_none()
                    && !records.records.is_empty()
                {
                    let mut types = crate::pivot::cache::SharedItemTypes::default();
                    for row in &records.records {
                        if let Some(value) = row.values.get(column) {
                            types.include(value);
                        }
                    }
                    field.inline_value_types = Some(types);
                }
            }
            let database_fields: Vec<_> = definition
                .cache_fields
                .iter()
                .filter(|f| f.database_field)
                .collect();
            for row in &records.records {
                if row.values.len() != database_fields.len() {
                    return Err(invalid(
                        "PivotCache record width differs from its field count",
                    ));
                }
                for (value, field) in row.values.iter().zip(&database_fields) {
                    if let crate::pivot::cache::Item::Index(index) = value
                        && *index as usize >= field.shared_items.len()
                    {
                        return Err(invalid(
                            "PivotCache record index exceeds its field's shared items",
                        ));
                    }
                }
            }
            definition.record_count = Some(
                u32::try_from(records.records.len())
                    .map_err(|_| invalid("too many PivotCache records"))?,
            );
            let target = format!("pivotCacheRecords{id}.xml");
            parts.push(PartSpec {
                name: format!("/xl/pivotCache/{target}"),
                content_type: ct::SML_PIVOT_CACHE_RECORDS,
                data: write_pivot_cache_records(records)?.into_bytes(),
                rels: Vec::new(),
            });
            definition.id = Some("rId1".into());
            rels.push(internal("rId1".into(), rt::PIVOT_CACHE_RECORDS, target));
        } else {
            definition.refresh_on_load = true;
            definition.enable_refresh = true;
            definition.record_count = None;
        }
        if let Some(target) = target {
            // [MS-OI29500] 2.1.800: Office resolves worksheetSource/@r:id
            // to the external source workbook from the cache definition.
            definition.source_relationship_id = Some("rIdSource".into());
            rels.push(Rel {
                id: "rIdSource".into(),
                kind: rt::EXTERNAL_LINK_PATH,
                target: target.into(),
                external: true,
            });
        }
        parts.push(PartSpec {
            name: format!("/xl/pivotCache/pivotCacheDefinition{id}.xml"),
            content_type: ct::SML_PIVOT_CACHE_DEFINITION,
            data: checked_part(
                write_pivot_cache_definition(&definition)?,
                self.max_xml_attributes,
            )?,
            rels,
        });
        self.caches.insert(
            id,
            CacheParts {
                parts,
                field_count: definition.cache_fields.len(),
                referenced: false,
                source_sheet: definition.source_worksheet.filter(|_| target.is_none()),
            },
        );
        Ok(())
    }

    /// Attach a view of a registered cache to a zero-based worksheet.
    ///
    /// # Errors
    ///
    /// Rejects an unregistered cache ID or an invalid table definition.
    pub fn add_table(
        &mut self,
        sheet: usize,
        table: &TableDefinition<'_>,
        layout: &TableLayout<'_>,
    ) -> Result<()> {
        let id = table.cache_id;
        let cache = self
            .caches
            .get_mut(&id)
            .ok_or_else(|| invalid("PivotTable references an unregistered cache ID"))?;
        if table.name.is_empty() || table.pivot_fields.len() != cache.field_count {
            return Err(invalid(
                "PivotTable requires a name and one pivot field per cache field",
            ));
        }
        let real_axis_fields = table
            .row_fields
            .iter()
            .chain(table.col_fields)
            .filter(|field| field.x != crate::pivot::fields::AxisField::DATA_LAYOUT.x)
            .map(|field| field.x);
        if real_axis_fields
            .chain(table.page_fields.iter().map(|field| field.fld))
            .chain(table.data_fields.iter().map(|field| field.fld))
            .any(|ordinal| ordinal as usize >= cache.field_count)
        {
            return Err(invalid(
                "PivotTable axis or data field index exceeds the cache field count",
            ));
        }
        if table
            .pivot_fields
            .iter()
            .filter_map(|f| f.auto_sort_data_field)
            .any(|i| i as usize >= table.data_fields.len())
        {
            return Err(invalid(
                "PivotTable automatic sort refers to a missing data field",
            ));
        }
        let data = checked_part(
            write_pivot_table_with_layout(table, layout)?,
            self.max_xml_attributes,
        )?;
        cache.referenced = true;
        self.table_count += 1;
        self.tables.entry(sheet).or_default().push(PartSpec {
            name: format!("/xl/pivotTables/pivotTable{}.xml", self.table_count),
            content_type: ct::SML_PIVOT_TABLE,
            data,
            rels: vec![internal(
                "rId1".into(),
                rt::PIVOT_CACHE_DEFINITION,
                format!("../pivotCache/pivotCacheDefinition{id}.xml"),
            )],
        });
        Ok(())
    }

    pub(super) fn take_tables(
        &mut self,
        sheet: usize,
        parts: &mut Vec<PartSpec>,
        rels: &mut Vec<Rel>,
    ) {
        for table in self.tables.remove(&sheet).into_iter().flatten() {
            // The worksheet owns each table through an implicit relationship.
            let target = table.name.trim_start_matches("/xl/");
            rels.push(internal(
                format!("rId{}", rels.len() + 1),
                rt::PIVOT_TABLE,
                format!("../{target}"),
            ));
            parts.push(table);
        }
    }

    pub(super) fn finish(
        self,
        workbook: &super::Workbook,
        parts: &mut Vec<PartSpec>,
        rels: &mut Vec<Rel>,
    ) -> std::io::Result<String> {
        if !self.tables.is_empty() {
            return Err(std::io::Error::other(
                "PivotTable refers to a missing worksheet",
            ));
        }
        let mut xml = String::new();
        if !self.caches.is_empty() {
            xml.push_str("<pivotCaches>");
            for (id, cache) in self.caches {
                if let Some(sheet) = cache.source_sheet
                    && !workbook.sheets.iter().any(|s| s.name == sheet)
                {
                    return Err(std::io::Error::other(
                        "PivotCache source worksheet is missing",
                    ));
                }
                let rid = format!("rId{}", rels.len() + 1);
                let _ = write!(xml, r#"<pivotCache cacheId="{id}" r:id="{rid}"/>"#);
                rels.push(internal(
                    rid,
                    rt::PIVOT_CACHE_DEFINITION,
                    format!("pivotCache/pivotCacheDefinition{id}.xml"),
                ));
                parts.extend(cache.parts);
            }
            xml.push_str("</pivotCaches>");
        }
        Ok(xml)
    }
}

// The complete definition or view is still private at this point. Count its
// actual attributes before assigning a part name, ID or relationship.
fn checked_part(xml: String, maximum: Option<usize>) -> Result<Vec<u8>> {
    // Even a one-letter attribute with an empty value occupies five bytes.
    if let Some(maximum) = maximum.filter(|&n| xml.len() / 5 > n) {
        let mut reader = quick_xml::Reader::from_str(&xml);
        let mut attributes = 0;
        loop {
            match reader
                .read_event()
                .map_err(|e| invalid(format!("invalid PivotTable part XML: {e}")))?
            {
                quick_xml::events::Event::Start(tag) | quick_xml::events::Event::Empty(tag) => {
                    attributes += tag.unchecked_attributes().count();
                },
                quick_xml::events::Event::Eof => break,
                _ => {},
            }
        }
        if attributes > maximum {
            return Err(crate::Error::limit(
                crate::LimitKind::XmlAttributes,
                attributes,
                maximum,
            ));
        }
    }
    Ok(xml.into_bytes())
}

fn internal(id: String, kind: &'static str, target: String) -> Rel {
    Rel {
        id,
        kind,
        target,
        external: false,
    }
}
