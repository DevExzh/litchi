use litchi_xls::{ConsolidationSource, PivotCache, PivotCacheItem, PivotSourceType};
use litchi_xlsx::authoring::PivotParts;
use litchi_xlsx::pivot::cache::{CacheRecord, Definition, Field, Item, Records, SharedItemTypes};

use super::{Mapped, Reader, unsupported};
use crate::error::Result;
use crate::report::{Reason, TargetLimit};
use crate::sheet::formula::{Expr, SheetScope, Target};
use crate::sheet::model::{BuiltinName, DefinedName, NameScope, Range, SheetKind, Workbook};

pub(super) fn source(
    reader: &Reader,
    workbook: &Workbook,
    table: &litchi_xls::PivotTable,
) -> Mapped<(Definition, Option<String>)> {
    let source = reader
        .pivot_cache_source(table.cache_index())
        .map_err(|_| unsupported("malformed PivotCache source descriptor"))?
        .ok_or_else(|| unsupported("missing PivotCache source descriptor"))?;
    match source.source_type {
        PivotSourceType::Worksheet => {},
        PivotSourceType::External => return Err(unsupported("external or OLAP PivotCache")),
        PivotSourceType::Consolidation => return Err(unsupported("multiple consolidation ranges")),
        PivotSourceType::Scenario => return Err(unsupported("scenario PivotCache")),
        PivotSourceType::Unknown(_) => return Err(unsupported("unknown PivotCache source type")),
    }
    let mut definition = Definition {
        background_query: false,
        ..Definition::default()
    };
    let mut external_target = None;
    match &source.reference {
        Some(ConsolidationSource::CellRange { range, file }) => {
            definition.source_worksheet = Some(if file.is_external() {
                let (target, sheet_name) = super::external::range_source(file.encoded_path())?;
                external_target = Some(target);
                sheet_name.to_owned()
            } else {
                workbook.sheets[local_sheet(workbook, file)?].name.clone()
            });
            definition.source_ref = Some(
                Range::new(
                    range.first_row().into(),
                    range.first_column().into(),
                    range.last_row().into(),
                    range.last_column().into(),
                )
                .text(),
            );
        },
        Some(ConsolidationSource::DefinedName { name, file }) => {
            external_target = use_name(&mut definition, workbook, name, None, file.as_ref())?;
        },
        Some(ConsolidationSource::BuiltInName { name, file }) => {
            let builtin = BuiltinName::ALL
                .get(usize::from(name.code()))
                .copied()
                .ok_or_else(|| unsupported("unknown built-in pivot source name"))?;
            let spelling = format!("_xlnm.{}", builtin.name());
            external_target = use_name(
                &mut definition,
                workbook,
                &spelling,
                Some(builtin),
                file.as_ref(),
            )?;
        },
        None => return Err(unsupported("worksheet cache has no source reference")),
    }
    Ok((definition, external_target))
}

fn local_sheet(workbook: &Workbook, file: &litchi_xls::ConsolidationFile) -> Mapped<usize> {
    let name = file
        .encoded_path()
        .strip_prefix('\u{2}')
        .ok_or_else(|| unsupported("invalid local cache worksheet reference"))?;
    workbook
        .sheets
        .iter()
        .position(|s| s.kind == SheetKind::Worksheet && s.name.eq_ignore_ascii_case(name))
        .ok_or_else(|| unsupported("source worksheet is missing"))
}

fn use_name(
    definition: &mut Definition,
    workbook: &Workbook,
    spelling: &str,
    builtin: Option<BuiltinName>,
    file: Option<&litchi_xls::ConsolidationFile>,
) -> Mapped<Option<String>> {
    if let Some(file) = file.filter(|f| f.is_external()) {
        let (target, sheet_name) = super::external::source(file.encoded_path())?;
        definition.source_worksheet = sheet_name.map(str::to_owned);
        definition.source_name = Some(spelling.to_owned());
        return Ok(Some(target));
    }
    let index = file.map(|file| local_sheet(workbook, file)).transpose()?;
    let scope = index.map_or(NameScope::Workbook, NameScope::Sheet);
    let mut table = litchi_sheet::names::NameTable::default();
    for (ordinal, entry) in workbook.names.iter().enumerate() {
        table.push_binding(entry.binding(ordinal));
    }
    let identity = litchi_sheet::names::NameBinding::new(0, scope, builtin, spelling.into());
    let resolved = table
        .equivalent(&identity, scope)
        .and_then(|binding| workbook.names.get(binding.ordinal))
        .filter(|name| name.formula.is_some())
        .ok_or_else(|| {
            unsupported("cache source defined name is missing from the target workbook")
        })?;
    if !is_internal_range(workbook, resolved) {
        return Err(unsupported(
            "cache source name does not resolve to a single internal worksheet range",
        ));
    }
    definition.source_worksheet = index.map(|i| workbook.sheets[i].name.clone());
    definition.source_name = Some(if builtin.is_some() {
        spelling.to_owned()
    } else {
        resolved.name.clone()
    });
    Ok(None)
}

fn is_internal_range(workbook: &Workbook, name: &DefinedName) -> bool {
    let Some(Expr::Reference(reference)) = &name.formula else {
        return false;
    };
    if name.function || reference.target == Target::Error {
        return false;
    }
    match &reference.scope {
        SheetScope::Sheet(sheet) => workbook
            .sheets
            .iter()
            .any(|s| s.kind == SheetKind::Worksheet && s.name.eq_ignore_ascii_case(sheet)),
        SheetScope::Local => matches!(name.scope, NameScope::Sheet(_)),
        _ => false,
    }
}

pub(super) fn add(
    reader: &Reader,
    table: &litchi_xls::PivotTable,
    source: Definition,
    external: Option<&str>,
    parts: &mut PivotParts,
    maximum: usize,
) -> Result<Mapped<Option<Reason>>> {
    let Ok(cache) = reader.pivot_cache_for_table(table) else {
        return Ok(Err(unsupported("unreadable linked PivotCache")));
    };
    let definition = match definition(cache, table, source) {
        Ok(definition) => definition,
        Err(reason) => return Ok(Err(reason)),
    };
    let index = table.cache_index();
    let (records, loss) = match saved_records(cache, index, maximum) {
        Ok(records) => (records, None),
        Err(reason @ Reason::PivotCacheRecordsAttributeLimit { .. }) if external.is_none() => {
            (None, Some(reason))
        },
        Err(reason) => return Ok(Err(reason)),
    };
    let id = u32::from(index) + 1;
    let result = match external {
        Some(target) => parts.add_external_cache(id, definition, records.as_ref(), target),
        None => parts.add_cache(id, definition, records.as_ref()),
    };
    Ok(super::register(result, TargetLimit::PivotCacheDefinitionAttributes)?.map(|()| loss))
}

fn definition(
    cache: &PivotCache,
    table: &litchi_xls::PivotTable,
    mut definition: Definition,
) -> Mapped<Definition> {
    if !cache.calculated_items().is_empty() {
        return Err(unsupported("calculated PivotCache items"));
    }
    definition.refresh_on_load = cache.flags() & 4 != 0;
    let mut database_column = 0;
    for (field, view_field) in cache.fields().iter().zip(&table.fields) {
        if field.grouping().is_some() || field.group_parent().is_some() {
            return Err(unsupported("grouped PivotCache field"));
        }
        let mut expr = field
            .formula_expression(cache)
            .map_err(|_| unsupported("unsupported calculated PivotCache field formula"))?;
        if expr.is_none()
            && (field.flags() & 0x8000 != 0
                || view_field
                    .extension
                    .as_ref()
                    .is_some_and(|ext| ext.flags & (1 << 13) != 0))
        {
            return Err(unsupported("calculated PivotTable field has no formula"));
        }
        let formula = expr.as_mut().map(|expr| {
            expr.walk_mut(&mut |node| {
                if let Expr::Name(name) = node {
                    name.name = format!("'{}'", name.name.replace('\'', "''"));
                }
            });
            crate::sheet::formula::text::print(expr)
        });
        if field.name().is_empty() {
            return Err(unsupported("empty PivotCache field name"));
        }
        let mut inline_value_types = None;
        if formula.is_none() {
            if field.items().is_empty() {
                inline_value_types = inline_types(cache, field, database_column);
            }
            database_column += 1;
        }
        let shared_items = field.items().iter().map(item).collect::<Mapped<_>>()?;
        definition.cache_fields.push(Field {
            name: field.name().into(),
            database_field: formula.is_none(),
            formula,
            shared_items,
            inline_value_types,
            ..Default::default()
        });
    }
    if definition.cache_fields.is_empty() {
        return Err(unsupported("cache has no fields"));
    }
    Ok(definition)
}

fn inline_types(
    cache: &PivotCache,
    field: &litchi_xls::PivotCacheField,
    column: usize,
) -> Option<SharedItemTypes> {
    let mut types = SharedItemTypes::default();
    if cache.rows().is_empty() {
        // [MS-XLS] 2.4.283: without saved rows SXFDB still declares numeric,
        // date and text fields. fTextEtcField is ignored when fNumField is set.
        let flags = field.flags();
        types.number = flags & 0x20 != 0;
        types.date = flags & 0x800 != 0;
        types.text = !types.number && flags & 0x80 != 0;
        return (types.number || types.date || types.text).then_some(types);
    }
    for row in cache.rows() {
        match row.get(column)? {
            PivotCacheItem::Number(n) => types.include_number(*n),
            PivotCacheItem::String(s) => types.include_string(s),
            PivotCacheItem::Boolean(_) | PivotCacheItem::Error(_) => types.text = true,
            PivotCacheItem::DateTime(_) => types.date = true,
            PivotCacheItem::Empty => types.blank = true,
        }
    }
    Some(types)
}

fn saved_records(cache: &PivotCache, cache_index: u16, maximum: usize) -> Mapped<Option<Records>> {
    if !cache.has_saved_records() {
        return Ok(None);
    }
    let database_fields: Vec<_> = cache
        .fields()
        .iter()
        .filter(|field| field.formula_records().is_empty())
        .collect();
    // The records writer emits xmlns and count on the root, no row attributes,
    // and one v per value except an inline <m/>. A shared blank is an <x v="…"/>.
    let mut required = 2;
    for row in cache.rows() {
        if row.len() != database_fields.len() {
            return Err(unsupported("cache row width differs from field count"));
        }
        required += row
            .iter()
            .zip(&database_fields)
            .filter(|(value, field)| {
                !field.items().is_empty() || !matches!(value, PivotCacheItem::Empty)
            })
            .count();
    }
    if required > maximum {
        return Err(Reason::PivotCacheRecordsAttributeLimit {
            cache_index,
            required,
            maximum,
        });
    }

    let mut records = Records::default();
    for (index, row) in cache.rows().iter().enumerate() {
        let mut ordinals = cache.row_shared_indices(index).unwrap_or_default().iter();
        let mut values = Vec::with_capacity(row.len());
        for (value, field) in row.iter().zip(&database_fields) {
            values.push(if field.items().is_empty() {
                item(value)?
            } else {
                let ordinal = ordinals
                    .next()
                    .ok_or_else(|| unsupported("incomplete cache record indices"))?;
                Item::Index(u32::from(*ordinal))
            });
        }
        records.records.push(CacheRecord { values });
    }
    Ok(Some(records))
}

fn item(value: &PivotCacheItem) -> Mapped<Item> {
    use litchi_xls::PivotCacheError as E;
    Ok(match value {
        PivotCacheItem::String(s) => Item::String(s.clone()),
        PivotCacheItem::Number(n) => Item::Number(*n),
        PivotCacheItem::Boolean(b) => Item::Boolean(*b),
        PivotCacheItem::Error(e) => Item::Error(
            match e {
                E::Null => "#NULL!",
                E::DivisionByZero => "#DIV/0!",
                E::Value => "#VALUE!",
                E::Reference => "#REF!",
                E::Name => "#NAME?",
                E::Number => "#NUM!",
                E::NotAvailable => "#N/A",
            }
            .into(),
        ),
        PivotCacheItem::DateTime(d) => {
            if d.day() == 0 || (d.year(), d.month(), d.day()) == (1900, 2, 29) {
                return Err(unsupported(
                    "BIFF cache date has no Gregorian calendar equivalent",
                ));
            }
            Item::DateTime(format!(
                "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}",
                d.year(),
                d.month(),
                d.day(),
                d.hour(),
                d.minute(),
                d.second()
            ))
        },
        PivotCacheItem::Empty => Item::Missing,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::sheet::model::Sheet;
    use litchi_sheet::formula::{CellRef, Reference};

    #[test]
    fn record_budget_distinguishes_inline_and_shared_blanks() {
        fn record(bytes: &mut Vec<u8>, kind: u16, data: &[u8]) {
            bytes.extend_from_slice(&kind.to_le_bytes());
            bytes.extend_from_slice(&(data.len() as u16).to_le_bytes());
            bytes.extend_from_slice(data);
        }
        let mut bytes = Vec::new();
        let mut header = [0; 20];
        header[..4].copy_from_slice(&2u32.to_le_bytes());
        header[4..8].copy_from_slice(&[1, 0, 1, 0]); // stream ID and saved-data flag
        header[10..14].copy_from_slice(&[2, 0, 2, 0]); // two database fields
        record(&mut bytes, 0xc6, &header);
        for (name, shared) in [(b'A', true), (b'B', false)] {
            let mut field = vec![0; 14];
            field[0] = u8::from(shared);
            field[12] = u8::from(shared);
            field.extend_from_slice(&[1, 0, 0, name]);
            record(&mut bytes, 0xc7, &field);
            record(&mut bytes, 0x1bb, &[0, 0]);
            if shared {
                record(&mut bytes, 0xcf, &[]);
            }
        }
        record(&mut bytes, 0xc8, &[0]);
        record(&mut bytes, 0xcf, &[]);
        record(&mut bytes, 0xc8, &[0]);
        record(&mut bytes, 0xc9, &2.5f64.to_le_bytes());
        record(&mut bytes, 0xa, &[]);
        let cache = litchi_xls::pivot_table::parse_pivot_cache_stream(&bytes).unwrap();
        let types = inline_types(&cache, &cache.fields()[1], 1).unwrap();
        assert!(types.blank && types.number && !types.integer && !types.text);
        let saved = saved_records(&cache, 0, 5).unwrap().unwrap();
        let emitted = litchi_xlsx::pivot::write_pivot_cache_records(&saved).unwrap();
        let audit =
            xml_minifier::audit::verify_authored(emitted.as_bytes(), Default::default()).unwrap();
        assert_eq!(audit.attributes(), 5);
        assert_eq!(
            saved_records(&cache, 0, 4).unwrap_err(),
            Reason::PivotCacheRecordsAttributeLimit {
                cache_index: 0,
                required: 5,
                maximum: 4
            }
        );
    }

    #[test]
    fn named_cache_ranges_require_an_internal_worksheet() {
        let mut workbook = Workbook::default();
        workbook.sheets.push(Sheet::new("Data"));
        let start = CellRef::new(0, 0, true, true);
        let end = CellRef::new(4, 2, true, true);
        let name = |sheet_scope, name_scope| DefinedName {
            name: "Source".into(),
            builtin: None,
            scope: name_scope,
            hidden: false,
            function: false,
            comment: None,
            formula: Some(Expr::Reference(Reference {
                scope: sheet_scope,
                target: Target::Area(start, end),
            })),
        };
        assert!(is_internal_range(
            &workbook,
            &name(SheetScope::Sheet("Data".into()), NameScope::Workbook)
        ));
        assert!(is_internal_range(
            &workbook,
            &name(SheetScope::Local, NameScope::Sheet(0))
        ));
        assert!(!is_internal_range(
            &workbook,
            &name(SheetScope::Local, NameScope::Workbook)
        ));
        assert!(!is_internal_range(
            &workbook,
            &name(
                SheetScope::External {
                    book: 1,
                    first: Some("Data".into()),
                    last: None
                },
                NameScope::Workbook
            )
        ));
    }
}
