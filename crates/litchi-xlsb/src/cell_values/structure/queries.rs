//! Workbook connections used by worksheet queries and query-backed tables.

mod maps;

use super::{Error, HashSet, PackURI, Records, Result, Workbook, children, kind};
use crate::package::connections::{Properties, SourceType, package};
use litchi_opc::OpcPackage;
use std::collections::HashMap;

pub(super) const QUERY_TYPE: &str = "application/vnd.ms-excel.queryTable";

fn unresolved() -> Error {
    children::unsupported(
        "a query's connection cannot be updated safely. Delete the query in Excel before removing the sheet",
    )
}

const BEGIN_QSI: u16 = 0x01bf;
const QUERY_CONNECTION: usize = 6;
const LIST_CONNECTION: usize = 60;
const EXT_CONNECTION_ID: usize = 18;

fn field(payload: &[u8], at: usize) -> Result<u32> {
    payload
        .get(at..at + 4)
        .and_then(|b| b.try_into().ok())
        .map(u32::from_le_bytes)
        .ok_or_else(unresolved)
}

// Both BrtBeginQsi and BrtBeginList can bind directly to a connection.
// Keep the field position with the ID for the final remapping.
fn binding(data: &[u8], table: bool, limits: crate::raw::Limits) -> Result<(u32, usize)> {
    let (record, offset) = if table {
        (kind::BEGIN_LIST.get(), LIST_CONNECTION)
    } else {
        (BEGIN_QSI, QUERY_CONNECTION)
    };
    let mut records = Records::new(data, limits);
    while let Some(item) = records.next() {
        let item = item?;
        if item.kind().get() == record {
            let id = field(item.payload(), offset)?;
            return Ok((id, records.offset() - item.len() + offset));
        }
        if item.kind() != kind::AC_BEGIN || !children::layout(&mut records)? {
            break;
        }
    }
    Err(unresolved())
}

/// An ordinary import loses its connection after the last use. Power
/// Query keeps its workbook connection even after the output disappears.
pub(super) fn prune(
    book: &Workbook,
    package: &mut OpcPackage,
    workbook: &PackURI,
    removed: &HashSet<PackURI>,
) -> Result<()> {
    let limits = book.raw_limits_value();
    let mut deleted = HashSet::new();
    // The graph already excludes parts with surviving owners. Query
    // tables can be children of either a worksheet or a ListObject.
    for uri in removed {
        if book
            .package
            .part_metadata(uri)
            .is_some_and(|part| part.content_type() == QUERY_TYPE)
        {
            let (id, _) = binding(book.package.get_part(uri)?.blob(), false, limits)?;
            deleted.insert(id);
        }
    }
    if deleted.is_empty() {
        return Ok(());
    }
    let sources = book.connections().ok_or_else(unresolved)?;
    let mut map = HashMap::new();
    for source in &sources.connections {
        if map
            .insert(source.connection_id, source.connection_id)
            .is_some()
        {
            return Err(unresolved());
        }
        if let Properties::Database(db) = &source.properties
            && db.connection_string.split(';').any(|part| {
                part.split_once('=').is_some_and(|(key, value)| {
                    key.trim().eq_ignore_ascii_case("Provider")
                        && value
                            .trim()
                            .trim_matches('"')
                            .eq_ignore_ascii_case("Microsoft.Mashup.OleDb.1")
                })
            })
        {
            deleted.remove(&source.connection_id);
        }
    }
    if !deleted.iter().all(|id| map.contains_key(id)) {
        return Err(unresolved());
    }
    if deleted.is_empty() {
        return Ok(());
    }
    let bindings = maps::Bindings::read(package, &mut deleted, &map)?;
    let mut names = HashSet::new();
    let mut uses = Vec::new();
    let mut connections = None;
    for part in package.iter_parts() {
        let ty = part.content_type();
        if ty.eq_ignore_ascii_case(package::CONNECTIONS_CONTENT_TYPE) {
            connections = Some(part.partname().clone());
        }
        if part.partname() == workbook
            || ty.eq_ignore_ascii_case(crate::volatile_dependencies::CONTENT_TYPE)
        {
            named_sources(
                package.get_part(part.partname())?.blob(),
                limits,
                &mut names,
            )?;
        }
        let table = ty.eq_ignore_ascii_case(children::TABLE);
        if ty.eq_ignore_ascii_case(maps::SINGLE_CELLS) {
            let mut fields = Vec::new();
            maps::single_cells(
                package.get_part(part.partname())?.blob(),
                limits,
                &mut deleted,
                &mut fields,
            )?;
            if !fields.is_empty() {
                uses.push((part.partname().clone(), fields));
            }
        } else if table || ty.eq_ignore_ascii_case(QUERY_TYPE) {
            let (id, at) = binding(package.get_part(part.partname())?.blob(), table, limits)?;
            if table && id == 0 {
                continue;
            }
            deleted.remove(&id);
            uses.push((part.partname().clone(), vec![(id, at)]));
        }
    }
    if deleted.is_empty() {
        return Ok(());
    }
    if !names.is_empty() {
        for source in &sources.connections {
            if names.contains(&source.name.to_lowercase()) {
                deleted.remove(&source.connection_id);
            }
        }
        if deleted.is_empty() {
            return Ok(());
        }
    }
    if sources.connections.iter().any(|c| {
        deleted.contains(&c.connection_id)
            && !matches!(
                c.source_type,
                SourceType::Text | SourceType::Odbc | SourceType::OleDb | SourceType::Web
            )
    }) {
        return Err(unresolved());
    }
    if deleted.len() == map.len() && uses.is_empty() {
        package::remove_from_workbook(package, workbook)?;
        return Ok(());
    }
    let name = connections.ok_or_else(unresolved)?;
    let output = compact(package.get_part(&name)?.blob(), limits, &deleted, &mut map)?;
    package.get_part_mut(&name)?.set_blob(output);
    if let Some(bindings) = bindings {
        bindings.rebase(package, &map)?;
    }
    for (uri, fields) in uses {
        let source = package.get_part(&uri)?.blob();
        let mut output = None;
        for (old, at) in fields {
            let new = *map.get(&old).ok_or_else(unresolved)?;
            if new != old {
                let bytes = output.get_or_insert_with(|| source.to_vec());
                bytes[at..at + 4].copy_from_slice(&new.to_le_bytes());
            }
        }
        if let Some(bytes) = output {
            package.get_part_mut(&uri)?.set_blob(bytes);
        }
    }
    Ok(())
}

// Model tables and volatile cube topics use stable connection names.
// An RTD topic's first string is a server identifier instead.
fn named_sources(
    bytes: &[u8],
    limits: crate::raw::Limits,
    names: &mut HashSet<String>,
) -> Result<()> {
    let mut cube = false;
    for item in Records::new(bytes, limits) {
        let record = item?;
        let mut cursor = crate::raw::Cursor::new(record.payload(), "named connection", limits);
        match record.kind() {
            kind::BEGIN_VOL_TYPE => cube = cursor.read_u32()? & 1 != 0,
            kind::BEGIN_VOL_MAIN if cube => {
                names.insert(cursor.read_wide_string()?.to_lowercase());
            },
            kind::MODEL_TABLE => {
                // BrtModelTable has a future record header, ID, table name and connection.
                cursor.skip(4)?;
                cursor.read_wide_string()?;
                cursor.read_wide_string()?;
                names.insert(cursor.read_wide_string()?.to_lowercase());
            },
            _ => {},
        }
    }
    Ok(())
}

fn compact(
    bytes: &[u8],
    limits: crate::raw::Limits,
    deleted: &HashSet<u32>,
    map: &mut HashMap<u32, u32>,
) -> Result<Vec<u8>> {
    let mut records = Records::new(bytes, limits);
    let mut output = Vec::with_capacity(bytes.len());
    let mut start = 0;
    let mut next = 0u32;
    let mut id = None;
    // Each connection includes its preceding optional BrtUid collection.
    // Keep every byte except the rebased ID and the discarded collection.
    while let Some(item) = records.next() {
        let item = item?;
        match item.kind() {
            kind::BEGIN_EXT_CONNECTIONS => {
                start = records.offset();
                output.extend_from_slice(&bytes[..start]);
            },
            kind::BEGIN_EXT_CONNECTION => {
                let at = records.offset() - item.len() + EXT_CONNECTION_ID;
                let old = field(item.payload(), EXT_CONNECTION_ID)?;
                id = Some((old, at));
            },
            kind::END_EXT_CONNECTION => {
                let (old, at) = id.take().ok_or_else(unresolved)?;
                if !deleted.contains(&old) {
                    next += 1;
                    *map.get_mut(&old).ok_or_else(unresolved)? = next;
                    output.extend_from_slice(&bytes[start..at]);
                    output.extend_from_slice(&next.to_le_bytes());
                    output.extend_from_slice(&bytes[at + 4..records.offset()]);
                }
                start = records.offset();
            },
            _ => {},
        }
    }
    output.extend_from_slice(&bytes[start..]);
    Ok(output)
}
