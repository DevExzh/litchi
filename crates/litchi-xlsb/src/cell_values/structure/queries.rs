//! Workbook connections used by worksheet queries and query-backed tables.

mod maps;

use super::{Error, HashSet, PackURI, Records, Result, Workbook, children, kind};
use crate::package::connections::{ParameterType, Properties, SourceType, package};
use litchi_opc::OpcPackage;
use std::collections::HashMap;

pub(super) const QUERY_TYPE: &str = "application/vnd.ms-excel.queryTable";

#[cold]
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
#[cold]
pub(super) fn prune(
    book: &Workbook,
    package: &mut OpcPackage,
    workbook: &PackURI,
    removed: &HashSet<PackURI>,
) -> Result<()> {
    let limits = book.raw_limits_value();
    // A zero destination marks an import to drop. The other IDs stay
    // unchanged until we know all the surviving bindings.
    let mut candidates = Vec::new();
    for uri in removed {
        if book
            .package
            .part_metadata(uri)
            .is_some_and(|p| p.content_type() == QUERY_TYPE)
        {
            let (id, _) = binding(book.package.get_part(uri)?.blob(), false, limits)?;
            candidates.push(id);
        }
    }
    if candidates.is_empty() {
        return Ok(());
    }
    let sources = &book.connections().ok_or_else(unresolved)?.connections;
    let mut ids = HashMap::new();
    for source in sources {
        let id = source.connection_id;
        if id == 0 || ids.insert(id, id).is_some() {
            return Err(unresolved());
        }
    }
    for id in candidates {
        *ids.get_mut(&id).ok_or_else(unresolved)? = 0;
    }
    let mut needs_output = Vec::new();
    for source in sources {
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
            let id = source.connection_id;
            if ids[&id] == 0
                && let Some(parameter) = source
                    .parameters
                    .iter()
                    .find(|p| p.parameter_type == ParameterType::CellReference)
            {
                needs_output.push((source, parameter));
            } else {
                ids.insert(id, id);
            }
        }
    }
    if !ids.values().any(|&id| id == 0) {
        return Ok(());
    }
    let bindings = maps::Bindings::read(package, &mut ids)?;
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
        if ty.eq_ignore_ascii_case(crate::xml_maps::SINGLE_CELLS_CONTENT_TYPE) {
            maps::single_cells(
                package.get_part(part.partname())?.blob(),
                limits,
                &mut ids,
                part.partname(),
                &mut uses,
            )?;
        } else if table || ty.eq_ignore_ascii_case(QUERY_TYPE) {
            let (id, at) = binding(package.get_part(part.partname())?.blob(), table, limits)?;
            if table && id == 0 {
                continue;
            }
            *ids.get_mut(&id).ok_or_else(unresolved)? = id;
            uses.push((part.partname(), id, at));
        }
    }
    // Excel retains a Mashup connection after its last output disappears,
    // but cannot save it again if the connection still has a cell parameter.
    for (source, parameter) in needs_output {
        if ids[&source.connection_id] == 0 {
            return Err(children::parameter_error(
                source,
                parameter,
                "would lose its last Power Query output and prevent Excel from saving the workbook. Remove the parameter in Excel first",
            ));
        }
    }
    for source in sources {
        let id = ids.get_mut(&source.connection_id).ok_or_else(unresolved)?;
        if *id != 0 {
            continue;
        }
        if !names.is_empty() && names.contains(&source.name.to_lowercase()) {
            *id = source.connection_id;
        } else if !matches!(
            source.source_type,
            SourceType::Text | SourceType::Odbc | SourceType::OleDb | SourceType::Web
        ) {
            return Err(unresolved());
        }
    }
    if !ids.values().any(|&id| id == 0) {
        return Ok(());
    }
    if ids.values().all(|&id| id == 0) {
        package::remove_from_workbook(package, workbook)?;
        return Ok(());
    }
    let name = connections.ok_or_else(unresolved)?;
    let output = compact(package.get_part(&name)?.blob(), limits, &mut ids)?;
    let mut replacements = vec![(name, output)];
    if let Some(bindings) = bindings {
        bindings.rebase(&ids, &mut replacements)?;
    }
    // The scan records the fields of each part together. Copy a part
    // only once, even when it has many single-cell lists.
    for group in uses.chunk_by(|a, b| a.0 == b.0) {
        let uri = group[0].0;
        let source = package.get_part(uri)?.blob();
        let mut output = None;
        for &(_, old, at) in group {
            let new = *ids.get(&old).ok_or_else(unresolved)?;
            if new != old {
                let bytes = output.get_or_insert_with(|| source.to_vec());
                bytes[at..at + 4].copy_from_slice(&new.to_le_bytes());
            }
        }
        if let Some(bytes) = output {
            replacements.push((uri.clone(), bytes));
        }
    }
    package.replace_part_payloads(replacements)?;
    Ok(())
}

// Model tables and volatile cube topics use stable connection names.
// An RTD topic's first string is a server identifier instead.
#[cold]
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
                let new = map.get_mut(&old).ok_or_else(unresolved)?;
                if *new != 0 {
                    next += 1;
                    *new = next;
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
