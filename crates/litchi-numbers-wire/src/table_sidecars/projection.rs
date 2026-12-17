//! Admission for the optional table text in Pages and Keynote.
//! Inspect only model and root envelopes, before resolving any segments.
//! Focused reads, editing and Numbers do not use this policy.

use litchi_iwa_common::{Error, Result, wire::RawWireFields};
use std::collections::HashMap;

use super::{Message, SidecarKind, table_data_list};

const MAX_SEGMENTS: usize = 8;

fn allocation(amount: usize) -> Error {
    Error::Allocation {
        resource: "inline table list references",
        amount,
    }
}

// The full decoder remains authoritative for malformed or missing edges.
fn scalar(bytes: &[u8], field: u32) -> Result<Option<u64>> {
    let mut fields = RawWireFields::new(bytes, Default::default());
    while let Some(f) = fields.next()? {
        if f.number() == field && f.wire_type() == 0 {
            return litchi_iwa_common::decode_varint_from_bytes(f.payload())
                .map(|(n, _)| Some(n))
                .map_err(|_| Error::InvalidFormat("invalid table reference".into()));
        }
    }
    Ok(None)
}

fn segments(bytes: &[u8], mut visit: impl FnMut(u64) -> Result<()>) -> Result<()> {
    let mut fields = RawWireFields::new(bytes, Default::default());
    while let Some(field) = fields.next()? {
        if field.number() == 4
            && field.wire_type() == 2
            && let Some(id) = scalar(field.payload(), 1)?
        {
            visit(id)?;
        }
    }
    Ok(())
}

/// Determine which tables may contribute text to a document projection.
/// Each table has at most eight private segment references. A repeated
/// segment excludes both tables, independently of traversal order.
pub fn eligible_tables<'a, E, R>(
    models: impl IntoIterator<Item = &'a [u8]>,
    mut resolve: impl FnMut(u64) -> std::result::Result<R, E>,
    map_error: impl Fn(Error) -> E,
) -> std::result::Result<Vec<bool>, E>
where
    R: IntoIterator<Item = Message<'a>>,
{
    let mut roots = HashMap::<(u64, SidecarKind), Option<usize>>::new();
    let mut owners = HashMap::<u64, usize>::new();
    let mut eligible = Vec::new();
    let mut wide = Vec::new();
    for model in models {
        let owner = eligible.len();
        eligible
            .try_reserve(1)
            .map_err(|_| map_error(allocation(1)))?;
        eligible.push(true);
        let mut count = 0;
        let mut fields = RawWireFields::new(model, Default::default());
        while let Some(field) = fields.next().map_err(&map_error)? {
            if field.number() != 4 || field.wire_type() != 2 {
                continue;
            }
            // TST.TableModelArchive.base_data_store. Only inspect lists
            // that the cell reader would follow.
            let mut store = RawWireFields::new(field.payload(), Default::default());
            while let Some(edge) = store.next().map_err(&map_error)? {
                let kind = match edge.number() {
                    4 => SidecarKind::Strings,
                    6 => SidecarKind::Formulas,
                    12 => SidecarKind::FormulaErrors,
                    17 => SidecarKind::RichTextPayloads,
                    19 => SidecarKind::Comments,
                    _ => continue,
                };
                if edge.wire_type() != 2 {
                    continue;
                }
                let Some(id) = scalar(edge.payload(), 1).map_err(&map_error)? else {
                    continue;
                };
                if let Some(first) = roots.get(&(id, kind)) {
                    if let Some(first) = first
                        && *first != owner
                    {
                        eligible[*first] = false;
                        eligible[owner] = false;
                    }
                    continue;
                }
                let mut segmented = false;
                for message in resolve(id)? {
                    if !matches!(
                        message.kind,
                        table_data_list::TABLE_DATA_LIST_MESSAGE_KIND
                            | table_data_list::NATIVE_TABLE_DATA_LIST_MESSAGE_KIND
                    ) || scalar(message.data, 1).map_err(&map_error)?
                        != Some(kind.list_type() as u64)
                    {
                        continue;
                    }
                    let mut overflow = false;
                    segments(message.data, |segment| {
                        segmented = true;
                        count += 1;
                        if count > MAX_SEGMENTS {
                            eligible[owner] = false;
                            overflow = true;
                        } else {
                            owners.try_reserve(1).map_err(|_| allocation(1))?;
                            let first = *owners.entry(segment).or_insert(owner);
                            if first != owner {
                                eligible[first] = false;
                                eligible[owner] = false;
                            }
                        }
                        Ok(())
                    })
                    .map_err(&map_error)?;
                    if overflow {
                        wide.try_reserve(1).map_err(|_| map_error(allocation(1)))?;
                        wide.push(message.data);
                    }
                }
                roots.try_reserve(1).map_err(|_| map_error(allocation(1)))?;
                roots.insert((id, kind), segmented.then_some(owner));
            }
        }
    }
    // A narrow table may reference the tail of a wide one. Revisit each
    // such envelope once instead of retaining unbounded segment ID sets.
    for bytes in wide {
        segments(bytes, |id| {
            if let Some(&first) = owners.get(&id) {
                eligible[first] = false;
            }
            Ok(())
        })
        .map_err(&map_error)?;
    }
    Ok(eligible)
}
