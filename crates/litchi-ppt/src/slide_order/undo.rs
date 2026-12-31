//! The exact record states a stored patch starts from and restores.
//!
//! Undoing the operations of a patch one by one restores their values, not
//! always their records: a shown slide keeps the slide-show atom that hiding
//! it added, a removed slide gets a new identifier, and drawing clusters
//! stay registered. The next operation of the undo then meets another record
//! than the one it was made from. A stored patch therefore names every
//! record and stream its edit changed, as the undo finds it and as it was
//! before, absent ones included. The first undo operation carries that list,
//! and a presentation in exactly this state gets all of it back at once,
//! whatever the operations were and in whichever order they ran. Any other
//! presentation takes the operations, each with its own preconditions.

use std::collections::{BTreeMap, BTreeSet};
use std::io::Cursor;

use litchi_core::patch::{
    BlobBundle, Patch as Durable, PatchError, PatchLimits, PatchOperation, Reversible,
    ReversibleOperation,
};
use serde_json::Value;

#[cfg(test)]
mod tests;

use super::{
    Error, FormattingChange, PackageError, Patch, Result, Snapshot, StructuralChange,
    invalid_durable_patch, link_cache, records_of,
};

impl Patch {
    // Adding notes to an existing slide still needs the in-memory undo.
    // A copied notes page has an insertion in the same structural patch.
    pub(super) fn replayable_resource(&self, rewrite: &super::records::Rewrite) -> bool {
        use crate::RecordType as T;
        let record = if rewrite.before.is_empty() {
            &rewrite.after
        } else {
            &rewrite.before
        };
        match crate::record_wire::record_type(record).map(T::from) {
            Ok(T::ExternalOleObjectStg) => true,
            Ok(T::Notes) => self.structural.iter().any(|change| {
                let (StructuralChange::Insert(slide) | StructuralChange::Remove(slide)) = change
                else {
                    return false;
                };
                slide
                    .payload
                    .record
                    .get(32..36)
                    .is_some_and(|v| v != [0; 4])
                    && slide.payload.group[0].data.get(12..16) == record.get(16..20)
            }),
            _ => false,
        }
    }

    pub(super) fn bound_insertions(&self) -> bool {
        self.formatting.iter().any(|change| {
            let FormattingChange::Element(element) = change else {
                return false;
            };
            element.rewrites.iter().any(|r| {
                matches!(r.owner, super::records::Owner::Persist(_)) && r.before.is_empty()
            })
        })
    }
}

// Resource records are replayed before the structural operations, including
// resources allocated after a slide. Preserve the assigned IDs in this case.
// Transfers and ordinary slide insertions continue to use normalized IDs.
pub(super) fn insertion(
    payload: &super::SlidePayload,
    bound: bool,
) -> std::result::Result<Vec<u8>, PatchError> {
    if bound {
        super::encode_payload(payload)
    } else {
        super::encode_payload(&super::normalized_payload(payload))
    }
    .map_err(|_| PatchError::InvalidText {
        field: "slide transfer payload",
    })
}

/// The precondition holding the record states.
const KEY: &str = "restore";
const STREAMS: [(&str, &str); 2] = [("pictures", "Pictures"), ("link-cache", link_cache::STREAM)];

/// Something an edit can change, add or remove.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Owner {
    Record(u32),
    Stream(&'static str, &'static str),
}

/// The records and streams that differ, with their contents on both sides.
fn differences<'a>(
    from: &'a crate::embedded::object::Editor,
    to: &'a crate::embedded::object::Editor,
) -> Vec<(Owner, Option<&'a [u8]>, Option<&'a [u8]>)> {
    let ids: BTreeSet<_> = from
        .persist_ids()
        .into_iter()
        .chain(to.persist_ids())
        .collect();
    let records = ids.into_iter().map(|id| {
        let id_record = (from.source_record(id).ok(), to.source_record(id).ok());
        (Owner::Record(id), id_record.0, id_record.1)
    });
    let streams = STREAMS.iter().map(|&(label, name)| {
        (
            Owner::Stream(label, name),
            from.presentation_stream(name),
            to.presentation_stream(name),
        )
    });
    records.chain(streams).filter(|(_, a, b)| a != b).collect()
}

/// The stored patch of `operations`, whose undo starts with the record states.
///
/// Without room for them, or for a source with two presentation formats, the
/// operations stand alone if their undo works. An undo that needs the states
/// is refused with the reason they are missing.
pub(super) fn store(
    patch: &Patch,
    limits: PatchLimits,
    operations: Vec<ReversibleOperation>,
    forward: BlobBundle,
    reverse: BlobBundle,
) -> std::result::Result<Durable<Reversible>, PatchError> {
    let build = |operations, forward, reverse| {
        Durable::<Reversible>::new(limits, "litchi-ppt", operations, forward, reverse)
    };
    let Some(last) = operations.last().filter(|_| !patch.is_empty()) else {
        return build(operations, forward, reverse);
    };
    let stored =
        with_states(patch, limits, last.inverse(), &reverse).and_then(|(inverse, reverse)| {
            let mut complete = operations.clone();
            complete.pop();
            complete.push(ReversibleOperation::new(last.forward().clone(), inverse));
            build(complete, forward.clone(), reverse)
        });
    let Err(error) = stored else {
        return stored;
    };
    let stored = build(operations, forward, reverse)?;
    if may_need_states(patch)
        && patch
            .after
            .apply_durable_reporting(&stored.inverse(), &mut crate::ToleranceReport::default())
            .is_err()
    {
        return Err(error);
    }
    Ok(stored)
}

fn with_states(
    patch: &Patch,
    limits: PatchLimits,
    operation: &PatchOperation,
    blobs: &BlobBundle,
) -> std::result::Result<(PatchOperation, BlobBundle), PatchError> {
    let unreadable = |_| PatchError::InvalidText {
        field: "record state for the undo",
    };
    let before = records_of(&patch.before).map_err(unreadable)?;
    let after = records_of(&patch.after).map_err(unreadable)?;
    let mut blobs = blobs.clone();
    let mut states = Vec::new();
    for (owner, current, original) in differences(&after, &before) {
        let owner = match owner {
            Owner::Record(id) => format!("persist:{id}"),
            Owner::Stream(label, _) => label.to_owned(),
        };
        let original = original
            .map(|bytes| blobs.insert(bytes))
            .transpose()?
            .map(|blob| blob.as_hex());
        states.push(serde_json::json!({
            "owner": owner,
            "before_sha256": current.map(super::artifact_hash),
            "after": original,
        }));
    }
    let mut preconditions = operation.preconditions.clone();
    if !states.is_empty() {
        preconditions.insert(KEY.to_owned(), Value::Array(states));
    }
    let operation = PatchOperation::new(
        limits,
        operation.op.as_str(),
        operation.target.as_str(),
        preconditions,
        operation.value.clone(),
    )?;
    Ok((operation, blobs))
}

/// Whether an undo operation may check a record or slide order that an
/// earlier undo operation restores only by value.
fn may_need_states(patch: &Patch) -> bool {
    patch
        .formatting
        .iter()
        .any(|change| matches!(change, FormattingChange::Element(_)))
        || patch
            .structural
            .iter()
            .skip(1)
            .any(|change| matches!(change, StructuralChange::Remove(_)))
}

/// The operations of a stored patch without the record states, and the
/// restored presentation if `snapshot` is in exactly the state they name.
pub(super) fn restore<Mode>(
    snapshot: &Snapshot,
    patch: &Durable<Mode>,
) -> Result<Option<(Vec<PatchOperation>, Option<Snapshot>)>> {
    let Some(first) = patch.operations().first() else {
        return Ok(None);
    };
    let Some(states) = first.preconditions.get(KEY) else {
        return Ok(None);
    };
    let mut operations = patch.operations().to_vec();
    operations[0].preconditions.remove(KEY);
    let states = states
        .as_array()
        .filter(|states| !states.is_empty())
        .ok_or_else(|| invalid_durable_patch("record states must be a nonempty array"))?;
    let bound = first.preconditions.get("artifact_sha256");
    if snapshot.has_signature
        || bound.is_some_and(|hash| hash.as_str() != Some(snapshot.artifact_digest()))
    {
        return Ok(Some((operations, None)));
    }
    let mut editor = records_of(snapshot)?;
    let mut changes = Vec::with_capacity(states.len());
    let mut owners = BTreeMap::new();
    for state in states {
        let owner = parse_owner(state)?;
        if owners.insert(label(state), ()).is_some() {
            return Err(invalid_durable_patch("a record state is repeated"));
        }
        let current = match owner {
            Owner::Record(id) => editor.source_record(id).ok(),
            Owner::Stream(_, name) => editor.presentation_stream(name),
        };
        if current.map(super::artifact_hash).as_deref() != hash(state, "before_sha256")? {
            return Ok(Some((operations, None)));
        }
        let after = hash(state, "after")?
            .map(|id| {
                super::blob_by_hex(patch.blobs(), id)
                    .ok_or_else(|| invalid_durable_patch("record state blob is missing"))
            })
            .transpose()?;
        changes.push((owner, current.is_some(), after));
    }
    for &(owner, exists, after) in &changes {
        match (owner, after) {
            (Owner::Record(id), Some(after)) if exists => {
                editor.replace_persisted_record(id, after.to_vec())?;
            },
            (Owner::Record(id), Some(after)) => {
                editor.insert_persisted_record(id, after.to_vec())?;
            },
            (Owner::Record(id), None) => editor.remove_persisted_record(id)?,
            (Owner::Stream(_, name), Some(after)) => {
                editor.replace_presentation_stream(name, after.to_vec())?;
            },
            (Owner::Stream("pictures", _), None) => editor.undo_pictures_stream(),
            (Owner::Stream(..), None) => {
                return Err(invalid_durable_patch("this stream cannot be removed"));
            },
        }
    }
    let restored = Snapshot::from_bytes_with_options(editor.finish()?, snapshot.open_options())?;
    check(snapshot, &restored, &changes)?;
    Ok(Some((operations, Some(restored))))
}

/// Require the restored contents and leave everything else unchanged.
fn check(
    before: &Snapshot,
    after: &Snapshot,
    changes: &[(Owner, bool, Option<&[u8]>)],
) -> Result<()> {
    let old = records_of(before)?;
    let new = records_of(after)?;
    let read_back = changes.iter().all(|&(owner, _, expected)| {
        expected
            == match owner {
                Owner::Record(id) => new.source_record(id).ok(),
                Owner::Stream(_, name) => new.presentation_stream(name),
            }
    });
    let contained = differences(&old, &new)
        .iter()
        .all(|(owner, ..)| changes.iter().any(|(named, ..)| named == owner));
    if read_back && contained && other_streams(before)? == other_streams(after)? {
        return Ok(());
    }
    Err(PackageError::Corrupted("PPT undo did not restore the original records".into()).into())
}

/// Hashes of the streams no presentation edit writes.
fn other_streams(snapshot: &Snapshot) -> Result<BTreeMap<Vec<String>, String>> {
    let mut ole = litchi_cfb::OleFile::open(
        Cursor::new(snapshot.bytes()),
        litchi_cfb::OleFileLimits::default(),
    )
    .map_err(PackageError::from)?;
    let mut streams = BTreeMap::new();
    for path in ole.list_streams() {
        let edited = path.last().is_some_and(|name| {
            name.eq_ignore_ascii_case("PowerPoint Document")
                || name.eq_ignore_ascii_case("Current User")
                || STREAMS.iter().any(|(_, stream)| name == stream)
        });
        if !edited {
            let refs: Vec<_> = path.iter().map(String::as_str).collect();
            let bytes = ole.open_stream(&refs).map_err(PackageError::from)?;
            streams.insert(path, super::artifact_hash(&bytes));
        }
    }
    Ok(streams)
}

fn label(state: &Value) -> &str {
    state.get("owner").and_then(Value::as_str).unwrap_or("")
}

fn parse_owner(state: &Value) -> Result<Owner> {
    let label = label(state);
    if let Some(&(label, name)) = STREAMS.iter().find(|(known, _)| *known == label) {
        return Ok(Owner::Stream(label, name));
    }
    label
        .strip_prefix("persist:")
        .and_then(|id| id.parse().ok())
        .map(Owner::Record)
        .ok_or_else(|| invalid_durable_patch("record state owner is malformed"))
}

/// A SHA-256, or `None` for a record that does not exist.
fn hash<'a>(state: &'a Value, name: &str) -> Result<Option<&'a str>> {
    match state.get(name) {
        Some(Value::Null) => Ok(None),
        Some(Value::String(hash)) => Ok(Some(hash)),
        _ => Err(Error::from(PackageError::InvalidFormat(
            "invalid PPT durable patch: record state hash is malformed".into(),
        ))),
    }
}
