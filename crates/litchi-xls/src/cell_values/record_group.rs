//! Original inline strings and formula records retained by reversible cell edits.

use super::groups::{self, ARRAY, SHARED, TABLE};
use super::{
    CONTINUE, Entry, Error, FORMULA, LABEL, LABEL_SST, RSTRING, Reference, Result, STRING,
    Snapshot, Storage, StyleIndex, Value,
};
use litchi_biff::Records;
use litchi_core::edit::RefusalKind;

type State = (Storage, Value, StyleIndex);

/// Keep the raw BIFF record group inside the durable patch's per-string
/// limit even when a cached STRING spans several CONTINUE records.
pub(super) fn encode_patch(bytes: &[u8]) -> serde_json::Value {
    const CHUNK: usize = 8_224;
    if bytes.len() <= CHUNK {
        return super::bytes_hex(bytes).into();
    }
    serde_json::Value::Array(
        bytes
            .chunks(CHUNK)
            .map(|chunk| super::bytes_hex(chunk).into())
            .collect(),
    )
}

pub(super) fn decode_patch(value: &serde_json::Value) -> Result<Vec<u8>> {
    if let Some(text) = value.as_str() {
        return super::parse_hex(text);
    }
    let chunks = value.as_array().ok_or_else(|| {
        Error::InvalidData("cell record group requires hexadecimal strings".into())
    })?;
    let mut bytes = Vec::new();
    for chunk in chunks {
        let text = chunk
            .as_str()
            .ok_or_else(|| Error::InvalidData("cell record chunk is not a string".into()))?;
        let raw = super::parse_hex(text)?;
        bytes
            .try_reserve(raw.len())
            .map_err(|_| Error::Allocation("restoring a cell record group"))?;
        bytes.extend_from_slice(&raw);
    }
    Ok(bytes)
}

pub(super) fn needs_original(
    before: Option<&State>,
    after: Option<&State>,
    replacing_records: bool,
) -> bool {
    before.is_some_and(|state| {
        matches!(state.0, Storage::InlineText | Storage::Formula)
            && (replacing_records || after.is_none_or(|next| next.0 != state.0))
    })
}

pub(super) fn source(snapshot: &Snapshot, sheet: usize, reference: Reference) -> Result<&[u8]> {
    let sheet = &snapshot.inner.sheets[sheet];
    let entry: &Entry = sheet
        .unique_entry_index(reference)?
        .map(|index| &sheet.entries[index])
        .ok_or(Error::PatchConflict {
            operation: "edit cells",
            reason: "cell record group is absent",
        })?;
    let bytes = &snapshot.inner.workbook_stream[entry.kind_offset..];
    let end = group_len(bytes, reference, entry.cell.storage, entry.cell.style)?;
    Ok(&bytes[..end])
}

pub(super) fn validate(bytes: &[u8], reference: Reference, state: Option<&State>) -> Result<()> {
    let (storage, _, style) =
        state.ok_or_else(|| Error::InvalidData("cell records require a target state".into()))?;
    if group_len(bytes, reference, *storage, *style)? != bytes.len() {
        return Err(Error::InvalidData(
            "unexpected record follows the cell record group".into(),
        ));
    }
    Ok(())
}

fn group_len(
    bytes: &[u8],
    reference: Reference,
    storage: Storage,
    style: StyleIndex,
) -> Result<usize> {
    let mut records = Records::new(bytes, litchi_biff::Limits::default())?;
    let first = records.next().ok_or(Error::Eof("cell record group"))??;
    let kind = first.kind().get();
    let payload = first.payload();
    if !matches!(
        (kind, storage),
        (FORMULA, Storage::Formula)
            | (LABEL | RSTRING, Storage::InlineText)
            | (LABEL_SST, Storage::LabelSst)
    ) || super::parse_reference(payload, kind)? != reference
        || super::parse_style(payload, 4)? != style
    {
        return Err(Error::InvalidData(
            "cell record group has a different kind, coordinate or XF".into(),
        ));
    }
    if kind == LABEL_SST {
        super::require_payload(payload, 10)?;
        return Ok(14);
    }
    let mut end = 4 + payload.len();
    let mut string = false;
    let mut owner = None;
    if kind == FORMULA {
        let (tokens, _) = crate::formula_metadata::formula_payload_parts(payload)?;
        if matches!(tokens.first(), Some(1 | 2)) {
            let (group, anchor) = groups::pointer(bytes).ok_or_else(grouped)?;
            if reference == anchor {
                owner = Some(group);
            }
        }
    }
    for next in records {
        let next = next?;
        match next.kind().get() {
            group @ (ARRAY | TABLE | SHARED) if owner == Some(group) && !string => owner = None,
            ARRAY | TABLE | SHARED | 0x0091 if kind == FORMULA => return Err(grouped()),
            STRING if kind == FORMULA && !string => string = true,
            CONTINUE if kind != FORMULA || string => {},
            _ => break,
        }
        end = next.offset() + 4 + next.payload().len();
    }
    if owner.is_some() {
        return Err(grouped());
    }
    Ok(end)
}

fn grouped() -> Error {
    Error::refused(
        RefusalKind::UnsupportedOperation,
        "edit cells",
        "the formula owner is missing or inconsistent, repair the group in Excel",
    )
}
