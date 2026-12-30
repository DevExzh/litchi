//! Saved FormulaValue fields are binary workbook data. Store large sets in
//! the patch's shared blob bundles, outside the budget for authored edits.

use super::{
    BlobBundle, BlobLimits, CorePatch, Error, MAX_CELL_TEXT_BYTES, MAX_PATCH_BYTES,
    MAX_STAGED_CHANGES, PatchLimits, PatchOperation, Result, Reversible, ReversibleOperation,
    SemanticPatch, patch_error, record_group, semantic_patch_limits,
};
use serde_json::Value;
use std::collections::BTreeMap;

pub(super) type Restore<'a> = (&'a PatchOperation, &'a BlobBundle);

pub(super) struct Bundles {
    pub(super) forward: BlobBundle,
    pub(super) inverse: BlobBundle,
}

// In memory the results are bounded by the source BIFF stream. Keep a
// separate finite envelope for serialized base64 data on import and export.
fn limits() -> PatchLimits {
    PatchLimits::new(
        BlobLimits::new(MAX_STAGED_CHANGES, u32::MAX as usize, u32::MAX as usize),
        64 * 1024 * 1024,
        MAX_STAGED_CHANGES,
        8,
        MAX_CELL_TEXT_BYTES,
        MAX_PATCH_BYTES,
    )
}

pub(super) fn read_limits(bytes: &[u8]) -> PatchLimits {
    if bytes.len() <= 64 * 1024 * 1024 && bytes.windows(10).any(|s| s == b"_blobs\":[{") {
        limits()
    } else {
        semantic_patch_limits()
    }
}

impl Bundles {
    pub(super) fn new() -> Self {
        Self {
            forward: BlobBundle::new(limits().blobs()),
            inverse: BlobBundle::new(limits().blobs()),
        }
    }

    pub(super) fn include(&mut self, patch: &SemanticPatch) -> Result<()> {
        let reverse = patch.inner.inverse();
        for (src, dst) in [
            (patch.inner.blobs(), &mut self.forward),
            (reverse.blobs(), &mut self.inverse),
        ] {
            for id in src.ids() {
                dst.insert(src.get(id).ok_or_else(missing)?)
                    .map_err(patch_error)?;
            }
        }
        Ok(())
    }

    pub(super) fn finish(self, operations: Vec<ReversibleOperation>) -> Result<SemanticPatch> {
        let (limits, forward, inverse) = if self.forward.is_empty() && self.inverse.is_empty() {
            let limits = semantic_patch_limits();
            (
                limits,
                BlobBundle::new(limits.blobs()),
                BlobBundle::new(limits.blobs()),
            )
        } else {
            (limits(), self.forward, self.inverse)
        };
        let inner = CorePatch::<Reversible>::new(
            limits,
            "litchi-xls.cell-values",
            operations,
            forward,
            inverse,
        )
        .map_err(patch_error)?;
        Ok(SemanticPatch { inner })
    }
}

pub(super) fn write(
    fields: &mut BTreeMap<String, Value>,
    bytes: &[u8],
    blobs: &mut BlobBundle,
) -> Result<()> {
    if !bytes.is_empty() {
        let field = if bytes.len() <= 4096 {
            record_group::encode_patch(bytes)
        } else {
            let id = blobs.insert(bytes).map_err(patch_error)?;
            serde_json::json!({"blob": id.as_hex()})
        };
        fields.insert("formula_results".into(), field);
    }
    Ok(())
}

fn missing() -> Error {
    Error::InvalidData("the XLS patch is missing its saved formula results".into())
}

pub(super) fn read(field: &Value, blobs: &BlobBundle) -> Result<Vec<u8>> {
    let Some(key) = field.get("blob").and_then(Value::as_str) else {
        return record_group::decode_patch(field);
    };
    let id = blobs
        .ids()
        .find(|id| id.as_hex() == key)
        .ok_or_else(missing)?;
    Ok(blobs.get(id).ok_or_else(missing)?.to_vec())
}
