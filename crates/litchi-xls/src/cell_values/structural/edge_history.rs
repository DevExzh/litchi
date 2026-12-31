//! A shift can turn a finite area into a whole axis, or make its last
//! coordinate look anchored. Only its inverse should undo that change.
//! Identify those areas in the two existing dependency walks. Record
//! positions in the stream itself can change when row blocks are rebuilt.

use super::super::{StructuralChange, record_group};
use super::{Error, Result, band::axis::Caches};
use litchi_core::patch::{DiagnosticFingerprint, PatchOperation};
use serde_json::Value;
use std::collections::BTreeMap;

type Fields = BTreeMap<String, Value>;

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub(in crate::cell_values) struct History {
    pub(super) merges: Option<DiagnosticFingerprint>,
    pub(super) caches: Caches,
    pub(super) book: Areas,
    pub(super) sheet: Areas,
}

impl History {
    pub(in crate::cell_values) fn write(
        &self,
        insert: bool,
        forward: &mut Fields,
        inverse: &mut Fields,
        results: &mut super::super::result_history::Bundles,
    ) -> Result<()> {
        self.caches.write(forward, inverse, results)?;
        if let Some(merges) = &self.merges {
            let target = if insert { &mut *forward } else { &mut *inverse };
            target.insert("edge_merges".into(), merges.as_hex().into());
        }
        for (name, areas) in [("workbook_edges", &self.book), ("sheet_edges", &self.sheet)] {
            if !areas.forward.is_empty() {
                forward.insert(name.into(), record_group::encode_patch(&areas.forward));
            }
            if !areas.inverse.is_empty() {
                inverse.insert(name.into(), record_group::encode_patch(&areas.inverse));
            }
        }
        Ok(())
    }

    pub(super) fn read(op: Option<&PatchOperation>) -> Result<Self> {
        let read = |key: &str| -> Result<Areas> {
            let Some(field) = op.and_then(|op| op.preconditions.get(key)) else {
                return Ok(Areas::default());
            };
            Ok(Areas {
                forward: record_group::decode_patch(field)?,
                inverse: Vec::new(),
            })
        };
        Ok(Self {
            merges: None,
            caches: Caches::default(),
            book: read("workbook_edges")?,
            sheet: read("sheet_edges")?,
        })
    }
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub(super) struct Areas {
    forward: Vec<u8>,
    inverse: Vec<u8>,
}

impl Areas {
    pub(super) fn record(&mut self) -> Cursor<'_> {
        Cursor {
            input: &self.forward,
            output: Some(&mut self.inverse),
            ..Cursor::default()
        }
    }
}

#[derive(Default)]
pub(super) struct Cursor<'a> {
    input: &'a [u8],
    output: Option<&'a mut Vec<u8>>,
    ordinal: usize,
    expected: Vec<u8>,
    changed: Vec<u8>,
}

pub(super) fn stale() -> Error {
    Error::PatchConflict {
        operation: "edit cells",
        reason: "worksheet edge range does not match the stored shift",
    }
}

impl<'a> Cursor<'a> {
    pub(super) fn replay(change: &'a StructuralChange, select: fn(&History) -> &Areas) -> Self {
        match change {
            StructuralChange::Rows {
                edges: Some(edges), ..
            }
            | StructuralChange::Columns {
                edges: Some(edges), ..
            } => Self {
                input: &select(edges).forward,
                ..Self::default()
            },
            _ => Self::default(),
        }
    }

    /// The bit for each area is in dependency-walk order. The digest of
    /// the marked areas prevents applying the inverse to different bounds.
    pub(super) fn restore(&mut self, range: &[u8], kind: u8) -> Result<bool> {
        let n = self.ordinal;
        self.ordinal += 1;
        if self.input.is_empty() {
            return Ok(false);
        }
        let bits = self.input.get(DIGEST..).ok_or_else(stale)?;
        if bits.get(n / 8).is_some_and(|b| b & (1 << (n % 8)) != 0) {
            include(&mut self.expected, n, kind, range)?;
            return Ok(true);
        }
        Ok(false)
    }

    pub(super) fn remember(&mut self, range: &[u8], kind: u8) -> Result<()> {
        if let Some(out) = &mut self.output {
            let n = self.ordinal - 1;
            let offset = DIGEST + n / 8;
            out.resize(offset + 1, 0);
            out[offset] |= 1 << (n % 8);
            include(&mut self.changed, n, kind, range)?;
        }
        Ok(())
    }

    pub(super) fn finish(self) -> Result<()> {
        if !self.input.is_empty() {
            let (digest, bits) = self.input.split_at_checked(DIGEST).ok_or_else(stale)?;
            if bits.last().is_none_or(|&b| b == 0)
                || bits.len() > self.ordinal.div_ceil(8)
                || (bits.len() == self.ordinal.div_ceil(8)
                    && !self.ordinal.is_multiple_of(8)
                    && bits[bits.len() - 1] >> (self.ordinal % 8) != 0)
                || digest
                    != DiagnosticFingerprint::of(&self.expected)
                        .as_hex()
                        .as_bytes()
            {
                return Err(stale());
            }
        }
        if let Some(out) = self.output
            && !out.is_empty()
        {
            out[..DIGEST]
                .copy_from_slice(DiagnosticFingerprint::of(&self.changed).as_hex().as_bytes());
        }
        Ok(())
    }
}

// Length of the hexadecimal fingerprint before the bit set.
const DIGEST: usize = 64;

fn include(bytes: &mut Vec<u8>, ordinal: usize, kind: u8, range: &[u8]) -> Result<()> {
    bytes
        .try_reserve(13)
        .map_err(|_| Error::Allocation("remembering worksheet edge ranges"))?;
    bytes.extend_from_slice(&u32::try_from(ordinal).map_err(|_| stale())?.to_le_bytes());
    bytes.push(kind);
    bytes.extend_from_slice(range);
    Ok(())
}
