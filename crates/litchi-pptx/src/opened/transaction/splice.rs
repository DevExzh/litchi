//! Byte-range edits to slide XML.
use super::invalid;
use crate::{Error, Result};
use std::ops::Range;

/// Replacements of byte ranges of one slide, applied in one pass.
#[derive(Default)]
pub(super) struct Splice {
    pub(super) edits: Vec<(Range<usize>, String)>,
}

impl Splice {
    pub(super) fn replace(&mut self, range: Range<usize>, with: impl Into<String>) {
        self.edits.push((range, with.into()));
    }

    pub(super) fn apply(mut self, xml: &[u8], max_bytes: usize) -> Result<Vec<u8>> {
        self.edits.sort_by_key(|(range, _)| range.start);
        let mut out = Vec::new();
        let mut at = 0usize;
        let size = self.edits.iter().fold(xml.len(), |size, (range, with)| {
            size.saturating_sub(range.len()).saturating_add(with.len())
        });
        if size > max_bytes {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
                observed: size,
                maximum: max_bytes,
            });
        }
        out.try_reserve_exact(size)
            .map_err(|source| Error::Allocation {
                resource: "opened-presentation equation XML",
                source,
            })?;
        for (range, with) in &self.edits {
            if range.start < at || range.end > xml.len() {
                return Err(invalid("equation edits overlap"));
            }
            out.extend_from_slice(&xml[at..range.start]);
            out.extend_from_slice(with.as_bytes());
            at = range.end;
        }
        out.extend_from_slice(&xml[at..]);
        Ok(out)
    }
}
