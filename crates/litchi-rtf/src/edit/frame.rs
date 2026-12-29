//! Keep the original compressed frame as the undo endpoint. The editors
//! address the decompressed stream, just as the parser does.

use super::{Commit, Edit, Error, Operation, Package};
use crate::compressed::{self, CompressionLimits, DecompressionLimits};

impl Edit {
    pub(super) fn framed(&self) -> bool {
        self.source
            .source_bytes()
            .is_some_and(compressed::is_compressed_rtf)
    }

    pub(super) fn needs_decoding(&self) -> bool {
        self.framed()
            && self
                .operations
                .iter()
                .any(super::operation_changes_semantics)
            && self.operations.iter().all(|op| {
                matches!(
                    op,
                    Operation::Text { .. }
                        | Operation::RunFormat { .. }
                        | Operation::RunInsert { .. }
                        | Operation::RestoreParagraph { .. }
                        | Operation::RemoveParagraph { .. }
                        | Operation::MoveParagraph { .. }
                        | Operation::SwapParagraph { .. }
                        | Operation::ParagraphLayout { .. }
                        | Operation::Alignment { .. }
                        | Operation::TableCellText { .. }
                        | Operation::HeaderFooterText { .. }
                        | Operation::NoteText { .. }
                        | Operation::PictureRemoval(_)
                )
            })
    }

    pub(super) fn edit_frame(
        mut self,
        apply: &mut dyn FnMut(Self) -> Result<Commit, Error>,
    ) -> Result<Commit, Error> {
        let original = self.source;
        let bytes = original.source_bytes().ok_or(Error::PatchConflict)?;
        let limits = original.limits();
        let payload = compressed::decompress(
            bytes,
            DecompressionLimits::new(limits.max_decompressed_bytes()),
        )?;
        if compressed::is_compressed_rtf(&payload) {
            return Err(Error::unsupported_source(
                "unwrap the nested RTF transport before editing",
            ));
        }
        self.source = Package::from_owned_bytes_with_options(payload, original.options())?;
        let edit = apply(self)?;
        let count = edit.diagnostics().operation_count();
        if !edit.diagnostics().changed() {
            return Ok(Commit::new(original.clone(), original, count, Vec::new()));
        }
        let output = edit.package().source_bytes().ok_or(Error::PatchConflict)?;
        let frame = compressed::compress(
            output,
            bytes.get(8..12) == Some(b"LZFu"),
            CompressionLimits::new(limits.max_input_bytes()),
        )?;
        let next = Package::from_owned_bytes_with_options(frame, original.options())?;
        Ok(Commit::new(original, next, count, Vec::new()))
    }
}
