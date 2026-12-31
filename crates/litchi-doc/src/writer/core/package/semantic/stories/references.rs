//! Emit a citation and record the CP and owner together, in story order.

use crate::writer::core::{
    codec,
    model::{Builder, CharacterFormatting, TextStream, WriteError, checked_text_fc},
};
use crate::writer::font_table::FontTableBuilder;
use crate::writer::footnotes::{MarkFormat, Reference, ReferenceId};

impl Builder {
    pub(in crate::writer::core::package) fn write_reference(
        &self,
        Reference(id): Reference,
        start: u32,
        stream: &mut TextStream,
        chpx: &mut Vec<(u32, u32, Vec<u8>)>,
        fonts: &mut FontTableBuilder,
    ) -> Result<Option<&MarkFormat>, WriteError> {
        let fc = checked_text_fc(start, stream.text_len())?;
        let cp = (fc - start) / 2;
        let missing = || WriteError::InvalidData(format!("missing DOC reference target {id:?}"));
        let (symbol, format, end) = match id {
            ReferenceId::Equation(_) => return Err(missing()),
            ReferenceId::Comment(index) => {
                let (_, end) = self.comments.get(index).ok_or_else(missing)?;
                stream.comments.push((index, cp));
                let format = codec::build_chpx_grpprl(
                    &CharacterFormatting {
                        special: Some(true),
                        ..Default::default()
                    },
                    fonts,
                )?;
                (5u16, format, end.as_ref())
            },
            ReferenceId::Footnote(index) | ReferenceId::Endnote(index) => {
                let (notes, positions) = if matches!(id, ReferenceId::Footnote(_)) {
                    (&self.footnotes, &mut stream.footnotes)
                } else {
                    (&self.endnotes, &mut stream.endnotes)
                };
                let note = notes.get(index).ok_or_else(missing)?;
                positions.push((index, cp));
                let default = MarkFormat::default();
                let format = note
                    .reference
                    .as_ref()
                    .unwrap_or(&default)
                    .encode(true, fonts)?;
                (2u16, format, Some(&note.paragraph_end))
            },
        };
        stream.extend_from_slice(&symbol.to_le_bytes());
        chpx.push((fc, fc + 2, format));
        Ok(end)
    }
}
