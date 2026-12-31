//! Emit MathType fields in the main text pass and create their object
//! storages when the builder writes the compound file.

use super::super::model::{Builder, ParagraphItem, TextStream, WriteError, checked_text_fc};
use crate::tracked_revision::ObjectFieldInsert;
use crate::writer::footnotes::{Reference, ReferenceId};
use crate::{EquationContent, EquationKind};
use litchi_cfb::OleWriter;

const INSTRUCTION: &str = " EMBED Equation.DSMT4  ";
pub(super) const FIELD_LENGTH: u32 = INSTRUCTION.len() as u32 + 4;

// Match finalizer insertion at the next run, or at a paragraph mark
// that shares the final run's properties. Do not track the equation itself.
pub(super) fn typing_format(
    paragraph: &super::super::model::WritableParagraph,
    before: usize,
    fonts: &mut crate::writer::font_table::FontTableBuilder,
) -> Result<Vec<u8>, WriteError> {
    let Some(run) = paragraph.runs.get(before).or_else(|| paragraph.runs.last()) else {
        return Ok(Vec::new());
    };
    let mut format = run.formatting.clone();
    format.special = None;
    super::super::codec::build_chpx_grpprl(&format, fonts)
}

impl Builder {
    /// Queue a MathType field for a main-story paragraph and return its UTF-16 length.
    #[doc(hidden)]
    pub fn math_type_field(
        &mut self,
        content: EquationContent,
    ) -> Result<(ParagraphItem, u32), WriteError> {
        let index = self.equations.len();
        let shape_id = self.allocate_shape_id()?;
        self.equations.push((shape_id, content));
        Ok((
            ParagraphItem::Reference(Reference(ReferenceId::Equation(index))),
            FIELD_LENGTH,
        ))
    }

    pub(super) fn write_equation_objects(&self, writer: &mut OleWriter) -> Result<(), WriteError> {
        if !self.equations.is_empty() {
            writer.create_storage(&["ObjectPool"])?;
        }
        for (index, (_, content)) in self.equations.iter().enumerate() {
            let kind = EquationKind::MathType;
            let id = format!("_{}", index + 1);
            let path = ["ObjectPool", &id];
            writer.create_storage(&path)?;
            writer.set_storage_clsid(&path, kind.clsid())?;
            crate::equation::write_equation_streams(
                writer,
                Some(&id),
                kind,
                content.equation().equation_native(),
            )?;
        }
        Ok(())
    }

    pub(super) fn write_equation(
        &self,
        (index, base): (usize, Vec<u8>),
        start: u32,
        stream: &mut TextStream,
        data: &mut Vec<u8>,
        chpx: &mut Vec<(u32, u32, Vec<u8>)>,
        fields: &mut Vec<(u32, u16)>,
    ) -> Result<(), WriteError> {
        let (shape, content) = self
            .equations
            .get(index)
            .ok_or_else(|| WriteError::InvalidData("missing equation object".into()))?;
        let offset = u32::try_from(data.len()).map_err(|_| {
            WriteError::InvalidData("DOC Data stream exceeds 32-bit FC space".into())
        })?;
        crate::writer::images::write_picture_block(
            content.preview(),
            *shape,
            data,
            Default::default(),
        )?;
        let [special, separator, picture] =
            ObjectFieldInsert::formatting(&base, index as u32 + 1, offset, content.lowering())
                .map_err(WriteError::Package)?;
        let mut fc = checked_text_fc(start, stream.text_len())?;
        let cp = (fc - start) / 2;
        let end = cp + FIELD_LENGTH - 1;
        // Word sets the reserved bit, fHasSep and fResultDirty.
        fields.extend([(cp, 0x13), (end - 2, 0xff94), (end, 0x8495)]);
        for (text, formatting) in [
            ("\u{13}", special.clone()),
            (INSTRUCTION, base),
            ("\u{14}", separator),
            ("\u{1}", picture),
            ("\u{15}", special),
        ] {
            stream.push_utf16le(text, text.len() as u32);
            let next = checked_text_fc(start, stream.text_len())?;
            chpx.push((fc, next, formatting));
            fc = next;
        }
        Ok(())
    }
}
