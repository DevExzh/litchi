use super::{
    CharacterFormatting, HeaderFooterBlock, HeaderFooterParagraph, WriteError, utf16_code_unit_len,
};

pub(in crate::writer::core) const MAX_HEADER_FOOTER_PARAGRAPHS: usize = 65_535;
pub(in crate::writer::core) const MAX_HEADER_FOOTER_RUNS: usize = 65_535;
pub(in crate::writer::core) const MAX_HEADER_FIELD_DEPTH: usize = 128;

#[derive(Default)]
pub(in crate::writer::core) struct HeaderFieldState {
    pub(in crate::writer::core) separator_seen: Vec<bool>,
}
impl HeaderFieldState {
    pub(in crate::writer::core) fn observe(
        &mut self,
        character: char,
        formatting: &CharacterFormatting,
    ) -> Result<bool, WriteError> {
        if !matches!(character as u32, 0x0013..=0x0015) {
            return Ok(false);
        }
        if formatting.special != Some(true) {
            return Err(WriteError::InvalidData(
                "DOC header/footer field marker requires fSpec formatting".to_string(),
            ));
        }
        match character as u32 {
            0x0013 => {
                if self.separator_seen.len() >= MAX_HEADER_FIELD_DEPTH {
                    return Err(WriteError::InvalidData(
                        "DOC header/footer field nesting exceeds the limit".to_string(),
                    ));
                }
                self.separator_seen.push(false);
            },
            0x0014 => {
                let seen = self.separator_seen.last_mut().ok_or_else(|| {
                    WriteError::InvalidData(
                        "DOC header/footer field separator has no begin marker".to_string(),
                    )
                })?;
                if *seen {
                    return Err(WriteError::InvalidData(
                        "DOC header/footer field has duplicate separators".to_string(),
                    ));
                }
                *seen = true;
            },
            0x0015 => {
                self.separator_seen.pop().ok_or_else(|| {
                    WriteError::InvalidData(
                        "DOC header/footer field end has no begin marker".to_string(),
                    )
                })?;
            },
            _ => unreachable!(),
        }
        Ok(true)
    }

    pub(in crate::writer::core) fn finish(self) -> Result<(), WriteError> {
        if self.separator_seen.is_empty() {
            Ok(())
        } else {
            Err(WriteError::InvalidData(
                "DOC header/footer field is not terminated within its story".to_string(),
            ))
        }
    }
}
pub(in crate::writer::core) fn checked_text_fc(
    text_fc_start: u32,
    stream_length: usize,
) -> Result<u32, WriteError> {
    let stream_length = u32::try_from(stream_length).map_err(|_| {
        WriteError::InvalidData("DOC text stream exceeds 32-bit FC space".to_string())
    })?;
    text_fc_start
        .checked_add(stream_length)
        .ok_or_else(|| WriteError::InvalidData("DOC text stream FC range overflows".to_string()))
}

pub(in crate::writer::core) fn validate_header_footer_blocks(
    blocks: &[HeaderFooterBlock],
) -> Result<(), WriteError> {
    if blocks.is_empty() {
        return Err(WriteError::InvalidData(
            "DOC header/footer story requires at least one block".to_string(),
        ));
    }
    if header_block_paragraph_count(blocks) > MAX_HEADER_FOOTER_PARAGRAPHS {
        return Err(WriteError::InvalidData(
            "DOC header/footer story exceeds the paragraph limit".to_string(),
        ));
    }
    let mut state = HeaderValidationState::default();
    for block in blocks {
        match block {
            HeaderFooterBlock::Paragraph(paragraph) => {
                state.validate_paragraph(paragraph)?;
            },
            HeaderFooterBlock::Table(table) => {
                if table.rows.is_empty() {
                    return Err(WriteError::InvalidData(
                        "DOC header/footer tables require at least one row".to_string(),
                    ));
                }
                for row in &table.rows {
                    if row.cells.is_empty() || row.cells.len() > 63 {
                        return Err(WriteError::InvalidData(
                            "DOC header/footer table rows must contain between 1 and 63 cells"
                                .to_string(),
                        ));
                    }
                    if row.formatting.cells.len() != row.cells.len() {
                        return Err(WriteError::InvalidData(
                            "DOC header/footer row formatting must define every cell".to_string(),
                        ));
                    }
                    for cell in &row.cells {
                        if cell.blocks.is_empty() {
                            return Err(WriteError::InvalidData(
                                "DOC header/footer table cells require content".to_string(),
                            ));
                        }
                        validate_header_footer_blocks(&cell.blocks)?;
                        for block in &cell.blocks {
                            if let HeaderFooterBlock::Paragraph(paragraph) = block {
                                state.validate_paragraph(paragraph)?;
                            }
                        }
                    }
                }
            },
        }
    }
    if state.character_count >= 0x7FFF_FFFF {
        return Err(WriteError::InvalidData(
            "DOC header/footer story exceeds the MS-DOC CP limit".to_string(),
        ));
    }
    state.field_state.finish()
}

pub(in crate::writer::core) fn header_block_paragraph_count(blocks: &[HeaderFooterBlock]) -> usize {
    blocks
        .iter()
        .map(|block| match block {
            HeaderFooterBlock::Paragraph(_) => 1,
            HeaderFooterBlock::Table(table) => table
                .rows
                .iter()
                .flat_map(|row| row.cells.iter())
                .map(|cell| header_block_paragraph_count(&cell.blocks))
                .sum(),
        })
        .sum()
}

#[derive(Default)]
struct HeaderValidationState {
    run_count: usize,
    character_count: u32,
    field_state: HeaderFieldState,
}

impl HeaderValidationState {
    fn validate_paragraph(&mut self, paragraph: &HeaderFooterParagraph) -> Result<(), WriteError> {
        self.run_count = self
            .run_count
            .checked_add(paragraph.runs.len())
            .ok_or_else(|| {
                WriteError::InvalidData("DOC header/footer run count overflows".to_string())
            })?;
        if self.run_count > MAX_HEADER_FOOTER_RUNS {
            return Err(WriteError::InvalidData(
                "DOC header/footer story exceeds the run limit".to_string(),
            ));
        }
        for (text, formatting) in &paragraph.runs {
            if text.contains('\r') {
                return Err(WriteError::InvalidData(
                    "DOC header/footer run contains an embedded paragraph mark".to_string(),
                ));
            }
            for character in text.chars() {
                self.field_state.observe(character, formatting)?;
            }
            self.character_count = self
                .character_count
                .checked_add(utf16_code_unit_len(text)?)
                .ok_or_else(|| {
                    WriteError::InvalidData(
                        "DOC header/footer story CP range overflows".to_string(),
                    )
                })?;
        }
        self.character_count = self.character_count.checked_add(1).ok_or_else(|| {
            WriteError::InvalidData("DOC header/footer story CP range overflows".to_string())
        })?;
        Ok(())
    }
}
