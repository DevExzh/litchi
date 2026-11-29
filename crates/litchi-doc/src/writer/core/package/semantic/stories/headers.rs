use crate::sprm_operations::SPRM_C_PIC_LOCATION;
use crate::writer::core::{
    codec,
    model::{
        Builder, FloatingAnchorKind, HeaderFieldState, HeaderFooterBlockData, HeaderStoryData,
        ParagraphFormatting, TextStream, WriteError, checked_text_fc, contains_field_character,
        utf16_code_unit_len,
    },
};
use crate::writer::font_table::FontTableBuilder;
use crate::writer::piece_table::Piece;
impl Builder {
    /// Build header/footer story text and `PlcfHdd`
    ///
    /// Appends header/footer text to `text_stream`, extends CHPX/PAPX entries and pieces.
    /// Returns (`plcfhdd_bytes`, `header_cp_length`). If no header/footer set, returns None.
    pub(in crate::writer::core::package) fn build_header_story(
        &self,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        pieces: &mut Vec<Piece>,
        current_cp_total: &mut u32,
        font_builder: &mut FontTableBuilder,
        header_pic_offsets: &[Option<u32>],
    ) -> Result<Option<HeaderStoryData>, WriteError> {
        // Short-circuit if nothing set
        if self.header_even.is_none()
            && self.header_odd.is_none()
            && self.header_first.is_none()
            && self.footer_even.is_none()
            && self.footer_odd.is_none()
            && self.footer_first.is_none()
            && self.section_header_footers.iter().all(|section| {
                section.odd_header.is_none()
                    && section.even_header.is_none()
                    && section.first_header.is_none()
                    && section.odd_footer.is_none()
                    && section.even_footer.is_none()
                    && section.first_footer.is_none()
            })
        {
            return Ok(None);
        }
        let story_text_start = text_stream.text_len();

        // Build index->paragraph mapping for 12 slots per MS-DOC PlcfHdd / Apache POI:
        //   Slots 0-5:  footnote/endnote separator/continuation stories
        //   Slot 6:     even page header (section 0)
        //   Slot 7:     odd page header (section 0) — "default" when no facing pages
        //   Slot 8:     even page footer (section 0)
        //   Slot 9:     odd page footer (section 0) — "default" when no facing pages
        //   Slot 10:    first page header (section 0)
        //   Slot 11:    first page footer (section 0)
        // PlcfHdd has 14 CPs (12 slot starts + story end + ignored final CP).
        // Verified against LibreOffice DOC writer output.
        let section_count = self.section_header_footers.len().max(1);
        let mut idx_blocks: Vec<Option<&[HeaderFooterBlockData]>> = vec![None; section_count * 12];
        for section in 0..section_count {
            let base = section * 12;
            let selected = self.section_header_footers.get(section);
            idx_blocks[base + 6] = selected
                .and_then(|value| value.even_header.as_deref())
                .or_else(|| {
                    (section == 0)
                        .then_some(self.header_even.as_deref())
                        .flatten()
                });
            idx_blocks[base + 7] = selected
                .and_then(|value| value.odd_header.as_deref())
                .or_else(|| {
                    (section == 0)
                        .then_some(self.header_odd.as_deref())
                        .flatten()
                });
            idx_blocks[base + 10] = selected
                .and_then(|value| value.first_header.as_deref())
                .or_else(|| {
                    (section == 0)
                        .then_some(self.header_first.as_deref())
                        .flatten()
                });
            idx_blocks[base + 8] = selected
                .and_then(|value| value.even_footer.as_deref())
                .or_else(|| {
                    (section == 0)
                        .then_some(self.footer_even.as_deref())
                        .flatten()
                });
            idx_blocks[base + 9] = selected
                .and_then(|value| value.odd_footer.as_deref())
                .or_else(|| {
                    (section == 0)
                        .then_some(self.footer_odd.as_deref())
                        .flatten()
                });
            idx_blocks[base + 11] = selected
                .and_then(|value| value.first_footer.as_deref())
                .or_else(|| {
                    (section == 0)
                        .then_some(self.footer_first.as_deref())
                        .flatten()
                });
        }

        // Local CP within header story (counts only header subdocument)
        // Empty slots consume no CPs. Non-empty header/footer stories contain a content paragraph
        // mark and a separate guard paragraph mark.
        let mut header_cp: u32 = 0;
        let mut cp_starts = Vec::with_capacity(idx_blocks.len());
        let mut field_char_cps = Vec::new();
        let mut shape_anchor_cps: Vec<(u32, FloatingAnchorKind)> = Vec::new();

        for (i, blocks) in idx_blocks.iter().enumerate() {
            cp_starts.push(header_cp);
            if let Some(blocks) = *blocks {
                let mut field_state = HeaderFieldState::default();
                let fc_story_start = checked_text_fc(text_fc_start, text_stream.text_len())?;
                let mut story_chars = 0u32;

                let mut paragraph_index = 0usize;
                for block in blocks {
                    let HeaderFooterBlockData::Paragraph(paragraph) = block else {
                        let HeaderFooterBlockData::Table(table) = block else {
                            unreachable!()
                        };
                        let mut table_cp =
                            current_cp_total.checked_add(story_chars).ok_or_else(|| {
                                WriteError::InvalidData(
                                    "DOC header/footer total CP range overflows".to_string(),
                                )
                            })?;
                        let before = table_cp;
                        let mut ignored_pieces = Vec::new();
                        let mut table_field_char_cps = Vec::new();
                        let mut table_anchor_cps = Vec::new();
                        self.append_table_to_header_story(
                            table,
                            header_pic_offsets,
                            text_fc_start,
                            text_stream,
                            &mut Vec::new(),
                            &mut table_cp,
                            &mut ignored_pieces,
                            chpx_entries,
                            papx_entries,
                            &mut table_field_char_cps,
                            font_builder,
                            None,
                            &mut table_anchor_cps,
                        )?;
                        let delta = table_cp.saturating_sub(before);
                        let story_base = *current_cp_total;
                        field_char_cps.extend(table_field_char_cps.into_iter().map(
                            |(field_cp, character)| {
                                (
                                    header_cp.saturating_add(field_cp.saturating_sub(story_base)),
                                    character,
                                )
                            },
                        ));
                        shape_anchor_cps.extend(table_anchor_cps.into_iter().map(
                            |(anchor_cp, kind)| {
                                (
                                    header_cp.saturating_add(anchor_cp.saturating_sub(story_base)),
                                    kind,
                                )
                            },
                        ));
                        story_chars = story_chars.checked_add(delta).ok_or_else(|| {
                            WriteError::InvalidData(
                                "DOC header/footer story CP range overflows".to_string(),
                            )
                        })?;
                        paragraph_index = paragraph_index
                            .checked_add(header_table_paragraph_count(table))
                            .ok_or_else(|| {
                                WriteError::InvalidData(
                                    "DOC header/footer paragraph count overflows".to_string(),
                                )
                            })?;
                        continue;
                    };
                    // Paragraphs appended by insert_header_text_box /
                    // insert_header_picture hold 0x0008 anchors; record their
                    // story CPs and the anchored item kind.
                    let anchor_kind = self
                        .header_anchors
                        .iter()
                        .find(|anchor| {
                            anchor.slot == i && anchor.paragraph_index == paragraph_index
                        })
                        .map(|anchor| anchor.kind);
                    if let Some(kind) = anchor_kind {
                        shape_anchor_cps.push((header_cp + story_chars, kind));
                    }
                    let fc_para_start = checked_text_fc(text_fc_start, text_stream.text_len())?;
                    let mut paragraph_chars = 0u32;
                    let mut last_chpx = None;

                    for run in &paragraph.runs {
                        let text = &run.text;
                        let formatting = &run.formatting;
                        if let Some(picture_index) = run.picture_index
                            && self
                                .header_pictures
                                .get(picture_index as usize)
                                .is_some_and(|picture| picture.floating.is_some())
                        {
                            shape_anchor_cps.push((
                                header_cp + story_chars + paragraph_chars,
                                FloatingAnchorKind::Picture(picture_index),
                            ));
                        }
                        let run_chars = utf16_code_unit_len(text)?;
                        let mut marker_cp = header_cp
                            .checked_add(story_chars)
                            .and_then(|value| value.checked_add(paragraph_chars))
                            .ok_or_else(|| {
                                WriteError::InvalidData(
                                    "DOC header/footer field CP range overflows".to_string(),
                                )
                            })?;
                        if contains_field_character(text) {
                            for character in text.chars() {
                                if field_state.observe(character, formatting)? {
                                    field_char_cps.push((marker_cp, character as u16));
                                }
                                marker_cp = marker_cp
                                    .checked_add(character.len_utf16() as u32)
                                    .ok_or_else(|| {
                                        WriteError::InvalidData(
                                            "DOC header/footer field CP range overflows"
                                                .to_string(),
                                        )
                                    })?;
                            }
                        } else {
                            // `observe` accepts every other character without
                            // effect, so the walk's only other outcome is
                            // refusing a run that ends past the 32-bit CP range.
                            marker_cp.checked_add(run_chars).ok_or_else(|| {
                                WriteError::InvalidData(
                                    "DOC header/footer field CP range overflows".to_string(),
                                )
                            })?;
                        }
                        if run_chars == 0 {
                            continue;
                        }
                        let run_fc_start = checked_text_fc(text_fc_start, text_stream.text_len())?;
                        text_stream.push_utf16le(text, run_chars);
                        let run_fc_end = checked_text_fc(text_fc_start, text_stream.text_len())?;
                        // Header pictures normally resolve through their
                        // floating drawing shape. Keep an optional legacy
                        // PICF location for callers that explicitly provide
                        // one, but do not invent a duplicate Data-stream
                        // image for native floating pictures.
                        let mut grpprl = codec::build_chpx_grpprl(formatting, font_builder);
                        let picture_index = run.picture_index.or(match anchor_kind {
                            Some(FloatingAnchorKind::Picture(index)) => Some(index),
                            _ => None,
                        });
                        if let Some(pic_index) = picture_index {
                            let pic_offset =
                                header_pic_offsets.get(pic_index as usize).ok_or_else(|| {
                                    WriteError::InvalidData(format!(
                                        "DOC header picture index {pic_index} is out of range"
                                    ))
                                })?;
                            if let Some(pic_offset) = pic_offset {
                                grpprl.extend_from_slice(&SPRM_C_PIC_LOCATION.to_le_bytes());
                                grpprl.extend_from_slice(&pic_offset.to_le_bytes());
                            }
                        }
                        chpx_entries.push((run_fc_start, run_fc_end, grpprl));
                        last_chpx = Some(chpx_entries.len() - 1);
                        paragraph_chars =
                            paragraph_chars.checked_add(run_chars).ok_or_else(|| {
                                WriteError::InvalidData(
                                    "DOC header/footer paragraph CP range overflows".to_string(),
                                )
                            })?;
                    }

                    text_stream.extend_from_slice(&0x000Du16.to_le_bytes());
                    let fc_para_end = checked_text_fc(text_fc_start, text_stream.text_len())?;
                    if let Some(index) = last_chpx {
                        chpx_entries[index].1 = fc_para_end;
                    } else {
                        chpx_entries.push((fc_para_start, fc_para_end, Vec::new()));
                    }
                    papx_entries.push((
                        fc_para_start,
                        fc_para_end,
                        codec::build_papx_grpprl(&paragraph.formatting),
                    ));
                    story_chars = story_chars
                        .checked_add(paragraph_chars)
                        .and_then(|value| value.checked_add(1))
                        .ok_or_else(|| {
                            WriteError::InvalidData(
                                "DOC header/footer story CP range overflows".to_string(),
                            )
                        })?;
                    paragraph_index = paragraph_index.checked_add(1).ok_or_else(|| {
                        WriteError::InvalidData(
                            "DOC header/footer paragraph count overflows".to_string(),
                        )
                    })?;
                }

                // Guard paragraph mark required between stories.
                let fc_guard_start = checked_text_fc(text_fc_start, text_stream.text_len())?;
                text_stream.extend_from_slice(&0x000Du16.to_le_bytes());
                let fc_guard_end = checked_text_fc(text_fc_start, text_stream.text_len())?;
                chpx_entries.push((fc_guard_start, fc_guard_end, Vec::new()));
                papx_entries.push((
                    fc_guard_start,
                    fc_guard_end,
                    codec::build_papx_grpprl(&ParagraphFormatting::default()),
                ));
                story_chars = story_chars.checked_add(1).ok_or_else(|| {
                    WriteError::InvalidData(
                        "DOC header/footer story CP range overflows".to_string(),
                    )
                })?;

                let cp_story_end = current_cp_total.checked_add(story_chars).ok_or_else(|| {
                    WriteError::InvalidData(
                        "DOC header/footer total CP range overflows".to_string(),
                    )
                })?;
                pieces.push(Piece::new(
                    *current_cp_total,
                    cp_story_end,
                    fc_story_start,
                    true,
                ));
                *current_cp_total = cp_story_end;
                header_cp = header_cp.checked_add(story_chars).ok_or_else(|| {
                    WriteError::InvalidData(
                        "DOC header/footer subdocument CP range overflows".to_string(),
                    )
                })?;
                field_state.finish()?;
            }
        }

        // The header subdocument ends with an extra paragraph mark. The second-to-last PlcfHdd
        // CP terminates the final story at ccpHdd - 1; the last CP is ignored.
        let stories_end = header_cp;
        let fc_trailing = text_fc_start + text_stream.text_len() as u32;
        text_stream.extend_from_slice(&0x000Du16.to_le_bytes());
        let fc_trailing_end = fc_trailing + 2;
        chpx_entries.push((fc_trailing, fc_trailing_end, Vec::new()));
        papx_entries.push((
            fc_trailing,
            fc_trailing_end,
            codec::build_papx_grpprl(&ParagraphFormatting::default()),
        ));
        pieces.push(Piece::new(
            *current_cp_total,
            *current_cp_total + 1,
            fc_trailing,
            true,
        ));
        *current_cp_total += 1;
        header_cp += 1;

        let mut plcfhdd = Vec::with_capacity((12 + 2) * 4);
        for cp_start in &cp_starts {
            plcfhdd.extend_from_slice(&cp_start.to_le_bytes());
        }
        plcfhdd.extend_from_slice(&stories_end.to_le_bytes());
        plcfhdd.extend_from_slice(&header_cp.to_le_bytes());

        let fields = if field_char_cps.is_empty() {
            Vec::new()
        } else {
            crate::writer::fields::build_plcffld(
                &field_char_cps,
                header_cp,
                &text_stream.text()[story_text_start..],
            )?
        };
        Ok(Some(HeaderStoryData {
            plcfhdd,
            fields,
            char_count: header_cp,
            shape_anchor_cps,
        }))
    }
}

fn header_table_paragraph_count(table: &crate::writer::core::model::WritableTable) -> usize {
    table
        .rows
        .iter()
        .flat_map(|row| row.cells.iter())
        .map(|cell| {
            cell.paragraphs.len()
                + cell
                    .nested_tables
                    .iter()
                    .map(header_table_paragraph_count)
                    .sum::<usize>()
        })
        .sum::<usize>()
        .saturating_add(1)
}
