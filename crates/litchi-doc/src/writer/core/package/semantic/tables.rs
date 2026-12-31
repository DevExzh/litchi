use crate::sprm_operations::SPRM_C_PIC_LOCATION;
use crate::writer::core::{
    codec,
    model::{
        Builder, FloatingAnchorKind, RevisionWriterData, TableCell, TextRun, TextStream,
        WritableParagraph, WriteError, WriterPicture, contains_field_character,
        utf16_code_unit_len,
    },
};
use crate::writer::font_table::FontTableBuilder;
use crate::writer::piece_table::Piece;

#[derive(Clone, Copy)]
enum PictureSource<'a> {
    Main(&'a [WriterPicture]),
    Header(&'a [WriterPicture], &'a [Option<u32>]),
}

impl Builder {
    pub(in crate::writer::core::package) fn append_tables_to_main_story(
        &self,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
    ) -> Result<(), WriteError> {
        let mut ignored_header_anchors = Vec::new();
        for (index, table) in self.tables.iter().enumerate() {
            if self.flow_tables.iter().any(|(_, flow)| *flow == index) {
                continue;
            }
            self.append_table_with_source(
                table,
                PictureSource::Main(&self.pictures),
                text_fc_start,
                text_stream,
                data_stream,
                current_cp,
                pieces,
                chpx_entries,
                papx_entries,
                field_char_cps,
                font_builder,
                revision_data,
                &mut ignored_header_anchors,
            )?;
        }
        Ok(())
    }

    /// Appends one table, followed by the paragraph that ends it.
    pub(in crate::writer::core::package) fn append_table_to_main_story(
        &self,
        table: &crate::writer::core::model::WritableTable,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
    ) -> Result<(), WriteError> {
        let mut ignored_header_anchors = Vec::new();
        self.append_table_with_source(
            table,
            PictureSource::Main(&self.pictures),
            text_fc_start,
            text_stream,
            data_stream,
            current_cp,
            pieces,
            chpx_entries,
            papx_entries,
            field_char_cps,
            font_builder,
            revision_data,
            &mut ignored_header_anchors,
        )
    }

    #[allow(
        clippy::too_many_arguments,
        reason = "header table serialization threads bounded output and story indexes"
    )]
    pub(in crate::writer::core::package) fn append_table_to_header_story(
        &self,
        table: &crate::writer::core::model::WritableTable,
        header_pic_offsets: &[Option<u32>],
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
        header_anchor_cps: &mut Vec<(u32, FloatingAnchorKind)>,
    ) -> Result<(), WriteError> {
        self.append_table_with_source(
            table,
            PictureSource::Header(&self.header_pictures, header_pic_offsets),
            text_fc_start,
            text_stream,
            data_stream,
            current_cp,
            pieces,
            chpx_entries,
            papx_entries,
            field_char_cps,
            font_builder,
            revision_data,
            header_anchor_cps,
        )
    }

    #[allow(
        clippy::too_many_arguments,
        reason = "table serialization threads bounded output and story indexes"
    )]
    fn append_table_with_source(
        &self,
        table: &crate::writer::core::model::WritableTable,
        pictures: PictureSource<'_>,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
        header_anchor_cps: &mut Vec<(u32, FloatingAnchorKind)>,
    ) -> Result<(), WriteError> {
        {
            let mut encountered_body_row = false;
            let mut vertical_merges = table
                .rows
                .first()
                .map(|row| vec![false; row.cells.len()])
                .unwrap_or_default();
            for row in &table.rows {
                let column_count = row.cells.len();
                if !(1..=63).contains(&column_count) {
                    return Err(WriteError::InvalidData(
                        "DOC table rows must contain between 1 and 63 cells".to_string(),
                    ));
                }
                if row.formatting.cells.len() != column_count {
                    return Err(WriteError::InvalidData(
                        "DOC table row formatting must define every cell".to_string(),
                    ));
                }
                if row.formatting.is_header && encountered_body_row {
                    return Err(WriteError::InvalidData(
                        "DOC header rows must form a contiguous prefix of the table".to_string(),
                    ));
                }
                encountered_body_row |= !row.formatting.is_header;
                for (index, cell) in row.formatting.cells.iter().enumerate() {
                    match cell.vertical_merge {
                        crate::parts::tap::VerticalMergeStatus::None => {
                            vertical_merges[index] = false;
                        },
                        crate::parts::tap::VerticalMergeStatus::First => {
                            vertical_merges[index] = true;
                        },
                        crate::parts::tap::VerticalMergeStatus::Merged => {
                            if !vertical_merges[index] {
                                return Err(WriteError::InvalidData(format!(
                                    "DOC cell {index} continues a vertical merge that was not started"
                                )));
                            }
                        },
                    }
                }
                for cell in &row.cells {
                    self.append_table_cell(
                        cell,
                        1,
                        pictures,
                        text_fc_start,
                        text_stream,
                        data_stream,
                        current_cp,
                        pieces,
                        chpx_entries,
                        papx_entries,
                        field_char_cps,
                        font_builder,
                        revision_data,
                        header_anchor_cps,
                    )?;
                }

                let fc_start = text_fc_start
                    .checked_add(u32::try_from(text_stream.text_len()).map_err(|_| {
                        WriteError::InvalidData(
                            "DOC text stream exceeds 32-bit FC space".to_string(),
                        )
                    })?)
                    .ok_or_else(|| {
                        WriteError::InvalidData("DOC table row FC overflows".to_string())
                    })?;
                text_stream.extend_from_slice(&0x0007u16.to_le_bytes());
                let fc_end = fc_start.checked_add(2).ok_or_else(|| {
                    WriteError::InvalidData("DOC table row FC overflows".to_string())
                })?;
                chpx_entries.push((fc_start, fc_end, Vec::new()));
                papx_entries.push((
                    fc_start,
                    fc_end,
                    codec::build_table_row_papx_grpprl_depth(&row.formatting, 1, false)?,
                ));
                let cp_end = current_cp.checked_add(1).ok_or_else(|| {
                    WriteError::InvalidData("DOC table CP range overflows".to_string())
                })?;
                pieces.push(Piece::new(*current_cp, cp_end, fc_start, true));
                *current_cp = cp_end;
            }

            // The main document must end in U+000D. A non-table paragraph also
            // separates adjacent writer table objects into distinct tables.
            Self::append_empty_main_paragraph(
                text_fc_start,
                text_stream,
                current_cp,
                pieces,
                chpx_entries,
                papx_entries,
            )?;
        }
        Ok(())
    }

    #[allow(
        clippy::too_many_arguments,
        reason = "table serialization threads bounded output streams and indexes"
    )]
    fn append_table_cell(
        &self,
        cell: &TableCell,
        depth: i32,
        pictures: PictureSource<'_>,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
        header_anchor_cps: &mut Vec<(u32, FloatingAnchorKind)>,
    ) -> Result<(), WriteError> {
        if cell.paragraphs.is_empty() {
            return Err(WriteError::InvalidData(
                "DOC table cells must contain at least one paragraph".to_string(),
            ));
        }
        let mut children = cell.nested_tables.iter().peekable();
        let count = cell.paragraphs.len();
        for index in 0..=count {
            while let Some(nested) =
                children.next_if(|t| index == count || t.after_paragraphs == Some(index))
            {
                self.append_nested_table(
                    nested,
                    depth + 1,
                    pictures,
                    text_fc_start,
                    text_stream,
                    data_stream,
                    current_cp,
                    pieces,
                    chpx_entries,
                    papx_entries,
                    field_char_cps,
                    font_builder,
                    revision_data,
                    header_anchor_cps,
                )?;
            }
            let Some(paragraph) = cell.paragraphs.get(index) else {
                break;
            };
            let last = index + 1 == count && children.peek().is_none();
            let terminator = if last { 0x0007 } else { 0x000D };
            self.append_table_paragraph_with_depth(
                paragraph,
                terminator,
                depth,
                pictures,
                depth > 1 && last,
                false,
                text_fc_start,
                text_stream,
                data_stream,
                current_cp,
                pieces,
                chpx_entries,
                papx_entries,
                field_char_cps,
                font_builder,
                revision_data,
                header_anchor_cps,
            )?;
            if last {
                return Ok(());
            }
        }
        // A table at the end of a cell needs a separate outer cell mark.
        {
            let paragraph = WritableParagraph {
                references: Vec::new(),
                runs: vec![TextRun {
                    text: String::new(),
                    formatting: crate::writer::core::model::CharacterFormatting::default(),
                    picture_index: None,
                    shape_index: None,
                }],
                formatting: crate::writer::core::model::ParagraphFormatting {
                    open_table_cell_mark: Some(true),
                    ..crate::writer::core::model::ParagraphFormatting::default()
                },
            };
            self.append_table_paragraph_with_depth(
                &paragraph,
                0x0007,
                depth,
                pictures,
                false,
                true,
                text_fc_start,
                text_stream,
                data_stream,
                current_cp,
                pieces,
                chpx_entries,
                papx_entries,
                field_char_cps,
                font_builder,
                revision_data,
                header_anchor_cps,
            )?;
        }
        Ok(())
    }

    #[allow(
        clippy::too_many_arguments,
        reason = "nested table serialization threads bounded output streams and indexes"
    )]
    fn append_nested_table(
        &self,
        table: &crate::writer::core::model::WritableTable,
        depth: i32,
        pictures: PictureSource<'_>,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
        header_anchor_cps: &mut Vec<(u32, FloatingAnchorKind)>,
    ) -> Result<(), WriteError> {
        let mut encountered_body_row = false;
        let mut vertical_merges = table
            .rows
            .first()
            .map(|row| vec![false; row.cells.len()])
            .unwrap_or_default();
        for row in &table.rows {
            let column_count = row.cells.len();
            if !(1..=63).contains(&column_count) {
                return Err(WriteError::InvalidData(
                    "DOC nested table rows must contain between 1 and 63 cells".to_string(),
                ));
            }
            if row.formatting.cells.len() != column_count {
                return Err(WriteError::InvalidData(
                    "DOC nested table row formatting must define every cell".to_string(),
                ));
            }
            if row.formatting.is_header && encountered_body_row {
                return Err(WriteError::InvalidData(
                    "DOC nested table header rows must form a contiguous prefix".to_string(),
                ));
            }
            encountered_body_row |= !row.formatting.is_header;
            for (index, formatting) in row.formatting.cells.iter().enumerate() {
                match formatting.vertical_merge {
                    crate::parts::tap::VerticalMergeStatus::None => vertical_merges[index] = false,
                    crate::parts::tap::VerticalMergeStatus::First => vertical_merges[index] = true,
                    crate::parts::tap::VerticalMergeStatus::Merged if !vertical_merges[index] => {
                        return Err(WriteError::InvalidData(
                            "DOC nested table cell continues an unopened vertical merge"
                                .to_string(),
                        ));
                    },
                    crate::parts::tap::VerticalMergeStatus::Merged => {},
                }
            }
            for cell in &row.cells {
                self.append_table_cell(
                    cell,
                    depth,
                    pictures,
                    text_fc_start,
                    text_stream,
                    data_stream,
                    current_cp,
                    pieces,
                    chpx_entries,
                    papx_entries,
                    field_char_cps,
                    font_builder,
                    revision_data,
                    header_anchor_cps,
                )?;
            }
            let fc_start = text_fc_start
                .checked_add(u32::try_from(text_stream.text_len()).map_err(|_| {
                    WriteError::InvalidData(
                        "DOC nested table stream exceeds 32-bit FC space".to_string(),
                    )
                })?)
                .ok_or_else(|| {
                    WriteError::InvalidData("DOC nested table row FC overflows".to_string())
                })?;
            text_stream.extend_from_slice(&0x0007u16.to_le_bytes());
            let fc_end = fc_start.checked_add(2).ok_or_else(|| {
                WriteError::InvalidData("DOC nested table row FC overflows".to_string())
            })?;
            chpx_entries.push((fc_start, fc_end, Vec::new()));
            papx_entries.push((
                fc_start,
                fc_end,
                codec::build_table_row_papx_grpprl_depth(&row.formatting, depth, true)?,
            ));
            let cp_end = current_cp.checked_add(1).ok_or_else(|| {
                WriteError::InvalidData("DOC nested table CP range overflows".to_string())
            })?;
            pieces.push(Piece::new(*current_cp, cp_end, fc_start, true));
            *current_cp = cp_end;
        }
        Ok(())
    }

    #[allow(
        clippy::too_many_arguments,
        reason = "the serializer threads shared bounded output tables through one write step"
    )]
    fn append_table_paragraph_with_depth(
        &self,
        paragraph: &WritableParagraph,
        terminator: u16,
        depth: i32,
        pictures: PictureSource<'_>,
        inner_cell: bool,
        open_cell: bool,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        data_stream: &mut Vec<u8>,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        field_char_cps: &mut Vec<(u32, u16)>,
        font_builder: &mut FontTableBuilder,
        revision_data: Option<&RevisionWriterData>,
        header_anchor_cps: &mut Vec<(u32, FloatingAnchorKind)>,
    ) -> Result<(), WriteError> {
        let fc_start = text_fc_start
            .checked_add(u32::try_from(text_stream.text_len()).map_err(|_| {
                WriteError::InvalidData("DOC text stream exceeds 32-bit FC space".to_string())
            })?)
            .ok_or_else(|| {
                WriteError::InvalidData("DOC table paragraph FC overflows".to_string())
            })?;
        let mut paragraph_cps = 0u32;
        let mut last_chpx = None;
        let mut note_end = None;
        for item in paragraph.items() {
            let run = match item {
                crate::writer::core::model::Item::Run(run) => run,
                crate::writer::core::model::Item::Reference(reference, _) => {
                    note_end = self.write_reference(
                        reference,
                        text_fc_start,
                        text_stream,
                        chpx_entries,
                        font_builder,
                    )?;
                    paragraph_cps += 1;
                    continue;
                },
            };
            let run_fc_start = text_fc_start
                .checked_add(u32::try_from(text_stream.text_len()).map_err(|_| {
                    WriteError::InvalidData("DOC text stream exceeds 32-bit FC space".to_string())
                })?)
                .ok_or_else(|| WriteError::InvalidData("DOC table run FC overflows".to_string()))?;
            let run_text = match run.picture_index {
                Some(picture_index) => {
                    let floating = match pictures {
                        PictureSource::Main(entries) | PictureSource::Header(entries, _) => entries
                            .get(picture_index as usize)
                            .is_some_and(|entry| entry.floating.is_some()),
                    };
                    if floating { "\u{0008}" } else { "\u{0001}" }
                },
                None => &run.text,
            };
            let run_cps = utf16_code_unit_len(run_text)?;
            let mut grpprl =
                codec::build_revision_chpx_grpprl(&run.formatting, font_builder, revision_data)?;
            if let Some(picture_index) = run.picture_index {
                let pic_offset = match pictures {
                    PictureSource::Main(entries) => {
                        let entry = entries.get(picture_index as usize).ok_or_else(|| {
                            WriteError::InvalidData(format!(
                                "DOC picture index {picture_index} is out of range"
                            ))
                        })?;
                        if entry.floating.is_some() {
                            None
                        } else {
                            let pic_offset = u32::try_from(data_stream.len()).map_err(|_| {
                                WriteError::InvalidData(
                                    "DOC Data stream exceeds 32-bit FC space".to_string(),
                                )
                            })?;
                            crate::writer::images::write_picture_block(
                                &entry.picture,
                                entry.shape_id,
                                data_stream,
                                litchi_odraw::image::Limits::default(),
                            )?;
                            Some(pic_offset)
                        }
                    },
                    PictureSource::Header(_, offsets) => offsets
                        .get(picture_index as usize)
                        .copied()
                        .ok_or_else(|| {
                            WriteError::InvalidData(format!(
                                "DOC header picture index {picture_index} is out of range"
                            ))
                        })?,
                };
                if let Some(pic_offset) = pic_offset {
                    grpprl.extend_from_slice(&SPRM_C_PIC_LOCATION.to_le_bytes());
                    grpprl.extend_from_slice(&pic_offset.to_le_bytes());
                }
                let floating = match pictures {
                    PictureSource::Main(entries) | PictureSource::Header(entries, _) => entries
                        .get(picture_index as usize)
                        .is_some_and(|entry| entry.floating.is_some()),
                };
                if floating {
                    header_anchor_cps.push((
                        current_cp.saturating_add(paragraph_cps),
                        FloatingAnchorKind::Picture(picture_index),
                    ));
                }
            }
            if contains_field_character(run_text) {
                let mut offset = 0u32;
                for ch in run_text.chars() {
                    let cp = current_cp
                        .checked_add(paragraph_cps)
                        .and_then(|value| value.checked_add(offset))
                        .ok_or_else(|| {
                            WriteError::InvalidData(
                                "DOC table field character CP overflows".to_string(),
                            )
                        })?;
                    if matches!(ch as u32, 0x0013..=0x0015) {
                        field_char_cps.push((cp, ch as u16));
                    }
                    offset = offset.checked_add(ch.len_utf16() as u32).ok_or_else(|| {
                        WriteError::InvalidData("DOC table run CP range overflows".to_string())
                    })?;
                }
            } else if let Some(last) = run_text.chars().next_back() {
                // Without a field character the walk above records nothing;
                // its only other outcome is refusing a run whose CPs pass the
                // 32-bit range, which the last character's CP decides.
                let last_offset = run_cps - last.len_utf16() as u32;
                current_cp
                    .checked_add(paragraph_cps)
                    .and_then(|value| value.checked_add(last_offset))
                    .ok_or_else(|| {
                        WriteError::InvalidData(
                            "DOC table field character CP overflows".to_string(),
                        )
                    })?;
            }
            text_stream.push_utf16le(run_text, run_cps);
            let run_fc_end = run_fc_start
                .checked_add(run_cps.checked_mul(2).ok_or_else(|| {
                    WriteError::InvalidData("DOC table run FC overflows".to_string())
                })?)
                .ok_or_else(|| WriteError::InvalidData("DOC table run FC overflows".to_string()))?;
            chpx_entries.push((run_fc_start, run_fc_end, grpprl));
            // Word needs a plain cell mark after a picture. Extending the
            // special run through it makes Word lay out adjacent cells twice.
            last_chpx = run
                .picture_index
                .is_none()
                .then_some(chpx_entries.len() - 1);
            paragraph_cps = paragraph_cps.checked_add(run_cps).ok_or_else(|| {
                WriteError::InvalidData("DOC table paragraph CP range overflows".to_string())
            })?;
        }
        text_stream.extend_from_slice(&terminator.to_le_bytes());
        let fc_end = text_fc_start
            .checked_add(u32::try_from(text_stream.text_len()).map_err(|_| {
                WriteError::InvalidData("DOC text stream exceeds 32-bit FC space".to_string())
            })?)
            .ok_or_else(|| {
                WriteError::InvalidData("DOC table paragraph FC overflows".to_string())
            })?;
        if let Some(end) = note_end {
            chpx_entries.push((fc_end - 2, fc_end, end.encode(false, font_builder)?));
        } else if let Some(index) = last_chpx {
            chpx_entries[index].1 = fc_end;
        } else {
            chpx_entries.push((fc_end - 2, fc_end, Vec::new()));
        }
        let mut papx = codec::build_revision_papx_grpprl(&paragraph.formatting, revision_data)?;
        codec::append_table_depth_sprms_with_flags(&mut papx, depth, inner_cell, false, open_cell);
        papx_entries.push((fc_start, fc_end, papx));
        let cp_end = current_cp
            .checked_add(paragraph_cps)
            .and_then(|value| value.checked_add(1))
            .ok_or_else(|| {
                WriteError::InvalidData("DOC table paragraph CP range overflows".to_string())
            })?;
        pieces.push(Piece::new(*current_cp, cp_end, fc_start, true));
        *current_cp = cp_end;
        Ok(())
    }

    pub(in crate::writer::core::package) fn append_empty_main_paragraph(
        text_fc_start: u32,
        text_stream: &mut TextStream,
        current_cp: &mut u32,
        pieces: &mut Vec<Piece>,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
    ) -> Result<(), WriteError> {
        let fc_start = text_fc_start
            .checked_add(u32::try_from(text_stream.text_len()).map_err(|_| {
                WriteError::InvalidData("DOC text stream exceeds 32-bit FC space".to_string())
            })?)
            .ok_or_else(|| {
                WriteError::InvalidData("DOC final paragraph FC overflows".to_string())
            })?;
        text_stream.extend_from_slice(&0x000Du16.to_le_bytes());
        let fc_end = fc_start.checked_add(2).ok_or_else(|| {
            WriteError::InvalidData("DOC final paragraph FC overflows".to_string())
        })?;
        chpx_entries.push((fc_start, fc_end, Vec::new()));
        papx_entries.push((fc_start, fc_end, Vec::new()));
        let cp_end = current_cp.checked_add(1).ok_or_else(|| {
            WriteError::InvalidData("DOC final paragraph CP overflows".to_string())
        })?;
        pieces.push(Piece::new(*current_cp, cp_end, fc_start, true));
        *current_cp = cp_end;
        Ok(())
    }
}

#[test]
fn picture_formatting_stops_before_the_cell_mark() {
    use crate::writer::{ParagraphItem, Picture};

    let mut writer = Builder::new();
    let table = writer.add_table(1, 2).unwrap();
    let picture = Picture::from_parts(b"\x89PNG".to_vec(), 720, 360).unwrap();
    writer
        .set_table_cell_paragraph_items(
            table,
            0,
            0,
            vec![ParagraphItem::Picture(picture, Default::default())],
            Default::default(),
        )
        .unwrap();
    writer.set_table_cell_text(table, 0, 1, "next").unwrap();

    let mut text = TextStream::try_new(0, 0).unwrap();
    let mut chpx = Vec::new();
    writer
        .append_tables_to_main_story(
            0,
            &mut text,
            &mut Vec::new(),
            &mut 0,
            &mut Vec::new(),
            &mut chpx,
            &mut Vec::new(),
            &mut Vec::new(),
            &mut FontTableBuilder::new(),
            None,
        )
        .unwrap();
    assert_eq!(&text.text()[..6], b"\x01\0\x07\0n\0");
    assert_eq!(chpx[0].1, 2);
    assert_eq!(chpx[1], (2, 4, Vec::new()));
}
