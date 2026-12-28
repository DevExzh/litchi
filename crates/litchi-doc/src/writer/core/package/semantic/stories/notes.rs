use crate::writer::core::model::FormattedNote;
use crate::writer::core::{
    codec,
    model::{
        Builder, CharacterFormatting, NoteStoryData, ParagraphFormatting, TextStream, WriteError,
        checked_text_fc, utf16_code_unit_len,
    },
};
use crate::writer::font_table::FontTableBuilder;
use crate::writer::piece_table::Piece;
impl Builder {
    /// Build footnote or endnote subdocument text and PLCFs.
    ///
    /// Per MS-DOC spec:
    /// - Each note text MUST begin with U+0002 (auto-numbered reference mark) with fSpec=1
    /// - `PlcffndRef` final CP MUST equal `ccp_text` (main document character count)
    /// - `PlcffndTxt` CPs are relative to the note subdocument start
    ///
    /// `actual_ref_cps`: actual CPs in main doc where U+0002 refs were injected (entry order).
    /// `ccp_text`: FibRgLw97.ccpText — needed for the mandatory final CP in `PlcffndRef`.
    pub(in crate::writer::core::package) fn build_note_story(
        entries: &[FormattedNote],
        actual_ref_cps: &[u32],
        ccp_text: u32,
        text_fc_start: u32,
        text_stream: &mut TextStream,
        chpx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        papx_entries: &mut Vec<(u32, u32, Vec<u8>)>,
        pieces: &mut Vec<Piece>,
        current_cp_total: &mut u32,
        font_builder: &mut FontTableBuilder,
    ) -> Result<Option<NoteStoryData>, WriteError> {
        if entries.is_empty() {
            return Ok(None);
        }
        if entries.len() != actual_ref_cps.len() {
            return Err(WriteError::InvalidData(
                "every DOC note must have a reference in the main document".to_string(),
            ));
        }

        let mut ordered = entries
            .iter()
            .zip(actual_ref_cps.iter().copied())
            .collect::<Vec<_>>();
        ordered.sort_by_key(|(_, cp)| *cp);
        if ordered.windows(2).any(|pair| pair[0].1 == pair[1].1) {
            return Err(WriteError::InvalidData(
                "DOC note references must have unique character positions".to_string(),
            ));
        }
        if ordered.iter().any(|(_, cp)| *cp >= ccp_text) {
            return Err(WriteError::InvalidData(
                "DOC note reference lies outside the main document".to_string(),
            ));
        }

        let mut note_cp: u32 = 0;
        // PlcffndTxt: n story starts, one story terminator, and one ignored final CP.
        let mut txt_cps: Vec<u32> = vec![0];

        let mut plain = [(0, ParagraphFormatting::default())];
        for (note, _) in &ordered {
            let entry = &note.entry;
            let fc_para_start = checked_text_fc(text_fc_start, text_stream.text_len())?;

            // 1) Auto-numbered reference mark U+0002 with fSpec=1 CHPX
            //    This is what Word displays as the footnote number in the note area.
            let fc_ref = fc_para_start;
            text_stream.extend_from_slice(&0x0002u16.to_le_bytes());
            let fc_ref_end = fc_ref + 2;
            let ref_grpprl = note.mark.encode(true, font_builder)?;
            chpx_entries.push((fc_ref, fc_ref_end, ref_grpprl));

            // Each paragraph has its own PAPX and end mark. The piece and
            // note text PLCF span all paragraphs up to the next citation.
            let mut start = fc_para_start;
            let paragraphs = if note.paragraphs.is_empty() {
                plain[0].0 = entry.runs.len();
                &plain[..]
            } else {
                &note.paragraphs
            };
            let mut first = 0;
            for (end, format) in paragraphs {
                let runs = entry.runs.get(first..*end).ok_or_else(invalid_paragraphs)?;
                let mut append =
                    |text: &str, formatting: &CharacterFormatting| -> Result<(), WriteError> {
                        let run_chars = utf16_code_unit_len(text)?;
                        let fc = checked_text_fc(text_fc_start, text_stream.text_len())?;
                        text_stream.push_utf16le(text, run_chars);
                        chpx_entries.push((
                            fc,
                            checked_text_fc(text_fc_start, text_stream.text_len())?,
                            codec::build_chpx_grpprl(formatting, font_builder)?,
                        ));
                        Ok(())
                    };
                if entry.runs.is_empty() && note.paragraphs.is_empty() {
                    append(&entry.text, &CharacterFormatting::default())?;
                } else {
                    for (text, formatting) in runs {
                        append(text, formatting)?;
                    }
                }
                text_stream.extend_from_slice(&0x000Du16.to_le_bytes());
                let limit = checked_text_fc(text_fc_start, text_stream.text_len())?;
                if runs.is_empty() && !note.paragraphs.is_empty() {
                    // Never extend the automatic number into an empty paragraph.
                    chpx_entries.push((limit - 2, limit, Vec::new()));
                } else if let Some(last) = chpx_entries.last_mut() {
                    last.1 = limit;
                }
                papx_entries.push((start, limit, codec::build_papx_grpprl(format)));
                start = limit;
                first = *end;
            }
            if first != entry.runs.len() {
                return Err(invalid_paragraphs());
            }
            let total_chars = (start - fc_para_start) / 2;
            pieces.push(Piece::new(
                *current_cp_total,
                *current_cp_total + total_chars,
                fc_para_start,
                true,
            ));
            *current_cp_total += total_chars;
            note_cp += total_chars;

            txt_cps.push(note_cp);
        }

        // Trailing guard paragraph mark — mandatory per MS-DOC spec:
        // "The entire footnote subdocument MUST end with a paragraph mark."
        // This is an EXTRA paragraph mark beyond the last footnote's own \r.
        // LibreOffice and POI both write this guard.
        {
            let fc_guard = checked_text_fc(text_fc_start, text_stream.text_len())?;
            text_stream.extend_from_slice(&0x000Du16.to_le_bytes());
            let fc_guard_end = fc_guard + 2;
            chpx_entries.push((fc_guard, fc_guard_end, Vec::new()));
            papx_entries.push((
                fc_guard,
                fc_guard_end,
                codec::build_papx_grpprl(&ParagraphFormatting::default()),
            ));
            pieces.push(Piece::new(
                *current_cp_total,
                *current_cp_total + 1,
                fc_guard,
                true,
            ));
            *current_cp_total += 1;
            note_cp += 1;
            txt_cps.push(note_cp);
        }

        // PlcffndRef: actual reference CPs + mandatory final CP = ccpText
        let mut ref_cps = ordered.iter().map(|(_, cp)| *cp).collect::<Vec<_>>();
        ref_cps.push(ccp_text);

        // Serialize PlcffndRef: (n+1) CPs then n FRDs (2 bytes each)
        let mut plcf_ref = Vec::with_capacity(ref_cps.len() * 4 + entries.len() * 2);
        for cp in &ref_cps {
            plcf_ref.extend_from_slice(&cp.to_le_bytes());
        }
        // FRD nAuto is nonzero for an automatically numbered note.
        for (note, _) in &ordered {
            let entry = &note.entry;
            plcf_ref.extend_from_slice(&entry.number.max(1).to_le_bytes());
        }

        // Serialize PlcffndTxt: (n+2) CPs for n footnotes (n stories + 1 guard + 1 final)
        let mut plcf_txt = Vec::with_capacity(txt_cps.len() * 4);
        for cp in &txt_cps {
            plcf_txt.extend_from_slice(&cp.to_le_bytes());
        }

        Ok(Some((plcf_ref, plcf_txt, note_cp)))
    }
}

fn invalid_paragraphs() -> WriteError {
    WriteError::InvalidData("DOC note paragraphs must cover the runs in order".to_string())
}
