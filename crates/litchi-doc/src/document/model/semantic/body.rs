//! Borrowed queries over the ordinary main-story body.

use super::prelude::*;

/// A borrowed, allocation-free traversal of ordinary main-story paragraphs.
///
/// The iterator follows the same source-body rules as
/// [`crate::Package::body_paragraphs`]: only carriage returns outside
/// table PAPX runs emit paragraphs, cell markers reset the source boundary,
/// and an unterminated trailing fragment is not emitted. Each item borrows the
/// decoded text owned by the source [`Document`].
pub struct BodyParagraphs<'a> {
    text: &'a str,
    pap_bin_table: Option<&'a crate::parts::pap_bin_table::PapBinTable>,
    story_end: u32,
    current_cp: u32,
    cursor_byte: usize,
    paragraph_start_byte: usize,
    paragraph_start_cp: u32,
    finished: bool,
}

impl<'a> BodyParagraphs<'a> {
    fn new(document: &'a Document) -> Self {
        let (_, story_end) = document.0.fib.get_main_doc_range();
        Self {
            text: document.0.text_extractor.text(),
            pap_bin_table: document.0.pap_bin_table.as_ref(),
            story_end,
            current_cp: 0,
            cursor_byte: 0,
            paragraph_start_byte: 0,
            paragraph_start_cp: 0,
            finished: false,
        }
    }

    fn error<T>(&mut self, message: &'static str) -> Option<Result<T>> {
        self.finished = true;
        Some(Err(PackageError::Corrupted(message.to_string())))
    }
}

impl<'a> Iterator for BodyParagraphs<'a> {
    type Item = Result<&'a str>;

    fn next(&mut self) -> Option<Self::Item> {
        self.next_with_start()
            .map(|paragraph| paragraph.map(|(text, _)| text))
    }
}

impl<'a> BodyParagraphs<'a> {
    /// The next paragraph's text with the character position it starts at.
    fn next_with_start(&mut self) -> Option<Result<(&'a str, u32)>> {
        self.next_span()
            .map(|paragraph| paragraph.map(|(span, start)| (&self.text[span], start)))
    }

    /// The next paragraph's byte range in the decoded text, with the
    /// character position it starts at.
    fn next_span(&mut self) -> Option<Result<(std::ops::Range<usize>, u32)>> {
        if self.finished {
            return None;
        }

        loop {
            if self.current_cp >= self.story_end {
                self.finished = true;
                return None;
            }

            let Some(character) = self.text[self.cursor_byte..].chars().next() else {
                return self
                    .error("decoded document text has an inconsistent main-story CP length");
            };
            let byte = self.cursor_byte;
            self.cursor_byte += character.len_utf8();

            let width = match character.len_utf16() {
                1 => 1,
                2 => 2,
                _ => return self.error("DOC character width does not fit in a CP"),
            };
            let cp = self.current_cp;
            let Some(next_cp) = cp.checked_add(width) else {
                return self.error("DOC main-story CP length overflowed");
            };
            if next_cp > self.story_end {
                return self.error("DOC main-story range splits a decoded character");
            }

            self.current_cp = next_cp;
            match character {
                '\r' => {
                    let in_table = self
                        .pap_bin_table
                        .and_then(|table| table.properties_at(cp))
                        .is_some_and(|properties| properties.in_table);
                    let start = self.paragraph_start_byte;
                    let start_cp = self.paragraph_start_cp;
                    self.paragraph_start_byte = self.cursor_byte;
                    self.paragraph_start_cp = next_cp;
                    if in_table {
                        continue;
                    }
                    return Some(Ok((start..byte, start_cp)));
                },
                '\u{7}' => {
                    // A table-cell marker closes the current cell and never
                    // contributes an ordinary body paragraph.
                    self.paragraph_start_byte = self.cursor_byte;
                    self.paragraph_start_cp = next_cp;
                },
                _ => {},
            }
        }
    }
}

impl Document {
    /// Return an allocation-free traversal of ordinary main-story paragraphs.
    #[must_use]
    pub fn body_paragraphs(&self) -> BodyParagraphs<'_> {
        BodyParagraphs::new(self)
    }

    /// The ordinary main-story paragraphs of [`Self::body_paragraphs`] as
    /// Word displays them: each special character shows what
    /// [`crate::Run::displayed_text`] gives for it.
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::body_paragraphs`].
    pub fn body_paragraph_displayed_texts(&self) -> Result<Vec<String>> {
        let mut paragraphs = BodyParagraphs::new(self);
        let mut texts = Vec::new();
        while let Some(paragraph) = paragraphs.next_with_start() {
            let (text, start_cp) = paragraph?;
            texts.push(self.displayed(text, start_cp));
        }
        Ok(texts)
    }

    /// `text`, which starts at `start_cp`, as Word displays it.
    fn displayed(&self, text: &str, start_cp: u32) -> String {
        let Some(table) = self.0.chp_bin_table.as_ref() else {
            return crate::parts::text::display_text_breaks(text).into_owned();
        };
        let end_cp = text
            .encode_utf16()
            .count()
            .try_into()
            .map_or(u32::MAX, |units: u32| start_cp.saturating_add(units));
        let mut special = table
            .stored_runs_in_range(start_cp, end_cp)
            .iter()
            .filter(|run| {
                run.properties.is_spec || run.properties.is_revision_deleted == Some(true)
            })
            .peekable();
        if special.peek().is_none() {
            return crate::parts::text::display_text_breaks(text).into_owned();
        }
        let mut output = String::with_capacity(text.len());
        let mut segment_start = 0usize;
        let mut segment_cp = start_cp;
        for run in special {
            let from = run.start_cp.max(start_cp);
            let to = run.end_cp.min(end_cp);
            let tail = &text[segment_start..];
            let (Some(begin), Some(end)) = (
                byte_at(tail, segment_cp, from),
                byte_at(tail, segment_cp, to),
            ) else {
                continue;
            };
            segment_cp = to;
            let (from, to) = (segment_start + begin, segment_start + end);
            output.push_str(&crate::parts::text::display_text_breaks(
                &text[segment_start..from],
            ));
            if run.properties.is_revision_deleted != Some(true) {
                output.push_str(&crate::paragraph::displayed(
                    &text[from..to],
                    &run.properties,
                ));
            }
            segment_start = to;
        }
        output.push_str(&crate::parts::text::display_text_breaks(
            &text[segment_start..],
        ));
        output
    }

    /// Return the number of ordinary paragraphs in the main story.
    ///
    /// A paragraph is emitted at a main-story carriage return whose PAPX is
    /// outside a table. Table-cell paragraph marks and cell marks are skipped,
    /// exactly as they are by [`crate::Package::body_paragraphs`]. A
    /// trailing unterminated text fragment is not a paragraph in the DOC
    /// source model.
    pub fn body_paragraph_count(&self) -> Result<usize> {
        self.body_paragraphs().try_fold(0usize, |count, paragraph| {
            paragraph?;
            count.checked_add(1).ok_or_else(|| {
                PackageError::Corrupted("DOC paragraph count overflowed".to_string())
            })
        })
    }

    /// Locate an indexed body paragraph in the CR-terminated paragraph
    /// sequence used by the binary text editor. A section-mark paragraph or
    /// unterminated fragment has no ordinary edit slot.
    pub fn body_edit_position(&self, position: Position) -> Result<Option<Position>> {
        let blocks = self.body_blocks()?;
        let Some(block) = blocks.get_kind(crate::StoryBlockKind::Paragraph, position) else {
            return Ok(None);
        };
        let range = block.cp_range();
        let Some(expected) = blocks.paragraph_text(position) else {
            return Ok(None);
        };
        let spans = self.body_paragraph_spans()?;
        let ordinal = spans.partition_point(|(start, _)| *start < range.start());
        Ok(spans.get(ordinal).and_then(|(start, span)| {
            (*start == range.start() && self.0.text_extractor.text()[span.clone()] == *expected)
                .then(|| Position::new(ordinal))
        }))
    }

    /// Separate character formatting of the paragraph mark, when its own run starts there.
    #[must_use]
    pub fn paragraph_mark(
        &self,
        paragraph: &Paragraph,
    ) -> Option<&crate::parts::chp::CharacterProperties> {
        let end = paragraph.cp_range()?.end();
        let at = paragraph.content_cp_range()?.end();
        if at == end {
            return None;
        }
        let run = self
            .0
            .chp_bin_table
            .as_ref()?
            .stored_runs_in_range(at, end)
            .first()?;
        (run.start_cp == at && !run.direct_grpprl.is_empty()).then_some(&run.properties)
    }

    /// Resolve relative mark toggles against the paragraph
    /// and character styles. Use the result only for directly present toggles.
    #[must_use]
    pub fn paragraph_mark_toggles(
        &self,
        paragraph: &Paragraph,
    ) -> Option<crate::parts::chp::CharacterProperties> {
        use crate::parts::paragraph_extractor::cascade_character_properties_with_table;
        let at = paragraph.content_cp_range()?.end();
        let run = self
            .0
            .chp_bin_table
            .as_ref()?
            .stored_runs_in_range(at, paragraph.cp_range()?.end())
            .first()?;
        if run.start_cp != at || !run.direct_grpprl.iter().any(|b| matches!(b, 0x80 | 0x81)) {
            return None;
        }
        let sheet = self.stylesheet()?;
        let style = paragraph.properties().style_index.unwrap_or(0);
        let baseline = sheet.resolve_paragraph_style_sprms(style).ok()?.2;
        cascade_character_properties_with_table(
            Some(sheet),
            &[],
            &baseline,
            &run.properties,
            &run.direct_grpprl,
        )
        .ok()
    }

    /// The start CP and text span of every ordinary body paragraph, built
    /// once so that each edit lookup is a binary search.
    fn body_paragraph_spans(&self) -> Result<&[(u32, std::ops::Range<usize>)]> {
        if let Some(spans) = self.0.body_paragraph_spans.get() {
            return Ok(spans);
        }
        let mut paragraphs = self.body_paragraphs();
        let mut spans = Vec::new();
        while let Some(entry) = paragraphs.next_span() {
            let (span, start) = entry?;
            spans.push((start, span));
        }
        Ok(self
            .0
            .body_paragraph_spans
            .get_or_init(|| spans.into_boxed_slice()))
    }

    /// Character formatting of a paragraph terminator for transfer, before
    /// any table style. The exposed text runs exclude this character. There
    /// is no separate value for an unterminated paragraph or missing CHPX.
    #[must_use]
    pub fn paragraph_mark_for_conversion(
        &self,
        paragraph: &Paragraph,
    ) -> Option<crate::parts::chp::CharacterProperties> {
        let end = paragraph.cp_range()?.end();
        let mark = paragraph.content_cp_range()?.end();
        if mark == end {
            return None;
        }
        let run = self
            .0
            .chp_bin_table
            .as_ref()?
            .stored_runs_in_range(mark, end)
            .first()?;
        let sheet = self.stylesheet();
        let baseline = match sheet.zip(paragraph.properties().style_index) {
            Some((sheet, id)) => sheet.resolve_paragraph_style_sprms(id).ok()?.2,
            None => Vec::new(),
        };
        crate::parts::paragraph_extractor::cascade_character_properties_with_table(
            sheet,
            &[],
            &baseline,
            &run.properties,
            &run.direct_grpprl,
        )
        .ok()
    }

    /// Identify supplied flags only when a paragraph formatting view needs
    /// to distinguish implicit defaults from explicit false values.
    #[must_use]
    pub fn paragraph_flags(&self, paragraph: &Paragraph) -> crate::parts::pap::ParagraphFlags {
        use crate::parts::pap::ParagraphFlags;

        let mut flags = ParagraphFlags::default();
        if let Some(range) = paragraph.cp_range()
            && let Some(table) = &self.0.pap_bin_table
            && let Some(run) =
                table.paragraph_run_for_text(range.start(), range.end(), self.text_in_range(range))
        {
            flags = ParagraphFlags::from_sprm(&run.direct_grpprl);
        }
        if let Some(istd) = paragraph.properties().style_index
            && let Some(sheet) = self.stylesheet()
        {
            let masks = self.0.paragraph_style_flags.get_or_init(|| {
                sheet
                    .styles()
                    .iter()
                    .map(|_| std::sync::OnceLock::new())
                    .collect()
            });
            if let Some(mask) = masks.get(usize::from(istd)) {
                flags = flags.union(
                    *mask.get_or_init(|| ParagraphFlags::default().with_style(sheet, Some(istd))),
                );
            }
        }
        flags
    }

    /// Stored text in the given document-wide UTF-16 character range.
    #[must_use]
    pub fn text_in_range(&self, range: crate::CpRange) -> &str {
        self.0
            .text_extractor
            .text_at_range(range.start(), range.end())
    }

    /// Return one ordinary main-story paragraph by its zero-based position.
    ///
    /// The returned string is a slice of the decoded document text owned by
    /// this [`Document`]. No paragraph collection or text copy is created;
    /// `Ok(None)` means the requested ordinary paragraph does not exist.
    pub fn body_paragraph_text(&self, position: Position) -> Result<Option<&str>> {
        self.body_paragraphs().nth(position.get()).transpose()
    }
}

/// The byte offset in `text`, which starts at `start_cp`, of position `cp`,
/// when `cp` falls on a character boundary inside it.
fn byte_at(text: &str, start_cp: u32, cp: u32) -> Option<usize> {
    let mut at = start_cp;
    for (index, character) in text.char_indices() {
        if at == cp {
            return Some(index);
        }
        if at > cp {
            return None;
        }
        at = at.saturating_add(u32::try_from(character.len_utf16()).unwrap_or(2));
    }
    (at == cp).then_some(text.len())
}

#[cfg(test)]
mod tests {
    use crate::parts::pap::ParagraphFlag;
    use litchi_core::Position;

    #[test]
    fn flag_lookup_only_caches_requested_styles() {
        let bytes = include_bytes!("../../../../../../test-data/ole/doc/Lists.doc");
        let document = crate::Package::from_bytes(bytes).unwrap().document();
        let heading = document.body_paragraph(Position::new(0)).unwrap().unwrap();
        assert_eq!(heading.properties().style_index, Some(1));
        assert!(document.0.paragraph_style_flags.get().is_none());
        let flags = document.paragraph_flags(&heading);
        let masks = document.0.paragraph_style_flags.get().unwrap();
        assert_eq!(masks.iter().filter(|mask| mask.get().is_some()).count(), 1);
        assert!(masks[1].get().is_some());
        let key = ParagraphFlag::WidowControl;
        assert_eq!(
            flags.get(key, heading.properties()),
            document
                .paragraph_flags(&heading)
                .get(key, heading.properties())
        );
    }
}
