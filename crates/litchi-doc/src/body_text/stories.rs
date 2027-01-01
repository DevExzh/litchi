//! Headers, footers and fields: text of any length in every story.

mod objects;
mod pictures;
mod watermark;
use super::{CharacterValue, Edit, Error, ParagraphValue, Refusal, Result};
use crate::parts::fields::FieldType;
use crate::parts::headers::HeaderFooterType;
use crate::sprm_operations::{
    SPRM_C_F_OBJ, SPRM_C_F_OLE2, SPRM_C_F_RMARK, SPRM_C_F_RMARK_DEL, SPRM_C_F_SPEC,
    SPRM_C_PIC_LOCATION,
};
use crate::tracked_revision::{RevisionEditor, Splices, StorySlot, StoryText};
use litchi_core::Position;

/// `PlcfHdd` starts with six footnote and endnote separators and then has
/// six stories for each section ([MS-DOC] 2.3.3).
const SEPARATORS: usize = 6;
const SECTION_STORIES: usize = 6;

/// A field to insert: its instruction, its result and its lock.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct FieldInsert {
    /// The instruction, whose first word selects the field, as ` PAGE `.
    pub instruction: String,
    /// The result shown until the field is updated.
    pub result: String,
    /// Keep the result when fields are updated.
    pub locked: bool,
}

impl FieldInsert {
    /// An unlocked field.
    #[must_use]
    pub fn new(instruction: impl Into<String>, result: impl Into<String>) -> Self {
        Self {
            instruction: instruction.into(),
            result: result.into(),
            locked: false,
        }
    }
}

/// One paragraph for a header, a footer or a note: text, then an optional
/// field, with the formatting of both and of the paragraph.
#[derive(Clone, Copy, Debug, Default)]
#[non_exhaustive]
pub struct StoryParagraph<'a> {
    /// The text. A line feed is a line break.
    pub text: &'a str,
    /// A field after the text.
    pub field: Option<&'a FieldInsert>,
    /// Direct formatting of the text, the field and the paragraph mark.
    pub characters: &'a [CharacterValue<'a>],
    /// Direct paragraph formatting.
    pub layout: &'a [ParagraphValue],
}

/// The place of a story within the six of its section.
const fn slot(kind: HeaderFooterType) -> usize {
    match kind {
        HeaderFooterType::EvenPageHeader => 0,
        HeaderFooterType::OddPageHeader => 1,
        HeaderFooterType::EvenPageFooter => 2,
        HeaderFooterType::OddPageFooter => 3,
        HeaderFooterType::FirstPageHeader => 4,
        HeaderFooterType::FirstPageFooter => 5,
    }
}

/// Text as the story stores it: a line feed is a line break (0x0B).
pub(super) fn stored(text: &str) -> Result<String> {
    let text = text.replace('\n', "\u{b}");
    if text
        .chars()
        .any(|c| c.is_control() && !matches!(c, '\t' | '\u{b}'))
    {
        return Err(Error::Refused(
            Refusal::ReplacementContainsStructuralContent,
        ));
    }
    Ok(text)
}

/// The formatting of existing text for new text beside it.
pub(super) fn plain(chpx: &[u8]) -> Result<Vec<u8>> {
    super::properties::grpprl_without(
        chpx,
        &[
            SPRM_C_F_SPEC,
            SPRM_C_F_OBJ,
            SPRM_C_F_OLE2,
            SPRM_C_PIC_LOCATION,
            SPRM_C_F_RMARK,
            SPRM_C_F_RMARK_DEL,
            crate::sprm_operations::SPRM_C_SYMBOL,
        ],
    )
}

/// The `FLD` type of an instruction. An unknown keyword is a reference to
/// the bookmark of that name.
fn field_type(instruction: &str) -> Result<u8> {
    let keyword = super::keyword_of(instruction).ok_or(Error::Refused(Refusal::InvalidProperty))?;
    Ok(FieldType::from_keyword(&keyword)
        .unwrap_or(FieldType::RefWithoutKeyword)
        .as_u8())
}

impl StoryText {
    /// A field with one formatting. The keyword gives the type of the field.
    pub(super) fn field(&mut self, field: &FieldInsert, chpx: &[u8]) -> Result<()> {
        let kind = field_type(&field.instruction)?;
        let mark =
            |out: &mut Self, mark, flags| out.field_mark(mark, flags, chpx).map_err(Error::Invalid);
        mark(self, '\u{13}', kind)?;
        self.text(&stored(&field.instruction)?, chpx);
        mark(self, '\u{14}', 0xff)?;
        self.text(&stored(&field.result)?, chpx);
        // fHasSep, and fLocked for a locked field.
        mark(self, '\u{15}', if field.locked { 0x90 } else { 0x80 })
    }
}

impl Edit {
    pub(super) fn story_character_grpprl(
        &self,
        base: &[u8],
        values: &[CharacterValue<'_>],
    ) -> Result<Vec<u8>> {
        let mut chpx = base.to_vec();
        for &value in values {
            let fragment = self.character_value_fragment(value)?;
            chpx = super::properties::grpprl_without(&chpx, value.property().opcodes())?;
            super::insert_character_fragment(&mut chpx, &fragment).map_err(Error::Invalid)?;
        }
        Ok(chpx)
    }

    fn story_paragraph(&self, content: &StoryParagraph<'_>, out: &mut StoryText) -> Result<()> {
        self.story_paragraph_in(0, content, out)
    }

    pub(super) fn story_paragraph_in(
        &self,
        style: u16,
        content: &StoryParagraph<'_>,
        out: &mut StoryText,
    ) -> Result<()> {
        let chpx = self.story_character_grpprl(&[], content.characters)?;
        out.text(&stored(content.text)?, &chpx);
        if let Some(field) = content.field {
            out.field(field, &chpx)?;
        }
        let mut papx = style.to_le_bytes().to_vec();
        if !content.layout.is_empty() {
            let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
            papx = Self::updated_layout(&papx, None, content.layout, &sheet)?;
        }
        out.paragraph(&chpx, &papx).map_err(Error::Invalid)
    }

    /// The bounds of the header document for `sections` sections, and
    /// whether the document has one.
    pub(super) fn header_bounds(&self, sections: usize) -> Result<(Vec<u32>, bool)> {
        let stories = SEPARATORS + sections * SECTION_STORIES;
        let (start, end) = self
            .editor
            .story_range(StorySlot::Header as usize)
            .map_err(Error::Invalid)?;
        let mut cps = self
            .editor
            .story_bounds(StorySlot::Header)
            .map_err(Error::Invalid)?;
        if start == end {
            return Ok((vec![0; stories + 2], false));
        }
        let malformed = || {
            Error::Invalid(crate::package::Error::Corrupted(
                "the header document has invalid story bounds".into(),
            ))
        };
        if cps.len() < SEPARATORS + SECTION_STORIES + 2
            || !(cps.len() - 2 - SEPARATORS).is_multiple_of(SECTION_STORIES)
            || cps[cps.len() - 2].checked_add(1) != Some(end - start)
        {
            return Err(malformed());
        }
        // A section after the last group has no stories of its own yet.
        while cps.len() < stories + 2 {
            let at = cps.len() - 2;
            cps.insert(at, cps[at]);
        }
        Ok((cps, true))
    }

    fn header_story(&self, section: Position, kind: HeaderFooterType) -> Result<HeaderStory> {
        let sections = self.editor.sections().map_err(Error::Invalid)?.len().max(1);
        if section.get() >= sections {
            return Err(Error::Refused(Refusal::SectionNotFound));
        }
        let (cps, exists) = self.header_bounds(sections)?;
        let part = SEPARATORS + section.get() * SECTION_STORIES + slot(kind);
        let (origin, _) = self
            .editor
            .story_range(StorySlot::Header as usize)
            .map_err(Error::Invalid)?;
        let range = (origin + cps[part], origin + cps[part + 1]);
        Ok(HeaderStory {
            cps,
            exists,
            part,
            range,
        })
    }

    pub(super) fn refuse_tracked(&self, start: u32, end: u32) -> Result<()> {
        if start < end && super::text_revision_intersects(&self.editor, start, end)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        if let Some(&fib_index) = self.editor.unmodeled_length_dependencies().first() {
            return Err(Error::Refused(Refusal::PositionDependency { fib_index }));
        }
        Ok(())
    }

    /// Check only the characters an edit removes. An insertion beside a
    /// deletion leaves the original marked piece intact.
    pub(super) fn refuse_erasure(&self, start: u32, end: u32) -> Result<()> {
        if self
            .editor
            .deletes_tracked_text(start, end)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        self.refuse_tracked(start, end.max(start.saturating_add(1)))
    }

    /// Publish a changed editor as one operation, undone by the source.
    pub(super) fn adopt_stories(
        &mut self,
        mut candidate: RevisionEditor,
        work: Splices,
        added: usize,
    ) -> Result<()> {
        candidate
            .finish_splices(work)
            .map_err(super::character_edit_error)?;
        self.editor = candidate;
        self.clear_index();
        self.replacement_units = self.replacement_units.saturating_add(added);
        self.auxiliary_operations += 1;
        self.auxiliary_changed = true;
        Ok(())
    }

    fn put_header_text(
        &mut self,
        story: HeaderStory,
        range: (u32, u32),
        text: &StoryText,
    ) -> Result<()> {
        let added = text.len().map_err(Error::Invalid)? as usize;
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        // Only whole headers and footers are added or removed here.
        self.refuse_tracked(range.0, range.1)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        let stories = story.cps.len();
        RevisionEditor::put_story_bounds(&mut work, StorySlot::Header, story.cps);
        if !story.exists {
            candidate
                .create_story(&mut work, StorySlot::Header, stories)
                .map_err(Error::Invalid)?;
        }
        candidate
            .splice_story(&mut work, StorySlot::Header, story.part, range, text)
            .and_then(|()| candidate.drop_empty_story(&mut work, StorySlot::Header))
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, added)
    }

    /// Give a section a header or footer of its own, and let the pages of
    /// `kind` show theirs.
    pub(crate) fn add_header_footer(
        &mut self,
        section: Position,
        kind: HeaderFooterType,
        content: &StoryParagraph<'_>,
    ) -> Result<()> {
        let story = self.header_story(section, kind)?;
        if story.range.0 != story.range.1 {
            return Err(Error::Refused(Refusal::HeaderFooterExists));
        }
        let mut text = StoryText::default();
        self.story_paragraph(content, &mut text)?;
        // The mark that ends every story, outside its last paragraph.
        text.paragraph(&[], &[0, 0]).map_err(Error::Invalid)?;
        let range = story.range;
        self.put_header_text(story, range, &text)?;
        self.show_header_kind(section, kind)
    }

    /// Remove a section's own header or footer. The section then shows the
    /// one of the section before it.
    pub(crate) fn remove_header_footer(
        &mut self,
        section: Position,
        kind: HeaderFooterType,
    ) -> Result<()> {
        let story = self.own_story(section, kind)?;
        let range = story.range;
        self.put_header_text(story, range, &StoryText::default())
    }

    /// Show a section's own header or footer on the pages of another kind.
    pub(crate) fn set_header_footer_kind(
        &mut self,
        section: Position,
        kind: HeaderFooterType,
        to: HeaderFooterType,
    ) -> Result<()> {
        let story = self.own_story(section, kind)?;
        if kind == to {
            return Ok(());
        }
        let target = self.header_story(section, to)?;
        if target.range.0 != target.range.1 {
            return Err(Error::Refused(Refusal::HeaderFooterExists));
        }
        self.ensure_operation_capacity()?;
        let (start, end) = story.range;
        self.refuse_tracked(start, end)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        let mut cps = story.cps;
        // The story keeps its text where the stories between are empty.
        let (low, high) = (story.part.min(target.part), story.part.max(target.part));
        let length = end - start;
        if cps[high + 1] - cps[low] == length {
            let (from, to) = (cps[low], cps[high + 1]);
            for (i, cp) in cps.iter_mut().enumerate().skip(low).take(high + 2 - low) {
                *cp = if i <= target.part { from } else { to };
            }
            RevisionEditor::put_story_bounds(&mut work, StorySlot::Header, cps);
        } else {
            RevisionEditor::put_story_bounds(&mut work, StorySlot::Header, cps);
            let text = candidate.capture_story(start, end).map_err(anchored)?;
            candidate
                .splice_story(
                    &mut work,
                    StorySlot::Header,
                    story.part,
                    story.range,
                    &StoryText::default(),
                )
                .map_err(anchored)?;
            let mut at = target.range.0;
            if target.part > story.part {
                at -= length;
            }
            candidate
                .splice_story(&mut work, StorySlot::Header, target.part, (at, at), &text)
                .map_err(anchored)?;
        }
        self.adopt_stories(candidate, work, 0)?;
        self.show_header_kind(section, to)
    }

    fn own_story(&self, section: Position, kind: HeaderFooterType) -> Result<HeaderStory> {
        let story = self.header_story(section, kind)?;
        if story.range.0 == story.range.1 {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        Ok(story)
    }

    /// The first pages and even pages show headers of their own only when
    /// the section or the document says so.
    fn show_header_kind(&mut self, section: Position, kind: HeaderFooterType) -> Result<()> {
        match kind {
            HeaderFooterType::FirstPageHeader | HeaderFooterType::FirstPageFooter => {
                self.set_section_values(section, &[super::SectionValue::TitlePage(true)])
            },
            HeaderFooterType::EvenPageHeader | HeaderFooterType::EvenPageFooter => self
                .set_document_settings(crate::package::edit::DocumentSettings {
                    facing_pages: Some(true),
                    ..Default::default()
                }),
            _ => Ok(()),
        }
    }

    /// The story of `cp` that can change its length, and the part of the
    /// story (a header, a note) that holds the CP.
    pub(super) fn story_at(&self, cp: u32) -> Result<(StorySlot, usize)> {
        for slot in [
            StorySlot::Main,
            StorySlot::Footnote,
            StorySlot::Header,
            StorySlot::Endnote,
        ] {
            let (start, end) = self
                .editor
                .story_range(slot as usize)
                .map_err(Error::Invalid)?;
            if start <= cp && cp < end {
                let cps = self.editor.story_bounds(slot).map_err(Error::Invalid)?;
                let part = cps.partition_point(|&bound| bound <= cp - start);
                // The last mark of a header or footer only ends its story.
                if slot == StorySlot::Header && cps.get(part) == Some(&(cp - start + 1)) {
                    return Err(Error::Refused(Refusal::StructuralContent));
                }
                return Ok((slot, part.saturating_sub(1)));
            }
        }
        Err(Error::Refused(Refusal::TargetNotFound))
    }

    pub(super) fn splice(&mut self, range: (u32, u32), text: &StoryText) -> Result<()> {
        let (slot, part) = self.story_at(range.0)?;
        self.splice_part(slot, part, range, text)
    }

    /// Replace `range`. New text between two characters of a field is refused:
    /// Word would read it as part of the instruction.
    fn splice_part(
        &mut self,
        slot: StorySlot,
        part: usize,
        range: (u32, u32),
        text: &StoryText,
    ) -> Result<()> {
        if range.0 == range.1
            && self
                .editor
                .is_inside_field(slot, range.0)
                .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        let added = text.len().map_err(Error::Invalid)? as usize;
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        self.refuse_erasure(range.0, range.1)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        candidate
            .splice_story(&mut work, slot, part, range, text)
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, added)
    }

    /// Insert a picture at the character position of its new marker. Write
    /// the marker and its Data block on the same candidate as the CP tables.
    pub(crate) fn insert_inline_picture(
        &mut self,
        at: u32,
        picture: &crate::writer::Picture,
        alt: &str,
        crop: [i32; 4],
    ) -> Result<()> {
        if alt.contains('\0')
            || alt.encode_utf16().count() > 32767
            || crop[0].saturating_add(crop[2]) >= 65536
            || crop[1].saturating_add(crop[3]) >= 65536
        {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        let (slot, part) = self.story_at(at)?;
        if self
            .editor
            .is_inside_field(slot, at)
            .map_err(Error::Invalid)?
        {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        self.ensure_replacement_capacity(1)?;
        self.ensure_operation_capacity()?;
        self.refuse_erasure(at, at)?;
        let mut candidate = self.editor.clone();
        let offset = candidate
            .append_picture(picture, alt, crop)
            .map_err(Error::Invalid)?;
        let mut chpx = self.formatting_at(at)?;
        chpx.extend(SPRM_C_PIC_LOCATION.to_le_bytes());
        chpx.extend(offset.to_le_bytes());
        chpx.extend(SPRM_C_F_SPEC.to_le_bytes());
        chpx.push(1);
        let mut content = StoryText::default();
        content.text("\u{1}", &chpx);
        let mut work = Splices::default();
        candidate
            .splice_story(&mut work, slot, part, (at, at), &content)
            .map_err(anchored)?;
        self.adopt_stories(candidate, work, 1)
    }

    /// The formatting new text at `at` continues: that of the ordinary
    /// text before it in its paragraph, else of the text after it.
    pub(super) fn formatting_at(&self, at: u32) -> Result<Vec<u8>> {
        let previous = at.checked_sub(1).filter(|&cp| {
            self.editor
                .decode_text_range(cp, at)
                .is_ok_and(|text| !super::has_structural_content(&text))
                && !self
                    .editor
                    .has_special_character_format(cp, at)
                    .unwrap_or(true)
        });
        let cp = previous.unwrap_or(at);
        plain(&self.editor.typing_grpprl(cp).unwrap_or_default())
    }

    /// Replace text inside one paragraph of the main story, a note, a
    /// header or a footer. The new text has the formatting of the old.
    pub(crate) fn replace_story_text(&mut self, start: u32, end: u32, text: &str) -> Result<()> {
        let chpx = if start < end {
            plain(
                &self
                    .editor
                    .character_grpprl_at(start)
                    .map_err(Error::Invalid)?,
            )?
        } else {
            self.formatting_at(start)?
        };
        let mut content = StoryText::default();
        content.text(&stored(text)?, &chpx);
        self.splice((start, end), &content)
    }

    /// Add a paragraph before or after the paragraph `beside` of a note, a
    /// header or a footer.
    pub(crate) fn insert_story_paragraph(
        &mut self,
        beside: (u32, u32),
        after: bool,
        content: &StoryParagraph<'_>,
    ) -> Result<()> {
        let (slot, part) = self.story_at(beside.0)?;
        if slot == StorySlot::Main {
            return Err(Error::Refused(Refusal::TargetNotFound));
        }
        let mut text = StoryText::default();
        self.story_paragraph(content, &mut text)?;
        let at = if after { beside.1 } else { beside.0 };
        self.splice_part(slot, part, (at, at), &text)
    }

    /// Remove the whole paragraphs `start..end` of a note, a header or a
    /// footer, which keeps at least one.
    pub(crate) fn remove_story_paragraphs(&mut self, start: u32, end: u32) -> Result<()> {
        let (slot, part) = self.story_at(start)?;
        let cps = self.editor.story_bounds(slot).map_err(Error::Invalid)?;
        let (origin, _) = self
            .editor
            .story_range(slot as usize)
            .map_err(Error::Invalid)?;
        let (Some(from), Some(to)) = (cps.get(part), cps.get(part + 1)) else {
            return Err(Error::Refused(Refusal::TargetNotFound));
        };
        let to = origin + to - u32::from(slot == StorySlot::Header);
        if end > to || start == origin + from && end == to {
            return Err(Error::Refused(Refusal::StructuralContent));
        }
        self.splice_part(slot, part, (start, end), &StoryText::default())
    }

    // Word often saves 0x80 or 0x81 instead of an absolute toggle. Test
    // the current style as well as the direct CHPX, since the same edit
    // can change the paragraph or character style.
    fn mark_toggle_matches(&self, body: u32, cp: u32, value: CharacterValue<'_>) -> Result<bool> {
        use crate::parts::chp::CharacterProperties;
        use crate::parts::paragraph_extractor::cascade_character_properties_with_table;
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let papx = self.editor.paragraph_grpprl(body).map_err(Error::Invalid)?;
        let style = super::properties::papx_style(&papx)?;
        let baseline = sheet
            .resolve_paragraph_style_sprms(style)
            .map_err(Error::Invalid)?
            .2;
        let direct = self
            .editor
            .character_grpprl_at(cp)
            .map_err(Error::Invalid)?;
        let p = cascade_character_properties_with_table(
            Some(&sheet),
            &[],
            &baseline,
            &CharacterProperties::default(),
            &direct,
        )
        .map_err(Error::Invalid)?;
        Ok(match value {
            CharacterValue::Bold(v) => p.is_bold == Some(v),
            CharacterValue::Italic(v) => p.is_italic == Some(v),
            CharacterValue::RightToLeft(v) => p.is_bidi == Some(v),
            CharacterValue::ComplexBold(v) => p.is_bold_bidi == Some(v),
            CharacterValue::ComplexItalic(v) => p.is_italic_bidi == Some(v),
            CharacterValue::Effect(effect, v) => effect.value(&p) == Some(v),
            _ => false,
        })
    }

    // Preserve Word's palette fallback and the original font identities.
    // Several FFN entries can have the same name but different metadata.
    fn equivalent_mark(&self, direct: &[u8], value: CharacterValue<'_>) -> Result<bool> {
        match value {
            CharacterValue::Color(Some([r, g, b])) => {
                Ok(crate::parts::chp::CharacterProperties::from_sprm(direct)
                    .map_err(Error::Invalid)?
                    .color
                    == Some((r, g, b)))
            },
            CharacterValue::Font(name)
            | CharacterValue::HighAnsiFont(name)
            | CharacterValue::ScriptFont(_, name) => {
                let Some(bytes) = self
                    .editor
                    .table_slice(crate::parts::fonts::FIB_INDEX)
                    .map_err(Error::Invalid)?
                else {
                    return Ok(false);
                };
                let fonts = crate::parts::fonts::FontTable::parse(bytes).map_err(Error::Invalid)?;
                Ok(value.property().opcodes().iter().all(|op| {
                    direct
                        .chunks_exact(4)
                        .rev()
                        .find(|record| record[..2] == op.to_le_bytes())
                        .and_then(|record| fonts.get(u16::from_le_bytes([record[2], record[3]])))
                        .is_some_and(|font| font.name() == name)
                }))
            },
            _ => Ok(false),
        }
    }

    /// Stage one direct character property on text of a header, a footer or
    /// a note, or on a body paragraph mark.
    pub(crate) fn format_story_text(
        &mut self,
        start: u32,
        end: u32,
        value: CharacterValue<'_>,
    ) -> Result<()> {
        let dependency = Error::Refused(Refusal::FormattingDependency);
        let (slot, _) = self.story_at(start)?;
        let (_, limit) = self
            .editor
            .story_range(slot as usize)
            .map_err(Error::Invalid)?;
        if start >= end
            || end > limit
            || slot == StorySlot::Main
                && (end - start != 1
                    || self
                        .editor
                        .decode_text_range(start, end)
                        .map_err(Error::Invalid)?
                        != "\r"
                    || self
                        .editor
                        .is_in_table_at_cp(start)
                        .map_err(Error::Invalid)?)
        {
            return Err(dependency);
        }
        if slot == StorySlot::Main && end == limit {
            self.editor.materialize_final_mark();
        }
        self.refuse_tracked(start, end)?;
        let mut fragment = self.character_value_fragment(value)?;
        let ops = value.property().opcodes();
        if matches!(value, CharacterValue::Color(None)) {
            fragment.extend(ops[0].to_le_bytes());
            fragment.push(0);
        }
        let mut ranges = self
            .editor
            .formatted_ranges(start, end)
            .map_err(Error::Invalid)?;
        if slot == StorySlot::Main
            && end == limit
            && let Some(cp) = self.editor.document_mark()
        {
            self.refuse_tracked(cp, cp + 1)?;
            ranges.push((cp, cp + 1));
        }
        let body_mark = start;
        let mut changed = false;
        for (start, end) in ranges {
            let same = self
                .editor
                .uniform_character_sprms(start, end, ops)
                .map_err(Error::Invalid)?;
            if same.as_deref() == Some(&fragment)
                || slot == StorySlot::Main
                    && match same.as_deref() {
                        Some([_, _, 0x80 | 0x81]) => {
                            self.mark_toggle_matches(body_mark, start, value)?
                        },
                        Some(direct) => self.equivalent_mark(direct, value)?,
                        None => false,
                    }
            {
                continue;
            }
            if !self
                .editor
                .owns_story_text(start, end, limit.max(end))
                .map_err(Error::Invalid)?
            {
                return Err(dependency);
            }
            self.editor
                .stage_character_sprms(start, end, ops, &fragment, true)
                .map_err(super::character_edit_error)?;
            changed = true;
        }
        if changed {
            if slot == StorySlot::Main {
                self.editor
                    .separate_paragraph_mark(start)
                    .map_err(Error::Invalid)?;
            }
            self.ensure_operation_capacity()?;
            self.auxiliary_changed = true;
            self.auxiliary_operations += 1;
        }
        Ok(())
    }

    /// Set direct paragraph formatting of a paragraph of a header, a footer
    /// or a note, from its first character to its mark. A style replaces
    /// the direct formatting first.
    pub(crate) fn set_story_layout(
        &mut self,
        start: u32,
        mark: u32,
        style: Option<u16>,
        values: &[ParagraphValue],
    ) -> Result<()> {
        let dependency = Error::Refused(Refusal::ParagraphLayoutDependency);
        self.story_at(mark)?;
        if super::text_revision_intersects(&self.editor, start, mark + 1)? {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        let before = self.editor.paragraph_grpprl(mark).map_err(Error::Invalid)?;
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let after = Self::updated_layout(&before, style, values, &sheet)?;
        if after == before {
            return Ok(());
        }
        self.ensure_operation_capacity()?;
        let mut spans = Vec::new();
        if after.len() > super::properties::MAX_PAPX_BYTES
            || !self
                .editor
                .plan_paragraph_layout(0, start, mark, &mut Vec::new(), &mut spans)
                .map_err(Error::Invalid)?
        {
            return Err(dependency);
        }
        let changes = spans
            .iter()
            .map(|&(start, begin, limit, _)| (start, begin, limit, after.as_slice()))
            .collect::<Vec<_>>();
        if !self
            .editor
            .write_layouts(&changes, &[], None)
            .map_err(Error::Invalid)?
        {
            return Err(dependency);
        }
        self.auxiliary_operations += 1;
        self.auxiliary_changed = true;
        Ok(())
    }

    /// Insert a field before `at`, a CP of the main story, a note, a header
    /// or a footer that is outside other fields.
    pub(crate) fn insert_field(
        &mut self,
        at: u32,
        field: &FieldInsert,
        values: &[CharacterValue<'_>],
    ) -> Result<()> {
        let chpx = self.story_character_grpprl(&self.formatting_at(at)?, values)?;
        let mut content = StoryText::default();
        content.field(field, &chpx)?;
        self.splice((at, at), &content)
    }

    /// Change the instruction, the result or both of the main-story field
    /// that begins at `start`. The changed part holds no other field.
    pub(crate) fn set_field(
        &mut self,
        start: u32,
        instruction: Option<&str>,
        result: Option<&str>,
    ) -> Result<()> {
        let (_, separator, end) = self
            .main_fields()?
            .into_iter()
            .find(|&(begin, ..)| begin == start)
            .ok_or(Error::Refused(Refusal::FieldNotFound))?;
        let nested = |from: u32, to: u32| {
            self.editor
                .main_field_markers()
                .iter()
                .any(|&(cp, _)| from < cp && cp < to)
        };
        let refusal = Error::Refused(Refusal::StructuralContent);
        // A field without a separator already has an empty result.
        let result = result.filter(|result| separator.is_some() || !result.is_empty());
        let mut changes = Vec::new();
        if let Some(result) = result {
            let (from, mark) = separator.map_or((end - 1, true), |cp| (cp, false));
            if nested(from, end) {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            if self
                .editor
                .decode_text_range(from + 1, end)
                .map_err(Error::Invalid)?
                .contains(['\u{7}', '\u{c}'])
            {
                return Err(refusal);
            }
            let cp = if from + 1 < end { from + 1 } else { start };
            let chpx = plain(
                &self
                    .editor
                    .character_grpprl_at(cp)
                    .map_err(Error::Invalid)?,
            )?;
            let mut text = StoryText::default();
            if mark {
                text.field_mark('\u{14}', 0xff, &chpx)
                    .map_err(Error::Invalid)?;
            }
            text.text(&stored(result)?, &chpx);
            changes.push(((from + 1, end), text));
        }
        let mut kind = None;
        if let Some(instruction) = instruction {
            let to = separator.unwrap_or(end);
            if nested(start, to) {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            kind = Some(field_type(instruction)?);
            let cp = if start + 1 < to { start + 1 } else { start };
            let chpx = plain(
                &self
                    .editor
                    .character_grpprl_at(cp)
                    .map_err(Error::Invalid)?,
            )?;
            let mut text = StoryText::default();
            text.text(&stored(instruction)?, &chpx);
            changes.push(((start + 1, to), text));
        }
        if changes.is_empty() {
            return Ok(());
        }
        let mut added = 0;
        for (_, text) in &changes {
            added += text.len().map_err(Error::Invalid)? as usize;
        }
        self.ensure_replacement_capacity(added)?;
        self.ensure_operation_capacity()?;
        self.refuse_tracked(start, end + 1)?;
        let mut candidate = self.editor.clone();
        let mut work = Splices::default();
        if separator.is_none() && result.is_some() {
            candidate.set_main_field_separated(end);
        }
        for (range, text) in changes {
            candidate
                .splice_story(&mut work, StorySlot::Main, 0, range, &text)
                .map_err(anchored)?;
        }
        if let Some(kind) = kind {
            candidate.set_main_field_type(start, kind);
        }
        self.adopt_stories(candidate, work, added)
    }

    /// The document character positions of an ordinary body paragraph, its
    /// mark excluded.
    pub(crate) fn body_paragraph_range(&self, position: Position) -> Result<(u32, u32)> {
        super::source_paragraphs(&self.editor)?
            .get(position.get())
            .map(|paragraph| (paragraph.start_cp, paragraph.end_cp))
            .ok_or(Error::Refused(Refusal::ParagraphNotFound))
    }
}

struct HeaderStory {
    cps: Vec<u32>,
    exists: bool,
    part: usize,
    range: (u32, u32),
}

pub(super) fn anchored(error: crate::package::Error) -> Error {
    match error {
        crate::package::Error::Corrupted(message)
            if message.contains("anchored") || message.contains("drawing") =>
        {
            Error::Refused(Refusal::AnchoredContent)
        },
        other => Error::Invalid(other),
    }
}
