//! DOC stories (main text, notes, comments, headers and footers) as model
//! blocks.

use litchi_doc::body_text::Story as DocStory;
use litchi_doc::parts::headers::HeaderFooterType;
use litchi_doc::parts::pap;
use litchi_doc::{Element, Paragraph as DocParagraph, Run as DocRun};

use super::{Mark, NoteStory, Reader, position, read_error};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Story};
use crate::shared::image;
use crate::word::model::ImageKind;
use crate::word::model::{
    Block, BreakKind, Floating, HeaderFooterSet, HorizontalFrom, ImageData, Inline, NoteKind,
    Paragraph, Picture, RunProps, VerticalFrom, Wrap,
};

/// What the walk of one story is converting.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Context {
    Main,
    Note(NoteKind),
    Comment,
    HeaderFooter { header: bool },
}

impl Context {
    const fn story(self) -> Story {
        match self {
            Self::Main => Story::Main,
            Self::Note(NoteKind::Footnote) => Story::Footnote,
            Self::Note(NoteKind::Endnote) => Story::Endnote,
            Self::Comment => Story::Comment,
            Self::HeaderFooter { header: true } => Story::Header,
            Self::HeaderFooter { header: false } => Story::Footer,
        }
    }
}

/// The frame properties that must agree before two losses can be joined.
#[derive(PartialEq, Eq)]
pub(super) struct Frame {
    width: Option<u16>,
    height: Option<pap::FrameHeight>,
    horizontal: Option<pap::FrameHorizontalPosition>,
    vertical: Option<pap::FrameVerticalPosition>,
    anchor: Option<pap::FrameAnchor>,
    flow: Option<pap::FrameTextFlow>,
    wrap: Option<pap::FrameTextWrap>,
    horizontal_gap: Option<i16>,
    vertical_gap: Option<i16>,
    no_overlap: bool,
    table_depth: u32,
}

/// The field nesting state of a paragraph walk.
#[derive(Debug, Default)]
struct FieldState {
    /// One entry per open field: whether its code part is still running.
    open: Vec<bool>,
}

impl FieldState {
    fn in_code(&self) -> bool {
        self.open.iter().any(|in_code| *in_code)
    }
}

impl Reader<'_, '_, '_> {
    /// Every top-level block of `story`, optionally limited to a CP range.
    pub(super) fn read_story(
        &mut self,
        story: DocStory,
        range: Option<(u32, u32)>,
    ) -> Result<Vec<Block>> {
        let context = match story {
            DocStory::Main => Context::Main,
            DocStory::Footnote => Context::Note(NoteKind::Footnote),
            DocStory::Endnote => Context::Note(NoteKind::Endnote),
            DocStory::Comment => Context::Comment,
            _ => Context::HeaderFooter { header: true },
        };
        self.read_story_as(story, range, context)
    }

    fn read_story_as(
        &mut self,
        story: DocStory,
        range: Option<(u32, u32)>,
        context: Context,
    ) -> Result<Vec<Block>> {
        Ok(self
            .read_story_blocks(story, range, context)?
            .into_iter()
            .map(|(_, block)| block)
            .collect())
    }

    /// Like [`Self::read_story_as`], with the character position each
    /// block ends at, exclusive.
    fn read_story_blocks(
        &mut self,
        story: DocStory,
        range: Option<(u32, u32)>,
        context: Context,
    ) -> Result<Vec<(u32, Block)>> {
        self.last_frame = None;
        let blocks = self.document.story_blocks(story).map_err(read_error)?;
        let mut story_paragraphs: Option<Vec<DocParagraph>> = None;
        // A complete story contributes one model block per source block.
        // A note or header range can be a tiny slice of the same story.
        let mut out = Vec::with_capacity(if range.is_none() { blocks.len() } else { 0 });
        for block in blocks.iter() {
            let cp = block.cp_range();
            if let Some((start, end)) = range
                && (cp.start() < start || cp.end() > end)
            {
                continue;
            }
            if block.kind() == litchi_doc::StoryBlockKind::Table {
                if story_paragraphs.is_none() {
                    story_paragraphs =
                        Some(self.document.story_paragraphs(story).map_err(read_error)?);
                }
                let all = story_paragraphs.as_deref().unwrap_or_default();
                let range = block.paragraph_range();
                let Some(paragraphs) = all.get(range) else {
                    continue;
                };
                let table = self.table(paragraphs, 1, context)?;
                out.push((cp.end(), Block::Table(table)));
                continue;
            }
            // Reading a table can already have decoded every paragraph in this
            // story. Its ordinary blocks use the same indexed paragraph spans.
            if let Some(paragraph) = story_paragraphs
                .as_ref()
                .and_then(|all| all.get(block.paragraph_range().start))
            {
                out.push((
                    cp.end(),
                    Block::Paragraph(self.paragraph(paragraph, context)?),
                ));
                continue;
            }
            let element = match blocks.element(position(block.position())) {
                Ok(Some(element)) => element,
                Ok(None) => continue,
                Err(_) => {
                    let location = self.next_location(context.story());
                    self.recorder
                        .dropped(Category::Text, location, Reason::UnreadableSource)?;
                    continue;
                },
            };
            match element {
                Element::Paragraph(paragraph) => {
                    let paragraph = self.paragraph(&paragraph, context)?;
                    out.push((cp.end(), Block::Paragraph(paragraph)));
                },
                Element::Table(_) => {},
            }
        }
        if story == DocStory::Main
            && range.is_none()
            && let Some(all) = story_paragraphs
        {
            // Audit the complete native story, including source paragraphs
            // whose converted blocks may have been dropped.
            let mut text = String::new();
            crate::word::append_doc_paragraphs(&all, &mut text);
            self.main_source_text = Some(text);
        }
        Ok(out)
    }

    /// Splits a note or comment story into its notes at the text start
    /// positions the note tables give.
    pub(super) fn read_note_story(&mut self, story: DocStory, kind: NoteStory) -> Result<()> {
        let expected = match kind {
            NoteStory::Footnote => self.model.footnotes.len(),
            NoteStory::Endnote => self.model.endnotes.len(),
            NoteStory::Comment => self.model.comments.len(),
        };
        if expected == 0 {
            return Ok(());
        }
        let context = match kind {
            NoteStory::Footnote => Context::Note(NoteKind::Footnote),
            NoteStory::Endnote => Context::Note(NoteKind::Endnote),
            NoteStory::Comment => Context::Comment,
        };
        // Each block belongs to the last note whose text starts before the
        // block ends. A note with a custom mark starts with that mark's text
        // rather than the automatic mark character, so the starts come from
        // the note tables, not from the story text.
        let mut starts: Vec<_> = std::mem::take(&mut self.note_ranges[kind.slot()])
            .into_iter()
            .enumerate()
            .filter_map(|(index, range)| range.map(|(start, end)| (start, index, end)))
            .filter(|(_, index, _)| *index < expected)
            .collect();
        starts.sort_unstable();
        let blocks = self.read_story_blocks(story, None, context)?;
        for (end, block) in blocks {
            let after = starts.partition_point(|(start, ..)| *start < end);
            let Some(&(_, index, limit)) = after.checked_sub(1).and_then(|last| starts.get(last))
            else {
                continue;
            };
            // The extra story guard lies outside the final note. An empty
            // paragraph inside its text range is part of the note.
            if end > limit {
                continue;
            }
            let target = match kind {
                NoteStory::Footnote => &mut self.model.footnotes[index].blocks,
                NoteStory::Endnote => &mut self.model.endnotes[index].blocks,
                NoteStory::Comment => &mut self.model.comments[index].blocks,
            };
            target.push(block);
        }
        let notes: Vec<&mut Vec<Block>> = match kind {
            NoteStory::Footnote => self
                .model
                .footnotes
                .iter_mut()
                .map(|note| &mut note.blocks)
                .collect(),
            NoteStory::Endnote => self
                .model
                .endnotes
                .iter_mut()
                .map(|note| &mut note.blocks)
                .collect(),
            NoteStory::Comment => self
                .model
                .comments
                .iter_mut()
                .map(|comment| &mut comment.blocks)
                .collect(),
        };
        for blocks in notes {
            if blocks.is_empty() {
                blocks.push(Block::Paragraph(Paragraph::default()));
            }
        }
        let category = if kind == NoteStory::Comment {
            Category::Comments
        } else {
            Category::FootnotesEndnotes
        };
        self.recorder.converted(category, expected as u64);
        Ok(())
    }

    /// The headers and footers section `section` states itself.
    pub(super) fn read_headers_footers(
        &mut self,
        section: usize,
    ) -> Result<(HeaderFooterSet, HeaderFooterSet)> {
        let mut headers = HeaderFooterSet::default();
        let mut footers = HeaderFooterSet::default();
        for (slot_index, &kind) in HeaderFooterType::all_types().iter().enumerate() {
            let Some(slot) = self.document.header_footer_slot(position(section), kind) else {
                continue;
            };
            // Preserve link-to-previous semantics by materializing only this
            // slot's own story: an omitted slot remains omitted in the target
            // package, where the target format applies the inherited story.
            // When the section it inherits from was not converted, as when
            // the document lists fewer sections than header slot groups, the
            // inherited story is materialized here instead.
            let source = slot.source_section().map(|source| source.get());
            let inherited = self.header_sources.get(slot_index).copied().flatten();
            let range = match slot.cp_range() {
                Some(range) => Some(range),
                None if source.is_some() && source != inherited => source.and_then(|source| {
                    self.document
                        .header_footer_slot(position(source), kind)
                        .and_then(|slot| slot.cp_range())
                }),
                None => None,
            };
            if let Some(entry) = self.header_sources.get_mut(slot_index) {
                *entry = source;
            }
            let Some(range) = range else {
                continue;
            };
            let header = matches!(
                kind,
                HeaderFooterType::EvenPageHeader
                    | HeaderFooterType::OddPageHeader
                    | HeaderFooterType::FirstPageHeader
            );
            self.watermark_header(kind);
            let mut blocks = self.read_story_as(
                DocStory::Header,
                Some((range.start(), range.end())),
                Context::HeaderFooter { header },
            )?;
            trim_trailing_empty(&mut blocks);
            if blocks.is_empty() {
                blocks.push(Block::Paragraph(Paragraph::default()));
            }
            self.recorder.converted(Category::HeadersFooters, 1);
            let set = if header { &mut headers } else { &mut footers };
            match kind {
                HeaderFooterType::OddPageHeader | HeaderFooterType::OddPageFooter => {
                    set.default = Some(blocks);
                },
                HeaderFooterType::EvenPageHeader | HeaderFooterType::EvenPageFooter => {
                    set.even = Some(blocks);
                },
                HeaderFooterType::FirstPageHeader | HeaderFooterType::FirstPageFooter => {
                    set.first = Some(blocks);
                },
            }
        }
        Ok((headers, footers))
    }

    /// Converts one paragraph.
    pub(super) fn paragraph(
        &mut self,
        paragraph: &DocParagraph,
        context: Context,
    ) -> Result<Paragraph> {
        let location = self.next_location(context.story());
        let pap = paragraph.properties();
        if pap.frame_width.is_some()
            || pap.frame_height.is_some()
            || pap.frame_horizontal_position.is_some()
            || pap.frame_vertical_position.is_some()
            || pap.frame_anchor.is_some()
            || pap.frame_text_flow.is_some()
        {
            let frame = Frame {
                width: pap.frame_width,
                height: pap.frame_height,
                horizontal: pap.frame_horizontal_position,
                vertical: pap.frame_vertical_position,
                anchor: pap.frame_anchor,
                flow: pap.frame_text_flow,
                wrap: pap.text_wrap,
                horizontal_gap: pap.dxa_from_text,
                vertical_gap: pap.dya_from_text,
                no_overlap: pap.no_allow_overlap,
                table_depth: pap.table_depth(),
            };
            let previous = self
                .last_frame
                .as_ref()
                .filter(|(prior, _)| *prior == frame)
                .map(|(_, slot)| *slot);
            let slot = self.recorder.paragraph_loss(
                Category::ParagraphFormatting,
                location,
                "PAP.frame",
                previous,
            )?;
            self.last_frame = Some((frame, slot));
        } else {
            self.last_frame = None;
        }
        if pap.drop_cap.is_some() {
            self.recorder
                .unmapped(Category::ParagraphFormatting, location, "PAP.dropCap")?;
        }
        let style_index = pap.style_index.unwrap_or(0);
        let stated = self.document.paragraph_flags(paragraph);
        let (base_para, base_pap) = self.para_base(style_index);
        let mut props = super::props::para_props(pap, stated).minus(base_para);
        let direct_numbering = pap.list_format_override != base_pap.list_format_override
            || pap.list_level != base_pap.list_level;
        props.style = self.styles.get(&style_index).copied();
        // The style already carries its converted numbering and any finding.
        if direct_numbering {
            let numbering = self.numbering_ref(pap, location)?;
            let inherited = props
                .style
                .and_then(|index| self.model.styles[index].paragraph.numbering);
            if numbering != inherited {
                props.numbering = numbering;
            }
        }
        let mut fields = FieldState::default();
        let mut mark = RunProps::default();
        let mut has_note = false;
        let runs = paragraph.iter_runs();
        let run_count = runs.len();
        // Most paragraphs have one run. Long sequences can coalesce.
        let mut inlines = Vec::with_capacity(run_count.min(4));
        for (index, run) in runs.enumerate() {
            let inherited = !self.adjusted_styles.is_empty()
                && (self.adjusted_styles.contains(&style_index)
                    || run
                        .properties()
                        .style_index
                        .is_some_and(|id| self.adjusted_styles.contains(&id)));
            let converted = self
                .document
                .conversion_spans(run, pap.style_index, inherited)
                .map_err(read_error)?;
            let original = converted.is_empty().then_some((run, false));
            for (run, formatting_loss) in original
                .into_iter()
                .chain(converted.iter().map(|(run, loss)| (run, *loss)))
            {
                if formatting_loss {
                    self.recorder.degraded(
                        Category::CharacterFormatting,
                        location,
                        Reason::NotRepresentable,
                    )?;
                }
                let mut run_props = self.direct_format(style_index, run.properties());
                has_note |=
                    run.properties().is_spec && run.text().map_err(read_error)?.contains('\u{2}');
                if index + 1 == run_count {
                    // References are special characters with their own styles.
                    // The following paragraph mark belongs to the host text.
                    if has_note
                        || (run.properties().is_spec
                            && run.text().map_err(read_error)?.ends_with('\u{5}'))
                    {
                        if let Some(end) = self.document.paragraph_mark_for_conversion(paragraph) {
                            mark = self.direct_format(style_index, &end);
                        }
                    } else {
                        mark.clone_from(&run_props);
                    }
                }
                run_props.revision = revision(run);
                run_props.emphasis = run.emphasis().and_then(super::props::emphasis);
                self.run_inlines(run, run_props, context, &mut fields, location, &mut inlines)?;
            }
        }
        for inline in &inlines {
            if let Inline::FieldCode { code, .. } = inline {
                let keyword = code.split_whitespace().next().unwrap_or("");
                if keyword.eq_ignore_ascii_case("EMBED") {
                    self.recorder.degraded(
                        Category::EmbeddedObjects,
                        location,
                        Reason::ReplacedByPicture,
                    )?;
                } else if keyword.eq_ignore_ascii_case("SHAPE") {
                    self.recorder.degraded(
                        Category::Shapes,
                        location,
                        Reason::ReplacedByPicture,
                    )?;
                }
            }
        }
        merge_text(&mut inlines);
        // Unbalanced fields would leave the target malformed.
        for _ in fields.open.drain(..) {
            inlines.push(Inline::FieldEnd(RunProps::default()));
        }
        if let Some(range) = paragraph.cp_range() {
            self.flush_marks(
                range.end().saturating_sub(1),
                range.end(),
                context,
                &mut inlines,
            );
            if context == Context::Main
                && let Some(tail) = self.comment_tails.remove(&Some(range.end()))
            {
                inlines.extend(tail);
            }
        }
        self.recorder.converted(Category::ParagraphFormatting, 1);
        Ok(Paragraph {
            props,
            mark,
            inlines,
        })
    }

    /// Emits every pending mark in `[from, to)`.
    fn flush_marks(&mut self, from: u32, to: u32, context: Context, inlines: &mut Vec<Inline>) {
        let positions: Vec<u32> = self.marks.range(from..to).map(|(cp, _)| *cp).collect();
        for cp in positions {
            if let Some(marks) = self.marks.remove(&cp) {
                for mark in marks {
                    if context != Context::Main
                        && matches!(mark, Mark::CommentStart { .. } | Mark::CommentEnd { .. })
                    {
                        continue;
                    }
                    inlines.push(match mark {
                        Mark::BookmarkStart { id, name } => Inline::BookmarkStart { id, name },
                        Mark::BookmarkEnd { id } => Inline::BookmarkEnd { id },
                        Mark::CommentStart { index } => Inline::CommentStart { index },
                        Mark::CommentEnd { index } => Inline::CommentEnd { index },
                    });
                }
            }
        }
    }

    /// Splits one run into inline items.
    fn run_inlines(
        &mut self,
        run: &DocRun,
        props: RunProps,
        context: Context,
        fields: &mut FieldState,
        location: Location,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        let text = run.text().map_err(read_error)?;
        let start_cp = run.cp_range().map(|range| range.start());
        // A UTF-8 byte length bounds the number of UTF-16 character positions.
        // If the next bookmark or comment is farther away, this entire run is clear.
        let may_have_mark = start_cp.is_some_and(|start| {
            self.marks
                .range(start..)
                .next()
                .is_some_and(|(&next, _)| u64::from(next - start) < text.len() as u64)
        });
        let may_have_custom_note = context == Context::Main
            && !fields.in_code()
            && !(self.footnote_refs.is_empty() && self.endnote_refs.is_empty());
        if !may_have_mark
            && !may_have_custom_note
            && !run.properties().is_spec
            && !text.is_empty()
            && text.bytes().all(|byte| byte >= 0x20)
        {
            let text = text.to_owned();
            inlines.push(if fields.in_code() {
                Inline::FieldCode { code: text, props }
            } else {
                Inline::Text { text, props }
            });
            self.recorder.converted(Category::CharacterFormatting, 1);
            return Ok(());
        }
        let mut cp = start_cp;
        let mut pending = String::new();
        let flush = |pending: &mut String, inlines: &mut Vec<Inline>, code: bool| {
            if pending.is_empty() {
                return;
            }
            let text = std::mem::take(pending);
            inlines.push(if code {
                Inline::FieldCode {
                    code: text,
                    props: props.clone(),
                }
            } else {
                Inline::Text {
                    text,
                    props: props.clone(),
                }
            });
        };
        let special = run.properties().is_spec;
        for character in text.chars() {
            if may_have_mark
                && let Some(here) = cp
                && self.marks.contains_key(&here)
            {
                flush(&mut pending, inlines, fields.in_code());
                self.flush_marks(here, here + 1, context, inlines);
            }
            let code = u32::from(character);
            // A note with a custom mark has the mark's own text at its
            // reference position instead of the automatic mark character.
            // The target has no custom marks, so the note gets an automatic
            // reference in front of the kept mark text.
            if context == Context::Main
                && !(code == 0x02 && special)
                && !fields.in_code()
                && let Some(here) = cp
                && let Some(reference) = self.note_reference_at(here, &props)
            {
                flush(&mut pending, inlines, false);
                inlines.push(reference);
                self.recorder.degraded(
                    Category::FootnotesEndnotes,
                    location,
                    Reason::Approximated,
                )?;
            }
            match code {
                0x13 => {
                    flush(&mut pending, inlines, fields.in_code());
                    fields.open.push(true);
                    inlines.push(Inline::FieldBegin(props.clone()));
                },
                0x14 => {
                    flush(&mut pending, inlines, fields.in_code());
                    if let Some(in_code) = fields.open.last_mut() {
                        *in_code = false;
                        inlines.push(Inline::FieldSeparator(props.clone()));
                    }
                },
                0x15 => {
                    flush(&mut pending, inlines, fields.in_code());
                    if fields.open.pop().is_some() {
                        inlines.push(Inline::FieldEnd(props.clone()));
                    }
                },
                _ if fields.in_code() => {
                    if code >= 0x20 || code == 0x09 {
                        pending.push(character);
                    }
                },
                0x01 if special => {
                    flush(&mut pending, inlines, false);
                    if !self.inline_equation(run, &props, location, inlines)? {
                        self.inline_picture(run, &props, location, inlines)?;
                    }
                },
                0x08 if special => {
                    flush(&mut pending, inlines, false);
                    if let Some(here) = cp {
                        self.floating_objects(here, context, &props, location, inlines)?;
                    }
                },
                0x02 if special => {
                    flush(&mut pending, inlines, false);
                    match context {
                        Context::Main => {
                            if let Some(reference) =
                                cp.and_then(|here| self.note_reference_at(here, &props))
                            {
                                inlines.push(reference);
                            }
                        },
                        Context::Note(kind) => inlines.push(Inline::NoteMark {
                            kind,
                            props: props.clone(),
                        }),
                        Context::Comment | Context::HeaderFooter { .. } => {},
                    }
                },
                0x05 if special => {
                    flush(&mut pending, inlines, false);
                    if context == Context::Main
                        && let Some(here) = cp
                        && let Some(&index) = self.comment_refs.get(&here)
                    {
                        inlines.push(Inline::CommentReference {
                            index,
                            props: props.clone(),
                        });
                    }
                },
                // The current page number, a special character that Word
                // displays as a PAGE field would.
                0x00 if special => {
                    flush(&mut pending, inlines, false);
                    inlines.push(Inline::FieldBegin(props.clone()));
                    inlines.push(Inline::FieldCode {
                        code: " PAGE ".to_owned(),
                        props: props.clone(),
                    });
                    inlines.push(Inline::FieldSeparator(props.clone()));
                    inlines.push(Inline::FieldEnd(props.clone()));
                },
                0x09 => {
                    flush(&mut pending, inlines, false);
                    inlines.push(Inline::Tab(props.clone()));
                },
                _ if special && run.properties().symbol.is_some() => {
                    flush(&mut pending, inlines, false);
                    if let Some(symbol) = run.properties().symbol {
                        let font = super::props::FontNames::font(&*self, symbol.font_index)
                            .unwrap_or_else(|| "Symbol".to_owned());
                        inlines.push(Inline::Symbol {
                            font,
                            character: symbol.character,
                            props: props.clone(),
                        });
                    }
                },
                0x0C if cp.is_some_and(|here| self.section_marks.contains(&here)) => {},
                0x0B | 0x0C | 0x0E => {
                    flush(&mut pending, inlines, false);
                    let kind = match code {
                        0x0B => BreakKind::Line,
                        0x0C => BreakKind::Page,
                        _ => BreakKind::Column,
                    };
                    inlines.push(Inline::Break {
                        kind,
                        props: props.clone(),
                    });
                },
                0x1E => {
                    flush(&mut pending, inlines, false);
                    inlines.push(Inline::NoBreakHyphen(props.clone()));
                },
                0x1F => {
                    flush(&mut pending, inlines, false);
                    inlines.push(Inline::SoftHyphen(props.clone()));
                },
                0x00..=0x1F => {},
                _ => pending.push(character),
            }
            if let Some(here) = cp.as_mut() {
                *here = here.saturating_add(character.len_utf16() as u32);
            }
        }
        flush(&mut pending, inlines, fields.in_code());
        self.recorder.converted(Category::CharacterFormatting, 1);
        Ok(())
    }

    /// The footnote or endnote reference at main-story position `cp`.
    fn note_reference_at(&self, cp: u32, props: &RunProps) -> Option<Inline> {
        let (kind, index) = if let Some(&index) = self.footnote_refs.get(&cp) {
            (NoteKind::Footnote, index)
        } else {
            (NoteKind::Endnote, *self.endnote_refs.get(&cp)?)
        };
        Some(Inline::NoteReference {
            kind,
            index,
            props: props.clone(),
        })
    }

    /// Converts an embedded MTEF equation to the model's LaTeX form.
    fn inline_equation(
        &mut self,
        run: &DocRun,
        props: &RunProps,
        location: Location,
        inlines: &mut Vec<Inline>,
    ) -> Result<bool> {
        if !run.has_mtef_equation() {
            return Ok(false);
        }
        let Some(storage_id) = run.properties().pic_offset else {
            self.recorder
                .dropped(Category::Equations, location, Reason::UnreadableSource)?;
            return Ok(false);
        };
        let Some(native) = self.document.equation_native(storage_id) else {
            self.recorder
                .dropped(Category::Equations, location, Reason::UnreadableSource)?;
            return Ok(false);
        };
        match litchi_equation::mtef_to_latex(native, &self.recorder.options().equation_limits) {
            Ok(latex) => {
                inlines.push(Inline::Equation {
                    latex,
                    props: props.clone(),
                });
                self.recorder.converted(Category::Equations, 1);
                Ok(true)
            },
            Err(_) => {
                self.recorder.dropped(
                    Category::Equations,
                    location,
                    Reason::EquationConversionFailed,
                )?;
                Ok(false)
            },
        }
    }

    /// The model image index of a DOC picture, reading it once.
    ///
    /// Pictures that store the same BLIP share one model image, so each
    /// BLIP is decoded once. Decoded pictures share a budget of
    /// [`Limits::max_output_bytes`](crate::Limits::max_output_bytes), the
    /// most the converted package can hold; a picture past it is dropped
    /// with a finding.
    pub(super) fn image_index(
        &mut self,
        picture: &litchi_doc::Image,
        location: Location,
    ) -> Result<Option<usize>> {
        let key = picture
            .drawing_shape_id()
            .map_or((false, picture.pic_offset()), |id| (true, id));
        if let Some(&index) = self.images.get(&key) {
            return Ok(Some(index));
        }
        let file = match self.document.image_data(picture) {
            Ok(file) => file,
            Err(_) => {
                self.recorder
                    .dropped(Category::Images, location, Reason::UnreadableSource)?;
                return Ok(None);
            },
        };
        let Ok(stored) = file.data() else {
            self.recorder
                .dropped(Category::Images, location, Reason::UnreadableSource)?;
            return Ok(None);
        };
        let blip = BlipKey::new(&self.blip_hasher, file.kind(), stored);
        match self.blips.get(&blip) {
            Some(&BlipState::Decoded(index)) => {
                self.images.insert(key, index);
                return Ok(Some(index));
            },
            Some(&state) => {
                self.drop_blip(state, file.kind(), location)?;
                return Ok(None);
            },
            None => {},
        }
        // A metafile is stored compressed and a WMF without its placeable
        // header; the package part is the standalone file.
        let budget = self.image_budget;
        #[cfg(test)]
        BLIP_DECODES.with(|count| count.set(count.get() + 1));
        let data = match file.file_data_within(budget) {
            Ok(Some(data)) => data,
            failed => {
                // Remembered, so that no other reference decodes it again.
                let state = if failed.is_ok() {
                    BlipState::OverBudget
                } else {
                    BlipState::Unreadable
                };
                self.blips.insert(blip, state);
                self.drop_blip(state, file.kind(), location)?;
                return Ok(None);
            },
        };
        let mut bytes = data.into_owned();
        let mut kind = crate::word::bridge::model_kind(image::sniff(&bytes));
        if kind == ImageKind::Other && file.kind() == litchi_doc::writer::PictureKind::Dib {
            bytes = crate::word::bridge::bitmap_file(&bytes);
            kind = ImageKind::Bmp;
        } else if kind == ImageKind::Other && file.kind() == litchi_doc::writer::PictureKind::Pict {
            kind = ImageKind::Pict;
        }
        self.image_budget = budget.saturating_sub(u64::try_from(bytes.len()).unwrap_or(u64::MAX));
        let index = self.model.images.len();
        self.model.images.push(ImageData { bytes, kind });
        self.images.insert(key, index);
        self.blips.insert(blip, BlipState::Decoded(index));
        Ok(Some(index))
    }

    /// Records a picture whose BLIP was not decoded as dropped.
    fn drop_blip(
        &mut self,
        state: BlipState,
        kind: litchi_doc::writer::PictureKind,
        location: Location,
    ) -> Result<()> {
        let reason = match state {
            BlipState::OverBudget => Reason::ImageConversionFailed {
                from: report_kind(kind),
            },
            BlipState::Decoded(_) | BlipState::Unreadable => Reason::UnreadableSource,
        };
        self.recorder.dropped(Category::Images, location, reason)
    }

    /// The displayed size of an inline picture in EMUs, from its `PICF`.
    fn picture_size(
        &self,
        picture: &litchi_doc::Image,
        [l, t, r, b]: [i32; 4],
    ) -> Option<(i64, i64)> {
        let data = self.document.data_stream()?;
        let offset = usize::try_from(picture.pic_offset()).ok()?;
        let fields = litchi_doc::image::PictureFields::try_parse(data, offset)?;
        let scale = |goal: i16, factor: i16, near: i16, far: i16, a: i32, b: i32| {
            let factor = if factor <= 0 { 1000 } else { i64::from(factor) };
            let goal = i64::from(goal);
            // Older Word files repeat the OfficeArt crop in twips in the
            // PICF. Only subtract it when both distances match this shape.
            let matches = |value: i16, edge: i32| {
                (i64::from(value) * 100_000 - goal * i64::from(edge)).abs() <= 100_000
            };
            let visible = if (a != 0 || b != 0) && matches(near, a) && matches(far, b) {
                goal - i64::from(near) - i64::from(far)
            } else {
                goal
            };
            visible * factor / 1000 * crate::shared::units::EMU_PER_TWIP
        };
        let width = scale(
            fields.dxa_goal,
            fields.mx,
            fields.dxa_reserved1,
            fields.dxa_reserved2,
            l,
            r,
        );
        let height = scale(
            fields.dya_goal,
            fields.my,
            fields.dya_reserved1,
            fields.dya_reserved2,
            t,
            b,
        );
        (width > 0 && height > 0).then_some((width, height))
    }

    fn inline_picture(
        &mut self,
        run: &DocRun,
        props: &RunProps,
        location: Location,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        let Some(picture) = run.image() else {
            if run.is_ole_object() {
                self.recorder.dropped(
                    Category::EmbeddedObjects,
                    location,
                    Reason::NotYetSupported,
                )?;
            }
            return Ok(());
        };
        let previous = self.model.images.len();
        let Some(source) = self.image_index(picture, location)? else {
            return Ok(());
        };
        let (image, description) = self.picture_attributes(picture, source, previous, location)?;
        let (width, height) = self
            .picture_size(picture, self.resources.picture_crops.resolve(image).1)
            .or_else(|| intrinsic_size(&self.model.images[source]))
            .unwrap_or((914_400, 914_400));
        inlines.push(Inline::Picture(Picture {
            image,
            width,
            height,
            floating: None,
            description,
            props: props.clone(),
        }));
        Ok(())
    }

    fn picture_attributes(
        &mut self,
        picture: &litchi_doc::image::Image,
        image: usize,
        previous: usize,
        location: Location,
    ) -> Result<(usize, Option<String>)> {
        let (description, crop) = match self.document.image_attributes(picture) {
            Ok(attributes) => attributes,
            Err(_) => {
                self.recorder
                    .degraded(Category::Images, location, Reason::UnreadableSource)?;
                (None, [0; 4])
            },
        };
        let crop = crop.map(|v| (f64::from(v) * (100_000.0 / 65_536.0)).round() as i32);
        let index =
            self.resources
                .picture_crops
                .place(&mut self.model.images, image, previous, crop);
        Ok((index, description))
    }

    /// The floating pictures anchored at `cp`; other drawings are reported.
    fn floating_objects(
        &mut self,
        cp: u32,
        context: Context,
        props: &RunProps,
        location: Location,
        inlines: &mut Vec<Inline>,
    ) -> Result<()> {
        let pictures = self.document.floating_images_at(cp).unwrap_or_default();
        let anchor_cp = match context {
            Context::HeaderFooter { .. } => self
                .document
                .fib()
                .get_header_range()
                .map(|(start, _)| cp.saturating_sub(start))
                .unwrap_or(cp),
            _ => cp,
        };
        if matches!(context, Context::HeaderFooter { header: true })
            && self.watermark(anchor_cp, &pictures, location)?
        {
            return Ok(());
        }
        let anchors: Vec<litchi_doc::parts::spa::ShapeAnchor> = self
            .document
            .shape_positions()
            .iter()
            .chain(self.document.header_shape_positions())
            .filter(|anchor| anchor.cp == anchor_cp)
            .cloned()
            .collect();
        // A text box carries its text from the textbox story; the model holds
        // it as a text box at the anchor, after the anchor's pictures.
        let header = matches!(context, Context::HeaderFooter { .. });
        let text_boxes = match self.document.text_boxes_at(cp) {
            Ok(text_boxes) => text_boxes,
            Err(_) => {
                self.recorder
                    .dropped(Category::Shapes, location, Reason::UnreadableSource)?;
                Vec::new()
            },
        };
        if pictures.is_empty() && text_boxes.is_empty() {
            if !anchors.is_empty() {
                self.recorder
                    .dropped(Category::Shapes, location, Reason::NotYetSupported)?;
            }
            return Ok(());
        }
        for picture in pictures {
            let previous = self.model.images.len();
            let Some(image) = self.image_index(&picture, location)? else {
                continue;
            };
            let anchor = picture.drawing_shape_id().and_then(|id| {
                anchors
                    .iter()
                    .find(|anchor| anchor.spa.shape_id == id)
                    .or(anchors.first())
            });
            let (width, height, floating) = match anchor {
                Some(anchor) => {
                    let spa = &anchor.spa;
                    let emu = |twips: i32| i64::from(twips) * crate::shared::units::EMU_PER_TWIP;
                    (
                        emu(spa.right.saturating_sub(spa.left)).max(1),
                        emu(spa.bottom.saturating_sub(spa.top)).max(1),
                        Some(floating(spa)),
                    )
                },
                None => {
                    let (width, height) =
                        intrinsic_size(&self.model.images[image]).unwrap_or((914_400, 914_400));
                    (width, height, None)
                },
            };
            let (image, description) =
                self.picture_attributes(&picture, image, previous, location)?;
            inlines.push(Inline::Picture(Picture {
                image,
                width,
                height,
                floating,
                description,
                props: props.clone(),
            }));
        }
        for textbox in text_boxes {
            let anchor = anchors
                .iter()
                .find(|anchor| anchor.spa.shape_id == textbox.shape_id)
                .or(anchors.first());
            let flattened = flatten_text_box(&textbox.text);
            if flattened.tables {
                self.recorder
                    .degraded(Category::Tables, location, Reason::FlattenedToText)?;
            }
            if flattened.pictures {
                self.recorder
                    .dropped(Category::Images, location, Reason::NotYetSupported)?;
            }
            if flattened.objects {
                self.recorder.dropped(
                    Category::EmbeddedObjects,
                    location,
                    Reason::NotYetSupported,
                )?;
            }
            if flattened.drawings {
                self.recorder
                    .dropped(Category::Shapes, location, Reason::NotYetSupported)?;
            }
            if flattened.fields {
                self.recorder
                    .degraded(Category::Fields, location, Reason::FlattenedToText)?;
            }
            inlines.push(Inline::TextBox {
                text: flattened.text,
                floating: anchor.map(|anchor| floating(&anchor.spa)),
                props: props.clone(),
            });
            self.written_text_boxes.insert((header, textbox.shape_id));
        }
        Ok(())
    }
}

/// A text box story reduced to the text a flattened text box can show.
#[derive(Debug, Default, PartialEq, Eq)]
struct FlattenedTextBox {
    /// The visible text: field results without their instructions, a cell
    /// or row mark as a tab, and no other control characters. It ends with
    /// the paragraph mark that closes the story, so the text after the box,
    /// another box included, starts on a line of its own.
    text: String,
    /// The story held table cells.
    tables: bool,
    /// The story held fields, of which only the results remain.
    fields: bool,
    /// The story held an inline picture or an `INCLUDEPICTURE` field.
    pictures: bool,
    /// The story held an embedded object (`EMBED`).
    objects: bool,
    /// The story held a floating drawing's anchor (U+0008).
    drawings: bool,
}

/// Flatten a text box story. A field's instruction, from its U+0013 to its
/// U+0014 separator or, without one, its U+0015 end, is not shown text, so
/// only the field results remain, nested fields included.
fn flatten_text_box(story: &str) -> FlattenedTextBox {
    let mut flattened = FlattenedTextBox::default();
    // One entry per open field: whether its instruction is still running,
    // and the instruction text read so far.
    let mut fields: Vec<(bool, String)> = Vec::new();
    for character in story.chars() {
        match character {
            '\u{13}' => {
                flattened.fields = true;
                fields.push((true, String::new()));
                continue;
            },
            '\u{14}' => {
                if let Some((instruction, code)) = fields.last_mut()
                    && *instruction
                {
                    *instruction = false;
                    classify_field_code(code, &mut flattened);
                }
                continue;
            },
            '\u{15}' => {
                if let Some((instruction, code)) = fields.pop()
                    && instruction
                {
                    classify_field_code(&code, &mut flattened);
                }
                continue;
            },
            _ => {},
        }
        if let Some((true, code)) = fields.last_mut() {
            code.push(character);
            continue;
        }
        if fields.iter().any(|(instruction, _)| *instruction) {
            continue;
        }
        match character {
            '\u{1}' => flattened.pictures = true,
            '\u{8}' => flattened.drawings = true,
            '\u{7}' => {
                flattened.tables = true;
                flattened.text.push('\t');
            },
            '\t' | '\n' | '\r' => flattened.text.push(character),
            // A line, page or column break keeps its place as a line break.
            '\u{b}' | '\u{c}' | '\u{e}' => flattened.text.push('\r'),
            control if control < ' ' => {},
            other => flattened.text.push(other),
        }
    }
    if !flattened.text.is_empty() && !flattened.text.ends_with('\r') {
        flattened.text.push('\r');
    }
    flattened
}

/// Record what a dropped field instruction showed: an embedded object or a
/// linked picture.
fn classify_field_code(code: &str, flattened: &mut FlattenedTextBox) {
    match code
        .split_whitespace()
        .next()
        .map(str::to_ascii_uppercase)
        .as_deref()
    {
        Some("EMBED") => flattened.objects = true,
        Some("INCLUDEPICTURE") => flattened.pictures = true,
        _ => {},
    }
}

fn floating(spa: &litchi_doc::parts::spa::Spa) -> Floating {
    use litchi_doc::parts::spa::{ShapeHorizontalOrigin, ShapeTextWrap, ShapeVerticalOrigin};
    let emu = |twips: i32| i64::from(twips) * crate::shared::units::EMU_PER_TWIP;
    Floating {
        x: emu(spa.left),
        y: emu(spa.top),
        horizontal_from: match spa.horizontal_origin {
            ShapeHorizontalOrigin::Margin => HorizontalFrom::Margin,
            ShapeHorizontalOrigin::Page => HorizontalFrom::Page,
            ShapeHorizontalOrigin::Column => HorizontalFrom::Column,
        },
        vertical_from: match spa.vertical_origin {
            ShapeVerticalOrigin::Margin => VerticalFrom::Margin,
            ShapeVerticalOrigin::Page => VerticalFrom::Page,
            ShapeVerticalOrigin::Paragraph => VerticalFrom::Paragraph,
        },
        wrap: match spa.wrap {
            ShapeTextWrap::Around | ShapeTextWrap::Square => Wrap::Square,
            ShapeTextWrap::TopAndBottom => Wrap::TopAndBottom,
            ShapeTextWrap::None => Wrap::None,
            ShapeTextWrap::Tight => Wrap::Tight,
            ShapeTextWrap::Through => Wrap::Through,
        },
        behind_text: spa.below_text,
    }
}

/// The pixel size of a raster picture at 96 dpi, in EMUs.
pub(crate) fn intrinsic_size(image: &ImageData) -> Option<(i64, i64)> {
    let format = match image.kind {
        ImageKind::Png => ::image::ImageFormat::Png,
        ImageKind::Jpeg => ::image::ImageFormat::Jpeg,
        ImageKind::Gif => ::image::ImageFormat::Gif,
        ImageKind::Bmp => ::image::ImageFormat::Bmp,
        ImageKind::Tiff => ::image::ImageFormat::Tiff,
        _ => return None,
    };
    let reader = ::image::ImageReader::with_format(std::io::Cursor::new(&image.bytes), format);
    let (width, height) = reader.into_dimensions().ok()?;
    let emu = |pixels: u32| i64::from(pixels) * 9525;
    Some((emu(width), emu(height)))
}

/// Drops trailing empty paragraphs (a story's guard paragraph mark).
fn trim_trailing_empty(blocks: &mut Vec<Block>) {
    while let Some(Block::Paragraph(paragraph)) = blocks.last() {
        if paragraph.inlines.is_empty() && blocks.len() > 1 {
            blocks.pop();
        } else {
            break;
        }
    }
}

/// The tracked change of a DOC run.
fn revision(run: &DocRun) -> Option<crate::word::model::Revision> {
    use crate::word::model::{CommentDate, Revision, RevisionKind};
    let (kind, mark) = match (run.deletion_revision(), run.insertion_revision()) {
        (Some(mark), _) => (RevisionKind::Deleted, mark),
        (None, Some(mark)) => (RevisionKind::Inserted, mark),
        (None, None) => return None,
    };
    Some(Revision {
        kind,
        author: mark.author.clone(),
        date: mark
            .timestamp
            .filter(|date| date.year > 0 && date.month > 0 && date.day > 0)
            .map(|date| CommentDate {
                year: date.year,
                month: date.month,
                day: date.day,
                hour: date.hour,
                minute: date.minute,
            }),
    })
}

/// Joins adjacent text items of one formatting.
pub(in crate::word) fn merge_text(inlines: &mut Vec<Inline>) {
    if inlines.len() == inlines.capacity() && inlines.len() <= 1 {
        return;
    }
    let mut merged: Vec<Inline> = Vec::with_capacity(inlines.len());
    for inline in inlines.drain(..) {
        if let (
            Some(Inline::Text { text, props }),
            Inline::Text {
                text: next,
                props: next_props,
            },
        ) = (merged.last_mut(), &inline)
            && props == next_props
        {
            text.push_str(next);
            continue;
        }
        merged.push(inline);
    }
    *inlines = merged;
}

#[cfg(test)]
mod tests {
    use super::{
        Context, DocParagraph, DocStory, FieldState, FlattenedTextBox, Inline, Mark, NoteKind,
        Reader, RunProps, flatten_text_box,
    };
    use crate::report::{Location, Recorder};

    #[test]
    fn plain_runs_preserve_field_codes_and_interior_anchors() {
        let bytes = include_bytes!("../../../../../test-data/ole/doc/HeaderFooterUnicode.doc");
        let package = litchi_doc::Package::from_bytes(bytes).unwrap();
        let document = package.document();
        let paragraphs = document.story_paragraphs(DocStory::Main).unwrap();
        let run = paragraphs
            .iter()
            .flat_map(DocParagraph::iter_runs)
            .find(|run| {
                !run.properties().is_spec
                    && run.cp_range().is_some()
                    && run.text().is_ok_and(|text| {
                        text.len() >= 6 && text.bytes().all(|byte| (0x20..0x7f).contains(&byte))
                    })
            })
            .unwrap();
        let text = run.text().unwrap();
        let start = run.cp_range().unwrap().start();
        let options = crate::Options::new();
        let mut recorder = Recorder::new(&options);
        let mut reader = Reader::new(&document, &mut recorder);
        let mut inlines = Vec::new();
        let mut field = FieldState { open: vec![true] };
        reader
            .run_inlines(
                run,
                RunProps::default(),
                Context::Main,
                &mut field,
                Location::Document,
                &mut inlines,
            )
            .unwrap();
        assert!(matches!(inlines.as_slice(), [Inline::FieldCode { code, .. }] if code == text));

        inlines.clear();
        reader
            .marks
            .entry(start + 2)
            .or_default()
            .push(Mark::BookmarkStart {
                id: 7,
                name: "inside".into(),
            });
        reader.footnote_refs.insert(start + 4, 0);
        reader
            .run_inlines(
                run,
                RunProps::default(),
                Context::Main,
                &mut FieldState::default(),
                Location::Document,
                &mut inlines,
            )
            .unwrap();
        assert!(matches!(inlines.as_slice(), [
            Inline::Text { text: head, .. }, Inline::BookmarkStart { id: 7, .. },
            Inline::Text { text: middle, .. }, Inline::NoteReference { kind: NoteKind::Footnote, index: 0, .. },
            Inline::Text { text: rest, .. }
        ] if head == &text[..2] && middle == &text[2..4] && rest == &text[4..]));
    }

    #[test]
    fn text_box_fields_keep_only_their_results() {
        let story = "Mail \u{13} HYPERLINK \"mailto:a@b.c\" \u{14}a@b.c\u{15} now\r\
                     \u{13} EMBED Word.Picture.8 \u{14}\u{1}\u{15}\r\
                     \u{13} SEQ CHAPTER \\h \\r 1\u{15}Cell\u{7}Next\u{7}\u{7}\r\
                     \u{13}A \u{13}B\u{15} C\u{14}outer\u{15}\u{8}";
        assert_eq!(
            flatten_text_box(story),
            FlattenedTextBox {
                text: "Mail a@b.c now\r\rCell\tNext\t\t\router\r".to_string(),
                tables: true,
                fields: true,
                pictures: true,
                objects: true,
                drawings: true,
            }
        );
        let breaks = flatten_text_box("line\u{b}page\u{c}column\u{e}end");
        assert_eq!(breaks.text, "line\rpage\rcolumn\rend\r");
        let plain = flatten_text_box("plain\rtext");
        assert_eq!(plain.text, "plain\rtext\r");
        assert!(
            !(plain.tables || plain.fields || plain.pictures || plain.objects || plain.drawings)
        );
        let linked = flatten_text_box("\u{13} INCLUDEPICTURE \"x.png\" \u{14}\u{1}\u{15}");
        assert!(linked.pictures && !linked.objects);
        assert_eq!(linked.text, "");
    }
}

/// A stored BLIP, by its kind and a digest of its stored bytes: pictures
/// that store the same BLIP, in the BStore or each after its own `PICF`,
/// share one decoded model image.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(super) struct BlipKey {
    kind: litchi_doc::writer::PictureKind,
    length: usize,
    digest: u64,
}

impl BlipKey {
    /// The key of `stored`, digested with a per-conversion random key so
    /// that a document cannot make two different BLIPs collide.
    fn new(
        hasher: &std::collections::hash_map::RandomState,
        kind: litchi_doc::writer::PictureKind,
        stored: &[u8],
    ) -> Self {
        use std::hash::BuildHasher as _;
        Self {
            kind,
            length: stored.len(),
            digest: hasher.hash_one(stored),
        }
    }
}

#[cfg(test)]
thread_local! {
    /// BLIP decodes this thread attempted, for tests.
    pub(crate) static BLIP_DECODES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// What decoding a stored BLIP gave.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum BlipState {
    /// The model image index of the decoded picture.
    Decoded(usize),
    /// The decoded-picture budget could not hold it.
    OverBudget,
    /// It could not be decoded.
    Unreadable,
}

/// The report's image kind of a stored BLIP kind.
fn report_kind(kind: litchi_doc::writer::PictureKind) -> crate::report::ImageKind {
    use crate::report::ImageKind as Report;
    use litchi_doc::writer::PictureKind as Stored;
    match kind {
        Stored::Emf => Report::Emf,
        Stored::Wmf => Report::Wmf,
        Stored::Pict => Report::Pict,
        Stored::Jpeg | Stored::CmykJpeg => Report::Jpeg,
        Stored::Png => Report::Png,
        Stored::Dib => Report::Bmp,
        Stored::Tiff => Report::Tiff,
        _ => Report::Other,
    }
}
