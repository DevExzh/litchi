//! Story content, inline objects and change ranges.

use super::fields::{Fields, toc_ranges};
use super::lists::Lists;
use super::sections::Transition;
use super::*;
use crate::shared::odf::units::emu_to_cm;
use crate::word::inline_props;

#[derive(Default)]
pub(super) struct Flow {
    lists: Lists,
    fields: Fields,
}

impl Flow {
    pub(super) fn close_lists(&mut self, out: &mut String) {
        self.lists.close(out);
    }
    pub(super) fn finish(
        &mut self,
        w: &mut Writer<'_, '_, '_>,
        out: &mut String,
        loc: Location,
    ) -> Result<()> {
        self.close_lists(out);
        if !self.fields.is_empty() {
            w.loss(Category::Fields, loc)?;
        }
        Ok(())
    }
}

fn timestamp(d: CommentDate) -> Option<String> {
    let value = format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:00",
        d.year, d.month, d.day, d.hour, d.minute
    );
    litchi_core::metadata::Timestamp::parse(&value)
        .ok()
        .map(|_| value)
}

/// XML whitespace at an inline boundary can be collapsed by a consumer.
fn text_content(out: &mut String, text: &str) -> bool {
    let mut dropped = false;
    let mut offset = 0;
    let mut iter = text.char_indices().peekable();
    while let Some((i, c)) = iter.next() {
        if !matches!(c, ' ' | '\t' | '\n' | '\r') {
            continue;
        }
        dropped |= push_escaped(out, &text[offset..i]);
        offset = i + 1;
        match c {
            ' ' => {
                while iter.next_if(|(_, c)| *c == ' ').is_some() {
                    offset += 1;
                }
                let n = offset - i;
                if n > 1 {
                    let _ = write!(out, "<text:s text:c=\"{n}\"/>");
                } else if i == 0
                    || offset == text.len()
                    || text.as_bytes()[i - 1].is_ascii_control()
                    || text.as_bytes()[offset].is_ascii_control()
                {
                    out.push_str("<text:s/>");
                } else {
                    out.push(' ');
                }
            },
            '\t' => out.push_str("<text:tab/>"),
            _ => {
                if c == '\r' && iter.next_if(|(_, c)| *c == '\n').is_some() {
                    offset += 1;
                }
                out.push_str("<text:line-break/>");
            },
        }
    }
    dropped | push_escaped(out, &text[offset..])
}

impl Writer<'_, '_, '_> {
    pub(super) fn blocks(
        &mut self,
        blocks: &[Block],
        story: Story,
        out: &mut String,
    ) -> Result<()> {
        let mut flow = Flow::default();
        self.block_range(blocks, story, &Transition::default(), &mut flow, out)?;
        flow.finish(self, out, Location::Document)
    }

    pub(super) fn block_range(
        &mut self,
        blocks: &[Block],
        story: Story,
        first: &Transition<'_>,
        flow: &mut Flow,
        out: &mut String,
    ) -> Result<()> {
        let tocs = toc_ranges(blocks);
        let mut toc_end = None;
        let regular = Transition::default();
        for (i, block) in blocks.iter().enumerate() {
            if toc_end.is_none()
                && let Some((end, code)) = tocs.get(&i)
            {
                flow.close_lists(out);
                self.toc_id += 1;
                let loc = Location::Paragraph {
                    story,
                    index: *self.paragraph_counts.get(&story).unwrap_or(&0),
                };
                let source = fields::toc_source(code, self, loc)?;
                let _ = write!(
                    out,
                    "<text:table-of-content text:name=\"Contents{}\">{source}<text:index-body>",
                    self.toc_id
                );
                toc_end = Some(*end);
            }
            let transition = if i == 0 { first } else { &regular };
            match block {
                Block::Paragraph(p) => self.paragraph(p, transition, story, flow, out)?,
                Block::Table(t) => {
                    flow.close_lists(out);
                    if flow.fields.visible() {
                        self.table(t, story, transition, out)?;
                    }
                },
            }
            self.check_part_size(out.len())?;
            if toc_end == Some(i) {
                flow.close_lists(out);
                out.push_str("</text:index-body></text:table-of-content>");
                toc_end = None;
            }
        }
        Ok(())
    }

    pub(super) fn paragraph(
        &mut self,
        p: &Paragraph,
        transition: &Transition<'_>,
        story: Story,
        flow: &mut Flow,
        out: &mut String,
    ) -> Result<()> {
        let count = self.paragraph_counts.entry(story).or_default();
        let loc = Location::Paragraph {
            story,
            index: *count,
        };
        *count += 1;
        let (outline, numbering) = self.outline_and_list(p);
        flow.lists.paragraph(self, out, story, numbering, loc)?;
        let tag = if outline.is_some() {
            "text:h"
        } else {
            "text:p"
        };
        let numbered = numbering.and_then(|r| r.instance).is_some();
        self.open_paragraph(out, p, outline, numbered, transition, loc)?;
        flow.fields.reopen(out);
        for inline in &p.inlines {
            if flow.fields.scalar()
                && (!matches!(
                    inline,
                    Inline::Text { .. }
                        | Inline::Tab(_)
                        | Inline::NoBreakHyphen(_)
                        | Inline::SoftHyphen(_)
                        | Inline::Break {
                            kind: BreakKind::Line,
                            ..
                        }
                        | Inline::Symbol { .. }
                        | Inline::FieldEnd(_)
                ) || inline_props(inline).is_some_and(|p| {
                    // A scalar cannot contain the span that hides this part
                    // of a link. Keep its styled cache and report the loss.
                    p.revision.is_some() || p.hidden == Some(true) && flow.fields.in_link()
                }))
            {
                flow.fields.rich_result(self, out, loc)?;
            }
            match inline {
                Inline::FieldBegin(_) => flow.fields.begin(),
                Inline::FieldCode { code, .. } => flow.fields.code(code),
                Inline::FieldSeparator(_) => flow.fields.separator(self, out, loc)?,
                Inline::FieldEnd(_) => flow.fields.end(self, out, loc)?,
                _ if !flow.fields.visible() => {},
                Inline::Break {
                    kind: kind @ (BreakKind::Page | BreakKind::Column),
                    props,
                } if props.revision.is_none() => {
                    flow.fields.close(out);
                    let _ = write!(out, "</{tag}>");
                    let transition = Transition {
                        before: Some(if *kind == BreakKind::Page {
                            "page"
                        } else {
                            "column"
                        }),
                        ..Default::default()
                    };
                    self.open_paragraph(out, p, outline, numbered, &transition, loc)?;
                    flow.fields.reopen(out);
                },
                inline => self.inline(out, inline, story, loc, flow.fields.scalar())?,
            }
        }
        // Scalar fields cannot span paragraphs. Keeping the cache avoids
        // inserting a second live page number or date in the next paragraph.
        if flow.fields.scalar() {
            flow.fields.rich_result(self, out, loc)?;
        }
        flow.fields.close(out);
        let _ = write!(out, "</{tag}>");
        Ok(())
    }

    fn open_paragraph(
        &mut self,
        out: &mut String,
        p: &Paragraph,
        outline: Option<u8>,
        numbered: bool,
        transition: &Transition<'_>,
        loc: Location,
    ) -> Result<()> {
        let (mut a, props) = transition.attrs();
        if p.props
            .numbering
            .is_some_and(|list| list.instance.is_none())
        {
            // Switches off the list of the paragraph's style.
            attr(&mut a, "style:list-style-name", "");
        }
        let mut children = self.para_properties(&p.props, props);
        children.push_str(&self.run_properties(&p.mark));
        if p.mark.revision.is_some() {
            self.lost.note(
                Category::TrackedChanges,
                "paragraph break kept without its revision",
            );
        }
        if p.mark.style.is_some() {
            self.loss(Category::ParagraphFormatting, loc)?;
        }
        let parent = self.paragraph_parent(p);
        let style = self.optional_style("paragraph", parent, a, children);
        styled(
            out,
            if outline.is_some() {
                "text:h"
            } else {
                "text:p"
            },
            "text:style-name",
            &style,
        );
        if let Some(level) = outline {
            attr(out, "text:outline-level", &(level + 1).to_string());
            if !numbered {
                attr(out, "text:is-list-header", "true");
            }
        }
        out.push('>');
        Ok(())
    }

    fn inline(
        &mut self,
        out: &mut String,
        inline: &Inline,
        story: Story,
        loc: Location,
        scalar: bool,
    ) -> Result<()> {
        let mut xml = String::new();
        let mut props = inline_props(inline);
        let symbol_props;
        match inline {
            Inline::Text { text, .. } => {
                if if scalar {
                    literal(&mut xml, text)
                } else {
                    text_content(&mut xml, text)
                } {
                    self.loss(Category::Text, loc)?;
                }
            },
            Inline::Tab(_) => xml.push_str(if scalar { "&#9;" } else { "<text:tab/>" }),
            Inline::Break { kind, .. } => {
                xml.push_str(if scalar {
                    "&#10;"
                } else {
                    "<text:line-break/>"
                });
                if *kind != BreakKind::Line {
                    self.loss(Category::ParagraphFormatting, loc)?;
                }
            },
            Inline::NoBreakHyphen(_) => xml.push('\u{2011}'),
            Inline::SoftHyphen(_) => xml.push('\u{ad}'),
            Inline::Symbol {
                font,
                character,
                props: p,
            } => {
                symbol_props = RunProps {
                    fonts: Fonts {
                        ascii: Some(font.clone()),
                        high_ansi: Some(font.clone()),
                        ..p.fonts.clone()
                    },
                    ..p.clone()
                };
                props = Some(&symbol_props);
                if let Some(c) = char::from_u32((*character).into())
                    && !c.is_control()
                {
                    text_content(&mut xml, &c.to_string());
                } else {
                    self.rec
                        .dropped(Category::Text, loc, Reason::UnreadableSource)?;
                }
            },
            // A header or footer repeated on several master pages repeats
            // its bookmarks; ODF bookmark names are unique, so only the
            // first copy keeps them.
            Inline::BookmarkStart { id, name } => {
                let first = self.bookmark_names.insert(name.clone());
                self.bookmarks.insert(*id, first.then(|| name.clone()));
                if first {
                    xml = element(
                        "text:bookmark-start",
                        &format!(" text:name=\"{}\"", escaped(name)),
                        "",
                    );
                }
            },
            Inline::BookmarkEnd { id } => {
                if let Some(name) = self.bookmarks.remove(id) {
                    if let Some(name) = name {
                        xml = element(
                            "text:bookmark-end",
                            &format!(" text:name=\"{}\"", escaped(&name)),
                            "",
                        );
                    }
                } else {
                    self.rec
                        .dropped(Category::Bookmarks, loc, Reason::UnreadableSource)?;
                }
            },
            Inline::NoteReference { kind, index, .. } => {
                self.note(&mut xml, *kind, *index, story, loc)?
            },
            Inline::NoteMark { .. } => return Ok(()), // text:note-citation supplies the label.
            Inline::CommentStart { index } | Inline::CommentReference { index, .. } => {
                self.annotation(&mut xml, *index, story, loc)?
            },
            // Only the copy of a repeated region that holds the annotation
            // closes it.
            Inline::CommentEnd { index } => {
                if self.open_annotations.remove(index) {
                    xml = element(
                        "office:annotation-end",
                        &format!(" office:name=\"comment{index}\""),
                        "",
                    );
                } else if !self.comments.contains(index) {
                    self.loss(Category::Comments, loc)?;
                }
            },
            Inline::Picture(p) => {
                let (index, crop) = self.extra.picture_crops.resolve(p.image);
                if let Some(Some(image)) = self.media.get(index) {
                    let path = image.path(self.extra.picture_crops.media_index(index));
                    let mut drawing = element(
                        "draw:image",
                        &format!(
                            " xlink:href=\"{path}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\""
                        ),
                        "",
                    );
                    if let Some(title) = self.extra.picture_titles.get(&index) {
                        drawing.push_str(&element("svg:title", "", &escaped(title)));
                    }
                    if let Some(desc) = &p.description {
                        drawing.push_str(&element("svg:desc", "", &escaped(desc)));
                    }
                    let clip = if crop == [0; 4] {
                        None
                    } else {
                        let size = self
                            .image_sizes
                            .entry(index)
                            .or_insert_with(|| crate::word::picture::natural(&image.bytes));
                        let clip = super::super::crop::write(crop, *size);
                        if clip.is_none() {
                            self.rec.degraded(Category::Images,loc,Reason::StoryPicture {
                                message: "The original picture size is unknown. The ODT picture was left uncropped."
                            })?;
                        }
                        clip
                    };
                    xml = self.frame(
                        p.floating,
                        Some((p.width, p.height)),
                        clip.as_deref(),
                        &drawing,
                        loc,
                    )?;
                } else if index >= self.media.len() {
                    self.rec
                        .dropped(Category::Images, loc, Reason::UnreadableSource)?;
                }
            },
            Inline::TextBox { text, floating, .. } => {
                let mut content = String::new();
                for paragraph in text.split('\n') {
                    content.push_str("<text:p>");
                    if text_content(&mut content, paragraph) {
                        self.loss(Category::Text, loc)?;
                    }
                    content.push_str("</text:p>");
                }
                xml = self.frame(
                    *floating,
                    None,
                    None,
                    &element(
                        "draw:text-box",
                        " fo:min-width=\"0.1cm\" fo:min-height=\"0.1cm\"",
                        &content,
                    ),
                    loc,
                )?;
            },
            Inline::Equation { latex, .. } => {
                self.equations
                    .push(equations::equation(latex, loc, self.rec)?);
                let index = self.equations.len();
                xml = format!(
                    r#"<draw:frame text:anchor-type="as-char"><draw:object xlink:href="./Formula{index}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>"#
                );
            },
            Inline::FieldBegin(_)
            | Inline::FieldCode { .. }
            | Inline::FieldSeparator(_)
            | Inline::FieldEnd(_) => return Ok(()),
        }
        if let Some(p) = props {
            let properties = self.run_properties(p);
            let style = self.optional_style("text", p.style, String::new(), properties);
            if !style.is_empty() && !xml.is_empty() {
                if scalar {
                    self.loss(Category::CharacterFormatting, loc)?;
                } else {
                    xml = element("text:span", &format!(" text:style-name=\"{style}\""), &xml);
                }
            }
            if let Some(revision) = &p.revision {
                if scalar {
                    self.loss(Category::TrackedChanges, loc)?;
                } else {
                    self.revision(out, &xml, revision, loc)?;
                    return Ok(());
                }
            }
        }
        out.push_str(&xml);
        Ok(())
    }

    fn frame(
        &mut self,
        floating: Option<Floating>,
        size: Option<(i64, i64)>,
        clip: Option<&str>,
        child: &str,
        loc: Location,
    ) -> Result<String> {
        let mut a = String::new();
        let mut props = String::new();
        if let Some(clip) = clip {
            attr(&mut props, "fo:clip", clip);
        }
        if let Some(f) = floating {
            attr(&mut props, "style:horizontal-pos", "from-left");
            attr(
                &mut props,
                "style:horizontal-rel",
                match f.horizontal_from {
                    HorizontalFrom::Margin => "page-content",
                    HorizontalFrom::Page => "page",
                    HorizontalFrom::Column => "paragraph-content",
                    HorizontalFrom::Character => "char",
                },
            );
            attr(&mut props, "style:vertical-pos", "from-top");
            attr(
                &mut props,
                "style:vertical-rel",
                match f.vertical_from {
                    VerticalFrom::Margin => "page-content",
                    VerticalFrom::Page => "page",
                    VerticalFrom::Paragraph => "paragraph",
                    VerticalFrom::Line => "line",
                },
            );
            attr(
                &mut props,
                "style:wrap",
                match f.wrap {
                    Wrap::None | Wrap::Through => "run-through",
                    Wrap::TopAndBottom => "none",
                    Wrap::Square | Wrap::Tight => "parallel",
                },
            );
            if f.wrap == Wrap::Tight {
                attr(&mut props, "style:wrap-contour", "true");
            }
            if f.behind_text {
                attr(&mut props, "style:run-through", "background");
            }
            if f.horizontal_from == HorizontalFrom::Column
                || matches!(f.wrap, Wrap::Through | Wrap::Tight)
            {
                self.loss(Category::Shapes, loc)?;
            }
        }
        if !props.is_empty() {
            let style = self.optional_style(
                "graphic",
                None,
                String::new(),
                element("style:graphic-properties", &props, ""),
            );
            attr(&mut a, "draw:style-name", &style);
        }
        if let Some(f) = floating {
            attr(
                &mut a,
                "text:anchor-type",
                if f.horizontal_from == HorizontalFrom::Character
                    || f.vertical_from == VerticalFrom::Line
                {
                    "char"
                } else {
                    "paragraph"
                },
            );
            attr(&mut a, "svg:x", &emu_to_cm(f.x));
            attr(&mut a, "svg:y", &emu_to_cm(f.y));
        } else {
            attr(&mut a, "text:anchor-type", "as-char");
        }
        if let Some((width, height)) = size {
            attr(&mut a, "svg:width", &emu_to_cm(width.max(1)));
            attr(&mut a, "svg:height", &emu_to_cm(height.max(1)));
            if width <= 0 || height <= 0 {
                self.loss(Category::Images, loc)?;
            }
        }
        Ok(element("draw:frame", &a, child))
    }

    fn revision(
        &mut self,
        out: &mut String,
        content: &str,
        r: &Revision,
        loc: Location,
    ) -> Result<()> {
        self.rec.converted(Category::TrackedChanges, 1);
        self.change_id += 1;
        let id = format!("change{}", self.change_id);
        let kind = match r.kind {
            RevisionKind::Inserted => "text:insertion",
            RevisionKind::Deleted => "text:deletion",
        };
        let _ = write!(
            self.changes,
            "<text:changed-region xml:id=\"{id}\" text:id=\"{id}\"><{kind}><office:change-info>"
        );
        self.changes
            .push_str(&element("dc:creator", "", &escaped(&r.author)));
        // ODF requires a date on every change; Word may omit it.
        let date = match r.date.and_then(timestamp) {
            Some(date) => date,
            None => {
                self.loss(Category::TrackedChanges, loc)?;
                self.doc
                    .metadata
                    .modified
                    .map_or_else(|| String::from("1970-01-01T00:00:00"), |t| t.to_string())
            },
        };
        self.changes.push_str(&element("dc:date", "", &date));
        self.changes.push_str("</office:change-info>");
        match r.kind {
            RevisionKind::Inserted => {
                let _ = write!(
                    out,
                    "<text:change-start text:change-id=\"{id}\"/>{content}<text:change-end text:change-id=\"{id}\"/>"
                );
            },
            RevisionKind::Deleted => {
                let _ = write!(self.changes, "<text:p>{content}</text:p>");
                let _ = write!(out, "<text:change text:change-id=\"{id}\"/>");
            },
        }
        let _ = write!(self.changes, "</{kind}></text:changed-region>");
        Ok(())
    }

    fn note(
        &mut self,
        out: &mut String,
        kind: NoteKind,
        index: usize,
        story: Story,
        loc: Location,
    ) -> Result<()> {
        let (class, other, notes) = match kind {
            NoteKind::Footnote => ("footnote", Story::Footnote, &self.doc.footnotes),
            NoteKind::Endnote => ("endnote", Story::Endnote, &self.doc.endnotes),
        };
        let Some(note) = notes.get(index) else {
            return self
                .rec
                .dropped(Category::FootnotesEndnotes, loc, Reason::UnreadableSource);
        };
        if matches!(story, Story::Footnote | Story::Endnote | Story::Comment)
            || !self.notes.insert((other, index))
        {
            let _ = write!(
                out,
                "<text:note-ref text:note-class=\"{class}\" text:ref-name=\"{class}{index}\" text:reference-format=\"text\">{}</text:note-ref>",
                index + 1
            );
            return self.loss(Category::FootnotesEndnotes, loc);
        }
        let _ = write!(
            out,
            "<text:note text:id=\"{class}{index}\" text:note-class=\"{class}\"><text:note-citation>{}</text:note-citation><text:note-body>",
            index + 1
        );
        self.blocks(&note.blocks, other, out)?;
        out.push_str("</text:note-body></text:note>");
        Ok(())
    }

    fn annotation(
        &mut self,
        out: &mut String,
        index: usize,
        story: Story,
        loc: Location,
    ) -> Result<()> {
        let Some(c) = self.doc.comments.get(index) else {
            return self
                .rec
                .dropped(Category::Comments, loc, Reason::UnreadableSource);
        };
        if story == Story::Comment {
            return self.loss(Category::Comments, loc);
        }
        if !self.comments.insert(index) {
            return Ok(());
        }
        self.open_annotations.insert(index);
        let _ = write!(out, "<office:annotation office:name=\"comment{index}\">");
        out.push_str(&element("dc:creator", "", &escaped(&c.author)));
        if let Some(d) = c.date {
            if let Some(value) = timestamp(d) {
                out.push_str(&element("dc:date", "", &value));
            } else {
                self.loss(Category::Comments, loc)?;
            }
        }
        if !c.initials.is_empty() {
            out.push_str(&element("meta:creator-initials", "", &escaped(&c.initials)));
        }
        self.blocks(&c.blocks, Story::Comment, out)?;
        out.push_str("</office:annotation>");
        Ok(())
    }

    pub(super) fn check_references(&mut self) -> Result<()> {
        for (story, count) in [
            (Story::Footnote, self.doc.footnotes.len()),
            (Story::Endnote, self.doc.endnotes.len()),
        ] {
            for index in 0..count {
                if !self.notes.contains(&(story, index)) {
                    self.rec.dropped(
                        Category::FootnotesEndnotes,
                        Location::Note { story, index },
                        Reason::NotRepresentable,
                    )?;
                }
            }
        }
        for index in 0..self.doc.comments.len() {
            if !self.comments.contains(&index) {
                self.rec.dropped(
                    Category::Comments,
                    Location::Note {
                        story: Story::Comment,
                        index,
                    },
                    Reason::NotRepresentable,
                )?;
            }
        }
        if self.bookmarks.values().any(Option::is_some) {
            self.loss(Category::Bookmarks, Location::Document)?;
        }
        Ok(())
    }
}
