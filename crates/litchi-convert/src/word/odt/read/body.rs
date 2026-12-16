use super::*;

/// ODF collapses ordinary whitespace across spans. Explicit text:s, line
/// breaks and tabs have their own tokens and do not participate in collapsing.
#[derive(Default)]
pub(super) struct Line {
    pub(super) inlines: Vec<Inline>,
    pending: Option<RunProps>,
    visible: bool,
}

impl Line {
    fn flush(&mut self, budget: &mut Budget) -> Result<()> {
        if let Some(p) = self.pending.take() {
            budget.used -= retained::run_heap(&p);
            self.text(" ", &p, budget)?;
        }
        Ok(())
    }

    fn text(&mut self, s: &str, p: &RunProps, budget: &mut Budget) -> Result<()> {
        budget.text(&mut self.inlines, s, p)?;
        self.visible |= !s.is_empty();
        Ok(())
    }

    fn ordinary(&mut self, s: &str, p: &RunProps, budget: &mut Budget) -> Result<()> {
        let mut space_in_run = false;
        for part in s.split_inclusive([' ', '\t', '\r', '\n']) {
            let word = part.trim_end_matches([' ', '\t', '\r', '\n']);
            if !word.is_empty() {
                if self.pending.is_some() {
                    self.flush(budget)?;
                } else if space_in_run && self.visible {
                    self.text(" ", p, budget)?;
                }
                self.text(word, p, budget)?;
                space_in_run = false;
            }
            space_in_run |= word.len() != part.len();
        }
        // Only trailing whitespace can cross a run or element boundary.
        if space_in_run && self.visible && self.pending.is_none() {
            budget.charge(retained::run_heap(p))?;
            self.pending = Some(p.clone());
        }
        Ok(())
    }
}

// The Word writer flattens text boxes into runs. Bound the complete
// story on both sides, including when the following run is in a span.
fn separate_frames(items: &mut [Inline], budget: &mut Budget, separator: char) -> Result<()> {
    for index in 0..items.len() {
        let before = index > 0 && !matches!(items[index - 1], Inline::Break { .. });
        let after = index + 1 < items.len()
            && !matches!(
                items[index + 1],
                Inline::Break { .. } | Inline::TextBox { .. }
            );
        if let Inline::TextBox { text, .. } = &mut items[index]
            && !text.is_empty()
        {
            budget.reserve_text(text, usize::from(before) + usize::from(after))?;
            if before && !text.starts_with(['\n', '\r']) {
                text.insert(0, separator);
            }
            if after && !text.ends_with(['\n', '\r']) {
                text.push(separator);
            }
        }
    }
    Ok(())
}

impl<'a> Reader<'a, '_, '_> {
    pub(super) fn blocks(
        &mut self,
        n: Element<'a>,
        list: Option<ListPosition>,
    ) -> Result<Vec<Block>> {
        let mut blocks = Vec::new();
        let main = n.has_tag_name((OFFICENS, "text"));
        // Avoid growing and copying a large paragraph buffer when the body
        // has one block per content element. A list, section or other
        // container can expand to many blocks, so keep incremental growth
        // for those documents.
        if main
            && let Some(count) =
                n.children()
                    .filter(Element::is_element)
                    .try_fold(0, |count, child| match tag(child) {
                        (TEXTNS, "p" | "h") | (TABLENS, "table") | (DRAWNS, "frame") => {
                            Some(count + 1)
                        },
                        (OFFICENS, "forms")
                        | (TEXTNS, "sequence-decls" | "variable-decls" | "user-field-decls") => {
                            Some(count)
                        },
                        _ => None,
                    })
        {
            self.budget.reserve(&mut blocks, count)?;
        }
        self.block_children(n, list, &mut blocks, main)?;
        Ok(blocks)
    }

    pub(super) fn substory(&mut self, n: Element<'a>, story: Story) -> Result<Vec<Block>> {
        let note = matches!(story, Story::Footnote | Story::Endnote);
        let mut lists = layout::ListStory::default();
        if note {
            // Footnotes and endnotes share completed list identities, but
            // each has its own headings, headers and native instances.
            lists.history = std::mem::take(&mut self.lists.history);
            lists.first_instance = self.doc.numbering.instances.len();
        }
        let previous = (
            self.story,
            self.paragraph,
            std::mem::take(&mut self.active_changes),
            std::mem::replace(&mut self.lists, lists),
        );
        self.story = story;
        self.paragraph = 0;
        let blocks = self.blocks(n, None)?;
        let completed = std::mem::take(&mut self.lists);
        (self.story, self.paragraph, self.active_changes, self.lists) = previous;
        if note {
            self.lists.history = completed.history;
        }
        Ok(blocks)
    }

    fn block_children(
        &mut self,
        parent: Element<'a>,
        mut list: Option<ListPosition>,
        blocks: &mut Vec<Block>,
        main: bool,
    ) -> Result<()> {
        parent.consume();
        let parent_list = list;
        for n in parent.children().filter(Element::is_element) {
            match tag(n) {
                (TEXTNS, "p" | "h") => {
                    self.budget.reserve(blocks, 1)?;
                    let mut p = Paragraph::default();
                    let mut run = RunProps::default();
                    if let Some(name) = n.attribute((TEXTNS, "style-name")) {
                        if !self.styles.apply(
                            n,
                            "paragraph",
                            name,
                            &mut run,
                            &mut p.props,
                            self.rec,
                        )? {
                            self.loss(Category::Styles)?;
                        }
                        if main {
                            self.mark_section(n, name, blocks.len())?;
                        }
                    }
                    let mut heading_level = None;
                    if n.has_tag_name((TEXTNS, "h")) {
                        let level = n
                            .attribute((TEXTNS, "outline-level"))
                            .and_then(|v| v.parse::<u32>().ok())
                            .unwrap_or(1);
                        if !(1..=9).contains(&level) {
                            self.loss(Category::ParagraphFormatting)?;
                        }
                        p.props.outline_level = Some((level.clamp(1, 9) - 1) as u8);
                        // Writer has a tenth display level even though
                        // Word outline properties stop at the ninth.
                        heading_level = Some((level.clamp(1, 10) - 1) as u8);
                    }
                    let marker = if let Some(pos) = list.take() {
                        if parent.has_tag_name((TEXTNS, "list-header"))
                            || (n.has_tag_name((TEXTNS, "h"))
                                && matches!(
                                    n.attribute((TEXTNS, "is-list-header")),
                                    Some("true" | "1")
                                ))
                        {
                            Marker::None
                        } else {
                            let start = parent
                                .attribute((TEXTNS, "start-value"))
                                .and_then(|v| v.parse().ok());
                            self.advance_list(self.item_style(pos, parent), start)?
                        }
                    } else if let Some(level) = heading_level
                        && parent_list.is_none()
                        && !self.lists.header
                    {
                        self.heading_numbering(n, level)?
                    } else {
                        Marker::None
                    };
                    self.paragraph += 1;
                    let mut line = Line::default();
                    match marker {
                        Marker::Native(num) => p.props.numbering = Some(num),
                        Marker::Text(label) => {
                            p.props.numbering = None;
                            line.text(&label, &run, &mut self.budget)?;
                            if !label.ends_with(char::is_whitespace) {
                                line.text(" ", &run, &mut self.budget)?;
                            }
                        },
                        Marker::None => {},
                    }
                    self.inlines(n, &run, &mut line)?;
                    if self.story != Story::TextBox
                        && !(self.target == FileFormat::Doc && self.story == Story::Main)
                    {
                        let separator = self.frame_separator();
                        separate_frames(&mut line.inlines, &mut self.budget, separator)?;
                    }
                    // Writer includes one collapsed end space in line
                    // alignment. It has no corresponding run in our output.
                    if line.pending.is_some()
                        && p.props
                            .alignment
                            .or(self.doc.defaults.paragraph.alignment)
                            .is_some_and(|a| a != Alignment::Left)
                    {
                        self.rendering.defaults.trailing_space = true;
                    }
                    self.charge(retained::run_heap(&run) + retained::para_heap(&p.props))?;
                    p.mark = run;
                    p.inlines = line.inlines;
                    crate::word::revision::finish(
                        &mut p,
                        self.active_changes.last().map(|(_, r)| r),
                        &mut self.budget,
                        self.rec,
                    )?;
                    blocks.push(Block::Paragraph(p));
                },
                (TABLENS, "table") => {
                    let note_table = self.target == FileFormat::Docx
                        && matches!(self.story, Story::Footnote | Story::Endnote);
                    if note_table {
                        // Writer carries the preceding note marker onto the
                        // table boundary unless a plain paragraph ends it.
                        if let Some(Block::Paragraph(p)) = blocks.last()
                            && p.props.numbering.is_some_and(|num| num.instance.is_some())
                        {
                            self.budget.reserve(blocks, 1)?;
                            blocks.push(Block::Paragraph(Paragraph::default()));
                        }
                        // Keep the ODT counters but seed a new native list
                        // when continuing into or out of the table.
                        self.lists.first_instance = self.doc.numbering.instances.len();
                    }
                    self.budget.reserve(blocks, 1)?;
                    blocks.push(Block::Table(self.table(n)?));
                    if note_table {
                        self.lists.first_instance = self.doc.numbering.instances.len();
                    }
                },
                (TEXTNS, "list") => {
                    n.consume();
                    let numbering = self.list_instance(n, parent_list, list.take().is_some())?;
                    for item in n.children().filter(Element::is_element) {
                        let header = self.lists.header;
                        self.lists.header |= item.has_tag_name((TEXTNS, "list-header"));
                        self.block_children(item, Some(numbering), blocks, main)?;
                        self.lists.header = header;
                    }
                    self.finish_list(numbering);
                },
                (TEXTNS, "numbered-paragraph") => {
                    let numbering = self.list_instance(n, None, false)?;
                    self.block_children(n, Some(numbering), blocks, main)?;
                    self.finish_list(numbering);
                },
                (TEXTNS, "section") if main => {
                    n.consume();
                    self.region(blocks.len(), Some(n))?;
                    self.block_children(n, list, blocks, main)?;
                    self.region(
                        blocks.len(),
                        parent
                            .ancestors()
                            .find(|a| a.has_tag_name((TEXTNS, "section"))),
                    )?;
                },
                (
                    TEXTNS,
                    "section" | "list-item" | "list-header" | "index-body" | "index-title",
                ) => self.block_children(n, list, blocks, main)?,
                (TEXTNS, "tracked-changes") => {
                    n.consume();
                    self.doc.settings.track_revisions =
                        n.attribute((TEXTNS, "track-changes")) != Some("false")
                },
                (TEXTNS, "sequence-decls" | "user-field-decls" | "variable-decls") => {
                    self.loss(Category::Fields)?
                },
                (OFFICENS, "change-info")
                | (DCNS, "creator" | "date")
                | (METANS, "creator-initials") => {},
                (DRAWNS, "frame") => {
                    let mut line = Line::default();
                    self.budget.reserve(blocks, 1)?;
                    self.frame(n, &RunProps::default(), &mut line)?;
                    blocks.push(Block::Paragraph(Paragraph {
                        inlines: line.inlines,
                        ..Default::default()
                    }));
                },
                (
                    TEXTNS,
                    "table-of-content" | "alphabetical-index" | "bibliography"
                    | "illustration-index" | "user-index" | "table-index",
                ) => {
                    self.rec.degraded(
                        Category::Fields,
                        self.location(),
                        Reason::CachedValueOnly,
                    )?;
                    if let Some(index) = child(n, TEXTNS, "index-body") {
                        self.block_children(index, None, blocks, main)?;
                    }
                },
                (ns, _)
                    if matches!(ns, FORMNS | XFORMSNS) || n.has_tag_name((OFFICENS, "forms")) =>
                {
                    self.loss(Category::Controls)?
                },
                (TEXTNS, "change-start" | "change-end" | "change") => {
                    let mut line = Line::default();
                    self.change(n, &RunProps::default(), &mut line)?;
                    if !line.inlines.is_empty() {
                        self.budget.reserve(blocks, 1)?;
                        blocks.push(Block::Paragraph(Paragraph {
                            inlines: line.inlines,
                            ..Default::default()
                        }));
                    }
                },
                _ => {
                    self.loss(if n.tag_name().namespace() == Some(DRAWNS) {
                        Category::Shapes
                    } else {
                        Category::Other
                    })?;
                    self.block_children(n, list, blocks, main)?;
                },
            }
        }
        Ok(())
    }

    fn inlines(&mut self, parent: Element<'a>, base: &RunProps, line: &mut Line) -> Result<()> {
        parent.consume();
        for n in parent.children() {
            let mut props = base.clone();
            // A nested span inherits styling, but its revision may have
            // ended since entry into the span.
            props.revision = self
                .active_changes
                .last()
                .map(|(_, revision)| revision.clone());
            if n.is_text() {
                let s = n.text().unwrap_or("");
                line.ordinary(s, &props, &mut self.budget)?;
                continue;
            }
            if !n.is_element() {
                continue;
            }
            match tag(n) {
                (TEXTNS, "span") => {
                    if let Some(name) = n.attribute((TEXTNS, "style-name"))
                        && !self.styles.apply(
                            n,
                            "text",
                            name,
                            &mut props,
                            &mut ParaProps::default(),
                            self.rec,
                        )?
                    {
                        self.loss(Category::Styles)?;
                    }
                    self.inlines(n, &props, line)?;
                },
                (TEXTNS, "s") => {
                    let count = n
                        .attribute((TEXTNS, "c"))
                        .unwrap_or("1")
                        .parse()
                        .map_err(|_| invalid("invalid text:s count"))?;
                    // A few bytes of source can ask for millions of spaces, so
                    // the whole document shares one text budget for them.
                    n.consume();
                    self.spaces = self.spaces.saturating_add(count);
                    SemanticLimits::DEFAULT
                        .check_usize(SemanticLimitKind::TextBytes, self.spaces)
                        .map_err(read_error)?;
                    line.flush(&mut self.budget)?;
                    self.budget.spaces(&mut line.inlines, count, &props)?;
                    line.visible |= count != 0;
                },
                (TEXTNS, "tab" | "line-break") => {
                    n.consume();
                    line.flush(&mut self.budget)?;
                    line.visible = true;
                    self.budget.push_inline(
                        &mut line.inlines,
                        if n.has_tag_name((TEXTNS, "tab")) {
                            Inline::Tab(props)
                        } else {
                            Inline::Break {
                                kind: BreakKind::Line,
                                props,
                            }
                        },
                    )?;
                },
                (TEXTNS, "soft-page-break") => {}, // A cached pagination hint, not a manual break.
                (
                    TEXTNS,
                    "bookmark"
                    | "bookmark-start"
                    | "reference-mark"
                    | "reference-mark-start"
                    | "bookmark-end"
                    | "reference-mark-end",
                ) => {
                    n.consume();
                    let name = n.attribute((TEXTNS, "name")).unwrap_or("");
                    if n.tag_name().name().ends_with("-end") {
                        if let Some(id) = self.bookmark_ids.remove(name) {
                            self.budget
                                .push_inline(&mut line.inlines, Inline::BookmarkEnd { id })?;
                        } else {
                            self.loss(Category::Bookmarks)?;
                        }
                    } else {
                        if line.pending.is_some() {
                            line.flush(&mut self.budget)?;
                            // A zero-width range marker does not start a
                            // fresh sequence of ordinary whitespace.
                            line.visible = false;
                        }
                        let id = self.next_bookmark;
                        self.next_bookmark += 1;
                        self.budget.push_inline(
                            &mut line.inlines,
                            Inline::BookmarkStart {
                                id,
                                name: name.to_owned(),
                            },
                        )?;
                        if n.tag_name().name().ends_with("-start") {
                            self.budget.insert(&mut self.bookmark_ids, name, id)?;
                        } else {
                            self.budget
                                .push_inline(&mut line.inlines, Inline::BookmarkEnd { id })?;
                        }
                    }
                },
                (OFFICENS, "annotation") => {
                    line.flush(&mut self.budget)?;
                    self.comment(n, &props, line)?;
                },
                (OFFICENS, "annotation-end") => {
                    n.consume();
                    if let Some(idx) = n
                        .attribute((OFFICENS, "name"))
                        .and_then(|v| self.comments.remove(v))
                    {
                        self.budget
                            .push_inline(&mut line.inlines, Inline::CommentEnd { index: idx })?;
                        self.budget.push_inline(
                            &mut line.inlines,
                            Inline::CommentReference { index: idx, props },
                        )?;
                    } else {
                        self.loss(Category::Comments)?;
                    }
                },
                (TEXTNS, "note") => self.note(n, &props, line)?,
                (TEXTNS, "change-start" | "change-end" | "change") => {
                    self.change(n, &props, line)?
                },
                (DRAWNS, "frame") => {
                    line.flush(&mut self.budget)?;
                    self.frame(n, &props, line)?;
                    line.visible = true;
                },
                (DRAWNS, "control") => self.loss(Category::Controls)?,
                (MATHNS, "math") => {
                    line.flush(&mut self.budget)?;
                    self.equation(n, &props, line)?;
                    line.visible = true;
                },
                (TEXTNS, "ruby") => {
                    self.loss(Category::CharacterFormatting)?;
                    if let Some(base) = child(n, TEXTNS, "ruby-base") {
                        self.inlines(base, &props, line)?;
                    }
                },
                (TEXTNS, name) => {
                    // DATE updates on open. Keep a fixed date's existing
                    // result, including any styled runs, ahead of formatting.
                    if name == "date"
                        && matches!(n.attribute((TEXTNS, "fixed")), Some("true" | "1"))
                    {
                        n.consume();
                        self.rec.degraded(
                            Category::Fields,
                            self.location(),
                            Reason::FlattenedToText,
                        )?;
                        if n.has_children() {
                            self.inlines(n, &props, line)?;
                        } else if let Some(style) = n.attribute((STYLENS, "data-style-name"))
                            && let Some(raw) = n.attribute((TEXTNS, "date-value"))
                            && let Some(value) = self.value_styles.date(style, raw)
                        {
                            line.flush(&mut self.budget)?;
                            line.text(&value, &props, &mut self.budget)?;
                        }
                        continue;
                    }
                    let quoted =
                        |s: &str| format!("\"{}\"", s.replace('\\', "\\\\").replace('"', "\\\""));
                    let code = match name {
                        "a" => {
                            if let Some(name) = n.attribute((TEXTNS, "style-name"))
                                && !self.styles.apply(
                                    n,
                                    "text",
                                    name,
                                    &mut props,
                                    &mut ParaProps::default(),
                                    self.rec,
                                )?
                            {
                                self.loss(Category::Styles)?;
                            }
                            n.attribute((XLINKNS, "href"))
                                .map(|url| match url.strip_prefix('#') {
                                    Some(anchor) => format!("HYPERLINK \\l {}", quoted(anchor)),
                                    None => format!("HYPERLINK {}", quoted(url)),
                                })
                        },
                        "bookmark-ref" | "reference-ref" => {
                            n.attribute((TEXTNS, "ref-name")).and_then(|v| {
                                let (field, switch) = match n
                                    .attribute((TEXTNS, "reference-format"))
                                    .unwrap_or("page")
                                {
                                    "page" => ("PAGEREF", ""),
                                    "text" => ("REF", ""),
                                    "direction" => ("REF", r" \p"),
                                    "number" => ("REF", r" \r"),
                                    "number-no-superior" => ("REF", r" \n"),
                                    "number-all-superior" => ("REF", r" \w"),
                                    _ => return None,
                                };
                                Some(format!("{field} {}{switch}", quoted(v)))
                            })
                        },
                        "sequence" => n
                            .attribute((TEXTNS, "name"))
                            .map(|v| format!("SEQ {}", quoted(v))),
                        "page-number" => Some("PAGE".into()),
                        "page-count" => Some("NUMPAGES".into()),
                        "date" => Some("DATE".into()),
                        "time" => Some("TIME".into()),
                        "author-name" => Some("USERNAME".into()),
                        "initial-creator" => Some("AUTHOR".into()),
                        "creator" => Some("LASTSAVEDBY".into()),
                        "title" => Some("TITLE".into()),
                        "subject" => Some("SUBJECT".into()),
                        "chapter" => Some("STYLEREF 1".into()),
                        _ => None,
                    };
                    if let Some(code) = code {
                        line.flush(&mut self.budget)?;
                        for item in [
                            Inline::FieldBegin(props.clone()),
                            Inline::FieldCode {
                                code,
                                props: props.clone(),
                            },
                            Inline::FieldSeparator(props.clone()),
                        ] {
                            self.budget.push_inline(&mut line.inlines, item)?;
                        }
                        self.inlines(n, &props, line)?;
                        self.budget
                            .push_inline(&mut line.inlines, Inline::FieldEnd(props))?;
                    } else {
                        self.rec.degraded(
                            Category::Fields,
                            self.location(),
                            Reason::CachedValueOnly,
                        )?;
                        self.inlines(n, &props, line)?;
                    }
                },
                _ => {
                    self.loss(if tag(n).0 == DRAWNS {
                        Category::Shapes
                    } else {
                        Category::Other
                    })?;
                    if tag(n).0 != OFFICENS && tag(n).0 != METANS {
                        self.inlines(n, &props, line)?;
                    }
                },
            }
        }
        Ok(())
    }

    fn note(&mut self, n: Element<'a>, props: &RunProps, line: &mut Line) -> Result<()> {
        n.consume();
        let Some(body) = child(n, TEXTNS, "note-body") else {
            return self.loss(Category::FootnotesEndnotes);
        };
        if !matches!(self.story, Story::Main | Story::Footnote | Story::Endnote) {
            self.rec.degraded(
                Category::FootnotesEndnotes,
                self.location(),
                Reason::FlattenedToText,
            )?;
            let blocks = self.substory(body, self.story)?;
            let text =
                crate::word::compose_blocks_content(&blocks, false, crate::word::Form::Written);
            line.flush(&mut self.budget)?;
            line.text(
                &text.trim_end_matches('\r').replace('\r', " "),
                props,
                &mut self.budget,
            )?;
            return Ok(());
        }
        let (kind, story, notes) = if n.attribute((TEXTNS, "note-class")) == Some("endnote") {
            (NoteKind::Endnote, Story::Endnote, &mut self.doc.endnotes)
        } else {
            (NoteKind::Footnote, Story::Footnote, &mut self.doc.footnotes)
        };
        let index = notes.len();
        // An unlabelled numeric citation is the generated marker, recreated
        // from the note ordinal by the Word writer.
        if let Some(citation) = n
            .children()
            .find(|c| c.has_tag_name((TEXTNS, "note-citation")))
            && citation.raw.attribute((TEXTNS, "label")).is_none()
            && citation
                .raw
                .text()
                .is_some_and(|s| s == (index + 1).to_string())
        {
            citation.text();
        }
        self.budget.reserve(notes, 1)?;
        notes.push(Note { blocks: Vec::new() });
        let previous = std::mem::take(&mut self.nested_note_refs);
        let mut blocks = self.substory(body, story)?;
        let nested = std::mem::replace(&mut self.nested_note_refs, previous);
        if let Some(Block::Paragraph(p)) = blocks.first_mut() {
            if matches!(p.inlines.first(), Some(Inline::FieldBegin(_))) {
                // A numeric field directly after the citation can be read
                // as another digit of the note number.
                self.budget.reserve(&mut p.inlines, 1)?;
                self.charge(1)?;
                p.inlines.insert(
                    0,
                    Inline::Text {
                        text: " ".to_owned(),
                        props: RunProps::default(),
                    },
                );
                self.loss(Category::FootnotesEndnotes)?;
            }
            self.budget.reserve(&mut p.inlines, 1)?;
            self.charge(retained::run_heap(props))?;
            p.inlines.insert(
                0,
                Inline::NoteMark {
                    kind,
                    props: RunProps::default(),
                },
            );
        }
        match kind {
            NoteKind::Footnote => self.doc.footnotes[index].blocks = blocks,
            NoteKind::Endnote => self.doc.endnotes[index].blocks = blocks,
        }
        let anchor = Inline::NoteReference {
            kind,
            index,
            props: props.clone(),
        };
        if self.story == Story::Main {
            line.flush(&mut self.budget)?;
            self.budget.push_inline(&mut line.inlines, anchor)?;
            self.budget.reserve(&mut line.inlines, nested.len())?;
            line.inlines.extend(nested);
            line.visible = true;
        } else {
            // Word cannot anchor a note inside another note. Keep both ranges
            // in the main story, in source order, beside the outer reference.
            self.rec.degraded(
                Category::FootnotesEndnotes,
                self.location(),
                Reason::NotRepresentable,
            )?;
            self.budget
                .push_inline(&mut self.nested_note_refs, anchor)?;
            self.budget
                .reserve(&mut self.nested_note_refs, nested.len())?;
            self.nested_note_refs.extend(nested);
        }
        Ok(())
    }

    fn comment(&mut self, n: Element<'a>, props: &RunProps, line: &mut Line) -> Result<()> {
        let index = self.doc.comments.len();
        self.charge(value(n, DCNS, "creator").len() + value(n, METANS, "creator-initials").len())?;
        self.budget.reserve(&mut self.doc.comments, 1)?;
        let date = self.review_date(value(n, DCNS, "date"), Category::Comments)?;
        self.doc.comments.push(Comment {
            author: value(n, DCNS, "creator").into(),
            initials: value(n, METANS, "creator-initials").into(),
            date,
            blocks: Vec::new(),
        });
        self.doc.comments[index].blocks = self.substory(n, Story::Comment)?;
        if let Some(name) = n
            .attribute((OFFICENS, "name"))
            .filter(|v| self.ends.contains_key(v))
        {
            self.budget.insert(&mut self.comments, name, index)?;
            self.budget
                .push_inline(&mut line.inlines, Inline::CommentStart { index })?;
        } else {
            self.budget.push_inline(
                &mut line.inlines,
                Inline::CommentReference {
                    index,
                    props: props.clone(),
                },
            )?;
        }
        Ok(())
    }

    fn change(&mut self, n: Element<'a>, props: &RunProps, line: &mut Line) -> Result<()> {
        n.consume();
        let id = n.attribute((TEXTNS, "change-id")).unwrap_or("");
        if n.has_tag_name((TEXTNS, "change-end")) {
            if let Some(i) = self
                .active_changes
                .iter()
                .rposition(|(name, _)| *name == id)
            {
                self.active_changes.remove(i);
            } else {
                self.loss(Category::TrackedChanges)?;
            }
            return Ok(());
        }
        let Some(change) = self.changes.get(id).copied() else {
            return self.loss(Category::TrackedChanges);
        };
        change.consume();
        let kind = match tag(change) {
            (TEXTNS, "insertion") => RevisionKind::Inserted,
            (TEXTNS, "deletion") => RevisionKind::Deleted,
            _ => return self.loss(Category::TrackedChanges),
        };
        let info = child(change, OFFICENS, "change-info");
        if info.is_some_and(|n| {
            n.children()
                .any(|c| c.is_element() && !matches!(tag(c), (DCNS, "creator" | "date")))
        }) {
            self.loss(Category::TrackedChanges)?;
        }
        let revision = Revision {
            kind,
            author: info.map_or("", |n| value(n, DCNS, "creator")).to_owned(),
            date: self.review_date(
                info.map_or("", |n| value(n, DCNS, "date")),
                Category::TrackedChanges,
            )?,
        };
        if self
            .active_changes
            .iter()
            .any(|(existing, _)| *existing == id)
            || self.active_changes.len() >= 64
        {
            return self.loss(Category::TrackedChanges);
        }
        self.budget.reserve(&mut self.active_changes, 1)?;
        self.charge(revision.author.capacity())?;
        self.active_changes.push((id, revision));
        if n.has_tag_name((TEXTNS, "change")) {
            if kind == RevisionKind::Deleted {
                if self.expanding_changes.len() >= 32
                    || self
                        .budget
                        .insert(&mut self.expanding_changes, id, ())?
                        .is_some()
                {
                    self.active_changes.pop();
                    return self.loss(Category::TrackedChanges);
                }
                // Word's inline deletion can preserve paragraph runs. Other
                // block structure needs a separate revision representation.
                if change
                    .children()
                    .filter(Element::is_element)
                    .any(|n| !matches!(tag(n), (TEXTNS, "p") | (OFFICENS, "change-info")))
                {
                    self.loss(Category::TrackedChanges)?;
                }
                for (i, p) in change
                    .children()
                    .filter(|c| c.has_tag_name((TEXTNS, "p")))
                    .enumerate()
                {
                    if i > 0 {
                        self.loss(Category::TrackedChanges)?;
                        self.budget.push_inline(
                            &mut line.inlines,
                            Inline::Break {
                                kind: BreakKind::Line,
                                props: RunProps {
                                    revision: self.active_changes.last().map(|(_, r)| r.clone()),
                                    ..props.clone()
                                },
                            },
                        )?;
                    }
                    self.inlines(p, props, line)?;
                }
            }
            self.expanding_changes.remove(id);
            self.active_changes.pop();
        }
        Ok(())
    }
    fn review_date(&mut self, s: &str, category: Category) -> Result<Option<CommentDate>> {
        if s.is_empty() {
            return Ok(None);
        }
        let Ok(stamp) = litchi_core::metadata::Timestamp::parse(s) else {
            self.loss(category)?;
            return Ok(None);
        };
        let normalized = stamp.to_string();
        let date = date_components(&normalized);
        if date.is_none() || stamp.unzoned().is_some() {
            self.loss(category)?;
        }
        let time = stamp.naive().and_utc();
        if time.timestamp().rem_euclid(60) != 0 || time.timestamp_subsec_nanos() != 0 {
            self.rec
                .degraded(category, self.location(), Reason::Rounded)?;
        }
        Ok(date)
    }
}

fn value<'a>(n: Element<'a>, ns: &str, local: &str) -> &'a str {
    child(n, ns, local).and_then(|v| v.text()).unwrap_or("")
}

fn date_components(s: &str) -> Option<CommentDate> {
    if s.get(4..5) != Some("-") {
        return None;
    }
    Some(CommentDate {
        year: s.get(..4)?.parse().ok()?,
        month: s.get(5..7)?.parse().ok()?,
        day: s.get(8..10)?.parse().ok()?,
        hour: s.get(11..13)?.parse().ok()?,
        minute: s.get(14..16)?.parse().ok()?,
    })
}
