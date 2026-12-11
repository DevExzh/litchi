use super::*;

/// ODF collapses ordinary whitespace across spans. Explicit text:s, line
/// breaks and tabs have their own tokens and do not participate in collapsing.
#[derive(Default)]
pub(super) struct Line {
    pub(super) inlines: Vec<Inline>,
    pending: bool,
    visible: bool,
}

impl Line {
    fn flush(&mut self, p: &RunProps) {
        if std::mem::take(&mut self.pending) && self.visible {
            self.text(" ", p);
        }
    }

    fn text(&mut self, s: &str, p: &RunProps) {
        if s.is_empty() {
            return;
        }
        if let Some(Inline::Text { text, props }) = self.inlines.last_mut()
            && props == p
        {
            text.push_str(s);
        } else {
            self.inlines.push(Inline::Text {
                text: s.to_owned(),
                props: p.clone(),
            });
        }
        self.visible = true;
    }

    fn ordinary(&mut self, s: &str, p: &RunProps) {
        for part in s.split_inclusive([' ', '\t', '\r', '\n']) {
            let word = part.trim_end_matches([' ', '\t', '\r', '\n']);
            if !word.is_empty() {
                self.flush(p);
                self.text(word, p);
            }
            self.pending |= word.len() != part.len();
        }
    }
}

impl<'a> Reader<'a, '_, '_> {
    pub(super) fn blocks(
        &mut self,
        n: Element<'a>,
        list: Option<NumberingRef>,
    ) -> Result<Vec<Block>> {
        let mut blocks = Vec::new();
        self.block_children(n, list, &mut blocks, n.has_tag_name((OFFICENS, "text")))?;
        Ok(blocks)
    }

    pub(super) fn substory(&mut self, n: Element<'a>, story: Story) -> Result<Vec<Block>> {
        let previous = (
            self.story,
            self.paragraph,
            std::mem::take(&mut self.active_changes),
        );
        self.story = story;
        self.paragraph = 0;
        let blocks = self.blocks(n, None)?;
        (self.story, self.paragraph, self.active_changes) = previous;
        Ok(blocks)
    }

    fn block_children(
        &mut self,
        parent: Element<'a>,
        mut list: Option<NumberingRef>,
        blocks: &mut Vec<Block>,
        main: bool,
    ) -> Result<()> {
        let parent_list = list;
        for n in parent.children().filter(Node::is_element) {
            match tag(n) {
                (TEXTNS, "p" | "h") => {
                    self.charge(size_of::<Block>())?;
                    let mut p = Paragraph::default();
                    let mut run = RunProps::default();
                    if let Some(name) = n.attribute((TEXTNS, "style-name")) {
                        if !self
                            .styles
                            .apply(n, "paragraph", name, &mut run, &mut p.props)
                        {
                            self.loss(Category::Styles)?;
                        }
                        if main {
                            self.mark_section(n, name, blocks.len());
                        }
                    }
                    if n.has_tag_name((TEXTNS, "h")) {
                        let level = n
                            .attribute((TEXTNS, "outline-level"))
                            .and_then(|v| v.parse::<u32>().ok())
                            .unwrap_or(1);
                        if !(1..=9).contains(&level) {
                            self.loss(Category::ParagraphFormatting)?;
                        }
                        p.props.outline_level = Some((level.clamp(1, 9) - 1) as u8);
                    }
                    p.props.numbering = list.take().or(p.props.numbering);
                    self.paragraph += 1;
                    let mut line = Line::default();
                    self.inlines(n, &run, &mut line)?;
                    p.mark = run;
                    p.inlines = line.inlines;
                    blocks.push(Block::Paragraph(p));
                },
                (TABLENS, "table") => {
                    self.charge(size_of::<Block>())?;
                    blocks.push(Block::Table(self.table(n)?));
                },
                (TEXTNS, "list") => {
                    let mut numbering = self.list_instance(n, parent_list)?;
                    for item in n.children().filter(Node::is_element) {
                        if let Some(start) = item.attribute((TEXTNS, "start-value")) {
                            if let (Some(i), Ok(start)) = (numbering.instance, start.parse::<u32>())
                            {
                                let definition = self.doc.numbering.instances[i].definition;
                                let id = self.doc.numbering.instances.len();
                                self.doc.numbering.instances.push(ListInstance {
                                    definition,
                                    start_overrides: vec![(numbering.level, start)],
                                });
                                self.last_list.insert(definition, id);
                                if let Some(name) = n.attribute((XMLNS, "id")) {
                                    self.list_ids.insert(name, id);
                                }
                                numbering.instance = Some(id);
                            } else {
                                self.loss(Category::Numbering)?;
                            }
                        }
                        let num = if item.has_tag_name((TEXTNS, "list-header")) {
                            None
                        } else {
                            Some(numbering)
                        };
                        self.block_children(item, num, blocks, main)?;
                    }
                },
                (TEXTNS, "section") if main => {
                    self.region(blocks.len(), Some(n));
                    self.block_children(n, list, blocks, main)?;
                    self.region(
                        blocks.len(),
                        parent
                            .ancestors()
                            .find(|a| a.has_tag_name((TEXTNS, "section"))),
                    );
                },
                (
                    TEXTNS,
                    "section" | "list-item" | "list-header" | "index-body" | "index-title",
                ) => self.block_children(n, list, blocks, main)?,
                (TEXTNS, "tracked-changes") => {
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
        for n in parent.children() {
            let mut props = base.clone();
            if let Some((_, revision)) = self.active_changes.last() {
                props.revision = Some(revision.clone());
            }
            if n.is_text() {
                let s = n.text().unwrap_or("");
                self.charge(s.len().saturating_add(size_of::<Inline>()))?;
                line.ordinary(s, &props);
                continue;
            }
            if !n.is_element() {
                continue;
            }
            self.charge(size_of::<Inline>())?;
            match tag(n) {
                (TEXTNS, "span") => {
                    if let Some(name) = n.attribute((TEXTNS, "style-name"))
                        && !self.styles.apply(
                            n,
                            "text",
                            name,
                            &mut props,
                            &mut ParaProps::default(),
                        )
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
                    self.charge(count)?;
                    // A few bytes of source can ask for millions of spaces, so
                    // the whole document shares one text budget for them.
                    self.spaces = self.spaces.saturating_add(count);
                    SemanticLimits::DEFAULT
                        .check_usize(SemanticLimitKind::TextBytes, self.spaces)
                        .map_err(read_error)?;
                    line.flush(&props);
                    line.text(&" ".repeat(count), &props);
                },
                (TEXTNS, "tab" | "line-break") => {
                    line.flush(&props);
                    line.visible = true;
                    line.inlines.push(if n.has_tag_name((TEXTNS, "tab")) {
                        Inline::Tab(props)
                    } else {
                        Inline::Break {
                            kind: BreakKind::Line,
                            props,
                        }
                    });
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
                    let name = n.attribute((TEXTNS, "name")).unwrap_or("");
                    if n.tag_name().name().ends_with("-end") {
                        if let Some(id) = self.bookmark_ids.remove(name) {
                            line.inlines.push(Inline::BookmarkEnd { id });
                        } else {
                            self.loss(Category::Bookmarks)?;
                        }
                    } else {
                        line.flush(&props);
                        let id = self.next_bookmark;
                        self.next_bookmark += 1;
                        line.inlines.push(Inline::BookmarkStart {
                            id,
                            name: name.to_owned(),
                        });
                        if n.tag_name().name().ends_with("-start") {
                            self.bookmark_ids.insert(name.to_owned(), id);
                        } else {
                            line.inlines.push(Inline::BookmarkEnd { id });
                        }
                    }
                },
                (OFFICENS, "annotation") => {
                    line.flush(&props);
                    self.comment(n, &props, line)?;
                },
                (OFFICENS, "annotation-end") => {
                    if let Some(idx) = n
                        .attribute((OFFICENS, "name"))
                        .and_then(|v| self.comments.remove(v))
                    {
                        line.inlines.push(Inline::CommentEnd { index: idx });
                        line.inlines
                            .push(Inline::CommentReference { index: idx, props });
                    } else {
                        self.loss(Category::Comments)?;
                    }
                },
                (TEXTNS, "note") => self.note(n, &props, line)?,
                (TEXTNS, "change-start" | "change-end" | "change") => {
                    self.change(n, &props, line)?
                },
                (DRAWNS, "frame") => {
                    line.flush(&props);
                    self.frame(n, &props, line)?;
                    line.visible = true;
                },
                (DRAWNS, "control") => self.loss(Category::Controls)?,
                (MATHNS, "math") => {
                    line.flush(&props);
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
                    let quoted =
                        |s: &str| format!("\"{}\"", s.replace('\\', "\\\\").replace('"', "\\\""));
                    let code = match name {
                        "a" => {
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
                        "author-name" | "creator" => Some("AUTHOR".into()),
                        "title" => Some("TITLE".into()),
                        "subject" => Some("SUBJECT".into()),
                        "chapter" => Some("STYLEREF 1".into()),
                        _ => None,
                    };
                    if let Some(code) = code {
                        line.flush(&props);
                        line.inlines.extend([
                            Inline::FieldBegin(props.clone()),
                            Inline::FieldCode {
                                code,
                                props: props.clone(),
                            },
                            Inline::FieldSeparator(props.clone()),
                        ]);
                        self.inlines(n, &props, line)?;
                        line.inlines.push(Inline::FieldEnd(props));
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
            line.flush(props);
            line.text(&text.trim_end_matches('\r').replace('\r', " "), props);
            return Ok(());
        }
        let (kind, story, notes) = if n.attribute((TEXTNS, "note-class")) == Some("endnote") {
            (NoteKind::Endnote, Story::Endnote, &mut self.doc.endnotes)
        } else {
            (NoteKind::Footnote, Story::Footnote, &mut self.doc.footnotes)
        };
        let index = notes.len();
        notes.push(Note { blocks: Vec::new() });
        let previous = std::mem::take(&mut self.nested_note_refs);
        let mut blocks = self.substory(body, story)?;
        let nested = std::mem::replace(&mut self.nested_note_refs, previous);
        if let Some(Block::Paragraph(p)) = blocks.first_mut() {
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
            line.flush(props);
            line.inlines.push(anchor);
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
            self.nested_note_refs.push(anchor);
            self.nested_note_refs.extend(nested);
        }
        Ok(())
    }

    fn comment(&mut self, n: Element<'a>, props: &RunProps, line: &mut Line) -> Result<()> {
        let index = self.doc.comments.len();
        self.doc.comments.push(Comment {
            author: value(n, DCNS, "creator").into(),
            initials: value(n, METANS, "creator-initials").into(),
            date: date(value(n, DCNS, "date")),
            blocks: Vec::new(),
        });
        self.doc.comments[index].blocks = self.substory(n, Story::Comment)?;
        if let Some(name) = n
            .attribute((OFFICENS, "name"))
            .filter(|v| self.ends.contains(v))
        {
            self.comments.insert(name, index);
            line.inlines.push(Inline::CommentStart { index });
        } else {
            line.inlines.push(Inline::CommentReference {
                index,
                props: props.clone(),
            });
        }
        Ok(())
    }

    fn change(&mut self, n: Element<'a>, props: &RunProps, line: &mut Line) -> Result<()> {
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
        let kind = match tag(change) {
            (TEXTNS, "insertion") => RevisionKind::Inserted,
            (TEXTNS, "deletion") => RevisionKind::Deleted,
            _ => return self.loss(Category::TrackedChanges),
        };
        let info = child(change, OFFICENS, "change-info");
        let revision = Revision {
            kind,
            author: info.map_or("", |n| value(n, DCNS, "creator")).to_owned(),
            date: info.and_then(|n| date(value(n, DCNS, "date"))),
        };
        if self
            .active_changes
            .iter()
            .any(|(existing, _)| *existing == id)
            || self.active_changes.len() >= 64
        {
            return self.loss(Category::TrackedChanges);
        }
        self.active_changes.push((id, revision));
        if n.has_tag_name((TEXTNS, "change")) {
            if kind == RevisionKind::Deleted {
                if self.expanding_changes.len() >= 32 || !self.expanding_changes.insert(id) {
                    self.active_changes.pop();
                    return self.loss(Category::TrackedChanges);
                }
                for (i, p) in change
                    .children()
                    .filter(|c| c.has_tag_name((TEXTNS, "p")))
                    .enumerate()
                {
                    if i > 0 {
                        self.loss(Category::TrackedChanges)?;
                        line.inlines.push(Inline::Break {
                            kind: BreakKind::Line,
                            props: props.clone(),
                        });
                    }
                    self.inlines(p, props, line)?;
                }
            }
            self.expanding_changes.remove(id);
            self.active_changes.pop();
        }
        Ok(())
    }
}

fn value<'a>(n: Element<'a>, ns: &str, local: &str) -> &'a str {
    child(n, ns, local).and_then(|v| v.text()).unwrap_or("")
}

fn date(s: &str) -> Option<CommentDate> {
    Some(CommentDate {
        year: s.get(..4)?.parse().ok()?,
        month: s.get(5..7)?.parse().ok()?,
        day: s.get(8..10)?.parse().ok()?,
        hour: s.get(11..13).and_then(|v| v.parse().ok()).unwrap_or(0),
        minute: s.get(14..16).and_then(|v| v.parse().ok()).unwrap_or(0),
    })
}
