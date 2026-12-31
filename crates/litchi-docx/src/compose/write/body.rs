//! Model stories as WordprocessingML block content.

use super::props::{self, Context};
use super::xml::Xml;
use super::{Rels, Writer};
use crate::Result;
use crate::compose::model::{
    Block, BreakKind, Floating, HorizontalFrom, Inline, NoteKind, Paragraph, Picture, RevisionKind,
    RunProps, Table, VerticalFrom, Wrap,
};
use crate::compose::notice::{Place, StoryKind};

/// Writes the blocks of one story part.
pub(super) struct StoryWriter<'w, 'm, 'r> {
    pub(super) writer: &'w mut Writer<'m, 'r>,
    pub(super) rels: &'w mut Rels,
    pub(super) story: StoryKind,
    pub(super) paragraphs: usize,
}

impl StoryWriter<'_, '_, '_> {
    fn location(&self) -> Place {
        Place::Paragraph {
            story: self.story,
            index: self.paragraphs,
        }
    }

    fn context(&mut self) -> Context<'_> {
        let location = self.location();
        Context {
            styles: &self.writer.model.styles,
            recorder: &mut *self.writer.recorder,
            location,
        }
    }

    /// Writes `blocks`; `section_after` gives the section properties to
    /// attach after the block at each index.
    pub(super) fn blocks(
        &mut self,
        xml: &mut Xml,
        blocks: &[Block],
        section_after: &dyn Fn(usize) -> Option<String>,
    ) -> Result<()> {
        for (index, block) in blocks.iter().enumerate() {
            let section = section_after(index);
            match block {
                Block::Paragraph(paragraph) => {
                    self.paragraph(xml, paragraph, section.as_deref())?;
                },
                Block::Table(table) => {
                    self.table(xml, table)?;
                    if let Some(section) = section {
                        self.paragraph(xml, &Paragraph::default(), Some(&section))?;
                    }
                },
            }
        }
        Ok(())
    }

    /// Writes a story's blocks, guaranteeing it ends in a paragraph.
    pub(super) fn story(&mut self, xml: &mut Xml, blocks: &[Block]) -> Result<()> {
        self.blocks(xml, blocks, &|_| None)?;
        if !matches!(blocks.last(), Some(Block::Paragraph(_))) {
            self.paragraph(xml, &Paragraph::default(), None)?;
        }
        Ok(())
    }

    pub(super) fn paragraph(
        &mut self,
        xml: &mut Xml,
        paragraph: &Paragraph,
        section: Option<&str>,
    ) -> Result<()> {
        xml.open("w:p", &[]);
        let mut paragraph_props = std::borrow::Cow::Borrowed(&paragraph.props);
        if paragraph.props.style.is_some() && paragraph.props.style == self.writer.default_paragraph
        {
            paragraph_props.to_mut().style = None;
        }
        let mark_id = paragraph
            .mark
            .revision
            .as_ref()
            .map(|_| self.writer.next_drawing_id());
        let mut context = self.context();
        props::paragraph(
            xml,
            &paragraph_props,
            &paragraph.mark,
            mark_id,
            section,
            &mut context,
        )?;
        for range in paragraph.revision_ranges() {
            let inlines = range.inlines;
            if inlines.is_empty() {
                continue;
            }
            let mut index = 0;
            while index < inlines.len() {
                if let Some((target, result, end)) = hyperlink_at(inlines, index) {
                    let attribute = match target {
                        HyperlinkTarget::Url(url) => {
                            let id = self.rels.add(
                                litchi_opc::constants::relationship_type::HYPERLINK,
                                &url,
                                true,
                            );
                            ("r:id", id)
                        },
                        HyperlinkTarget::Anchor(anchor) => ("w:anchor", anchor),
                    };
                    xml.open(
                        "w:hyperlink",
                        &[(attribute.0, &attribute.1), ("w:history", "1")],
                    );
                    for inline in result {
                        self.inline(xml, inline)?;
                    }
                    xml.close("w:hyperlink");
                    index = end;
                    continue;
                }
                // Preserve the writer's stable per-run revision identifiers.
                let tag = range
                    .owner
                    .map(|owner| props::revision(xml, owner, self.writer.next_drawing_id(), false));
                self.inline(xml, &inlines[index])?;
                if let Some(tag) = tag {
                    xml.close(tag);
                }
                index += 1;
            }
        }
        xml.close("w:p");
        self.paragraphs += 1;
        Ok(())
    }

    fn run_open(&mut self, xml: &mut Xml, props: &RunProps) -> Result<()> {
        xml.open("w:r", &[]);
        let mut context = self.context();
        props::run(xml, props, &mut context)
    }

    fn simple_run(
        &mut self,
        xml: &mut Xml,
        props: &RunProps,
        content: &dyn Fn(&mut Xml),
    ) -> Result<()> {
        self.run_open(xml, props)?;
        content(xml);
        self.run_close(xml);
        Ok(())
    }

    fn run_close(&mut self, xml: &mut Xml) {
        xml.close("w:r");
    }

    fn inline(&mut self, xml: &mut Xml, inline: &Inline) -> Result<()> {
        match inline {
            Inline::Text { text, props } => {
                if !text.is_empty() {
                    let element = if props
                        .revision
                        .as_ref()
                        .is_some_and(|revision| revision.kind == RevisionKind::Deleted)
                    {
                        "w:delText"
                    } else {
                        "w:t"
                    };
                    self.simple_run(xml, props, &|xml| run_text(xml, element, text))?;
                }
            },
            Inline::Tab(props) => self.simple_run(xml, props, &|xml| xml.empty("w:tab", &[]))?,
            Inline::Break { kind, props } => self.simple_run(xml, props, &|xml| match kind {
                BreakKind::Line => xml.empty("w:br", &[]),
                BreakKind::Page => xml.empty("w:br", &[("w:type", "page")]),
                BreakKind::Column => xml.empty("w:br", &[("w:type", "column")]),
            })?,
            Inline::NoBreakHyphen(props) => {
                self.simple_run(xml, props, &|xml| xml.empty("w:noBreakHyphen", &[]))?;
            },
            Inline::SoftHyphen(props) => {
                self.simple_run(xml, props, &|xml| xml.empty("w:softHyphen", &[]))?;
            },
            Inline::Symbol {
                font,
                character,
                props,
            } => {
                let code = format!("{character:04X}");
                self.simple_run(xml, props, &|xml| {
                    xml.empty("w:sym", &[("w:font", font), ("w:char", &code)]);
                })?;
            },
            Inline::FieldBegin(props) => self.simple_run(xml, props, &|xml| {
                xml.empty("w:fldChar", &[("w:fldCharType", "begin")]);
            })?,
            Inline::FieldCode { code, props } => self.simple_run(xml, props, &|xml| {
                let deleted = props
                    .revision
                    .as_ref()
                    .is_some_and(|revision| revision.kind == RevisionKind::Deleted);
                let element = if deleted {
                    "w:delInstrText"
                } else {
                    "w:instrText"
                };
                xml.element(element, &[("xml:space", "preserve")], code);
            })?,
            Inline::FieldSeparator(props) => self.simple_run(xml, props, &|xml| {
                xml.empty("w:fldChar", &[("w:fldCharType", "separate")]);
            })?,
            Inline::FieldEnd(props) => self.simple_run(xml, props, &|xml| {
                xml.empty("w:fldChar", &[("w:fldCharType", "end")]);
            })?,
            Inline::BookmarkStart { id, name } => {
                xml.empty(
                    "w:bookmarkStart",
                    &[("w:id", &id.to_string()), ("w:name", name)],
                );
            },
            Inline::BookmarkEnd { id } => xml.empty("w:bookmarkEnd", &[("w:id", &id.to_string())]),
            Inline::NoteReference { kind, index, props } => {
                let (name, id) = match kind {
                    NoteKind::Footnote => ("w:footnoteReference", index + 1),
                    NoteKind::Endnote => ("w:endnoteReference", index + 1),
                };
                self.simple_run(xml, props, &|xml| {
                    xml.empty(name, &[("w:id", &id.to_string())]);
                })?;
            },
            Inline::NoteMark { kind, props } => {
                let name = match kind {
                    NoteKind::Footnote => "w:footnoteRef",
                    NoteKind::Endnote => "w:endnoteRef",
                };
                self.simple_run(xml, props, &|xml| xml.empty(name, &[]))?;
            },
            Inline::CommentStart { index } => {
                xml.empty("w:commentRangeStart", &[("w:id", &index.to_string())]);
            },
            Inline::CommentEnd { index } => {
                xml.empty("w:commentRangeEnd", &[("w:id", &index.to_string())]);
            },
            Inline::CommentReference { index, props } => {
                self.simple_run(xml, props, &|xml| {
                    xml.empty("w:commentReference", &[("w:id", &index.to_string())]);
                })?;
            },
            Inline::Picture(picture) => self.picture(xml, picture)?,
            Inline::Equation { latex, props } => self.equation(xml, latex, props)?,
            Inline::TextBox { text, props, .. } => {
                self.writer.recorder.degraded(
                    crate::compose::Aspect::Shapes,
                    self.location(),
                    crate::compose::Cause::Flattened,
                )?;
                self.simple_run(xml, props, &|xml| run_text(xml, "w:t", text))?;
            },
        }
        Ok(())
    }

    fn equation(&mut self, xml: &mut Xml, latex: &str, props: &RunProps) -> Result<()> {
        #[cfg(feature = "equation")]
        {
            if let Ok(omml) = litchi_equation::latex_to_omml(
                latex,
                litchi_equation::OmmlHost::WordprocessingMl,
                &litchi_equation::Limits::DEFAULT,
            ) {
                if !omml.losses().is_empty() {
                    self.writer.recorder.degraded(
                        crate::compose::Aspect::Equations,
                        self.location(),
                        crate::compose::Cause::Approximated,
                    )?;
                }
                xml.raw(omml.xml());
                return Ok(());
            }
        }
        self.writer.recorder.dropped(
            crate::compose::Aspect::Equations,
            self.location(),
            crate::compose::Cause::NotRepresentable,
        )?;
        self.simple_run(xml, props, &|xml| xml.element("w:t", &[], latex))
    }

    fn picture(&mut self, xml: &mut Xml, picture: &Picture) -> Result<()> {
        let (index, crop) = self.writer.resources.picture_crops.resolve(picture.image);
        let location = Place::Image { index };
        let Some(target) = self.writer.media(index, location)? else {
            return Ok(());
        };
        let relationship = self.rels.add(
            litchi_opc::constants::relationship_type::IMAGE,
            &target,
            false,
        );
        let id = self.writer.next_drawing_id();
        let id_text = id.to_string();
        let name = format!("Picture {id}");
        let cx = picture.width.max(1).to_string();
        let cy = picture.height.max(1).to_string();
        self.run_open(xml, &picture.props)?;
        xml.open("w:drawing", &[]);
        match &picture.floating {
            None => {
                xml.open(
                    "wp:inline",
                    &[
                        ("distT", "0"),
                        ("distB", "0"),
                        ("distL", "0"),
                        ("distR", "0"),
                    ],
                );
            },
            Some(floating) => anchor_open(xml, floating, id),
        }
        xml.empty("wp:extent", &[("cx", &cx), ("cy", &cy)]);
        if let Some(floating) = &picture.floating {
            match floating.wrap {
                Wrap::None => xml.empty("wp:wrapNone", &[]),
                Wrap::TopAndBottom => xml.empty("wp:wrapTopAndBottom", &[]),
                Wrap::Square | Wrap::Tight | Wrap::Through => {
                    xml.empty("wp:wrapSquare", &[("wrapText", "bothSides")]);
                },
            }
        }
        let description = picture.description.as_deref().unwrap_or("");
        if let Some(title) = self.writer.resources.picture_titles.get(&index) {
            xml.empty(
                "wp:docPr",
                &[
                    ("id", &id_text),
                    ("name", &name),
                    ("descr", description),
                    ("title", title),
                ],
            );
        } else {
            xml.empty(
                "wp:docPr",
                &[("id", &id_text), ("name", &name), ("descr", description)],
            );
        }
        xml.open("wp:cNvGraphicFramePr", &[]);
        xml.empty("a:graphicFrameLocks", &[("noChangeAspect", "1")]);
        xml.close("wp:cNvGraphicFramePr");
        xml.open("a:graphic", &[]);
        xml.open(
            "a:graphicData",
            &[(
                "uri",
                "http://schemas.openxmlformats.org/drawingml/2006/picture",
            )],
        );
        xml.open("pic:pic", &[]);
        xml.open("pic:nvPicPr", &[]);
        xml.empty("pic:cNvPr", &[("id", "0"), ("name", &name)]);
        xml.empty("pic:cNvPicPr", &[]);
        xml.close("pic:nvPicPr");
        xml.open("pic:blipFill", &[]);
        xml.empty("a:blip", &[("r:embed", &relationship)]);
        if crop != [0; 4] {
            let [l, t, r, b] = crop.map(|v| v.to_string());
            xml.empty("a:srcRect", &[("l", &l), ("t", &t), ("r", &r), ("b", &b)]);
        }
        xml.open("a:stretch", &[]);
        xml.empty("a:fillRect", &[]);
        xml.close("a:stretch");
        xml.close("pic:blipFill");
        xml.open("pic:spPr", &[]);
        xml.open("a:xfrm", &[]);
        xml.empty("a:off", &[("x", "0"), ("y", "0")]);
        xml.empty("a:ext", &[("cx", &cx), ("cy", &cy)]);
        xml.close("a:xfrm");
        xml.open("a:prstGeom", &[("prst", "rect")]);
        xml.empty("a:avLst", &[]);
        xml.close("a:prstGeom");
        xml.close("pic:spPr");
        xml.close("pic:pic");
        xml.close("a:graphicData");
        xml.close("a:graphic");
        xml.close(if picture.floating.is_some() {
            "wp:anchor"
        } else {
            "wp:inline"
        });
        xml.close("w:drawing");
        self.run_close(xml);
        Ok(())
    }

    fn table(&mut self, xml: &mut Xml, table: &Table) -> Result<()> {
        xml.open("w:tbl", &[]);
        xml.open("w:tblPr", &[]);
        let mut context = self.context();
        props::table_values(xml, &table.props, &mut context)?;
        xml.close("w:tblPr");
        xml.open("w:tblGrid", &[]);
        let columns = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(0);
        for column in 0..columns.max(table.grid.len()) {
            let width = table.grid.get(column).copied().unwrap_or(1440);
            if width > 0 {
                xml.empty("w:gridCol", &[("w:w", &width.to_string())]);
            } else {
                // Word cannot lay out columns that are declared empty.
                xml.empty("w:gridCol", &[]);
            }
        }
        xml.close("w:tblGrid");
        for row in &table.rows {
            self.writer.table_cells = self.writer.table_cells.saturating_add(row.cells.len());
            xml.open("w:tr", &[]);
            props::row(xml, &row.props);
            if row.cells.is_empty() {
                xml.open("w:tc", &[]);
                xml.empty("w:p", &[]);
                xml.close("w:tc");
            }
            for cell in &row.cells {
                xml.open("w:tc", &[]);
                let mut context = self.context();
                props::cell(xml, &cell.props, &mut context)?;
                self.story(xml, &cell.blocks)?;
                xml.close("w:tc");
            }
            xml.close("w:tr");
        }
        xml.close("w:tbl");
        Ok(())
    }
}

/// The content of a text run: each tab becomes `w:tab` and each line or
/// paragraph end (CR, LF or CRLF) `w:br`, since `w:t` shows them as plain
/// spaces; the text between them goes in `element`, marked
/// `xml:space="preserve"` where its spaces would otherwise collapse.
fn run_text(xml: &mut Xml, element: &str, text: &str) {
    let mut rest = text;
    while !rest.is_empty() {
        let end = rest.find(['\t', '\r', '\n']).unwrap_or(rest.len());
        let (segment, tail) = rest.split_at(end);
        if !segment.is_empty() {
            let preserve =
                segment.starts_with(' ') || segment.ends_with(' ') || segment.contains("  ");
            let attributes: &[(&str, &str)] = if preserve {
                &[("xml:space", "preserve")]
            } else {
                &[]
            };
            xml.element(element, attributes, segment);
        }
        rest = match tail.as_bytes().first() {
            Some(b'\t') => {
                xml.empty("w:tab", &[]);
                &tail[1..]
            },
            Some(_) => {
                xml.empty("w:br", &[]);
                let skip = if tail.starts_with("\r\n") { 2 } else { 1 };
                &tail[skip..]
            },
            None => tail,
        };
    }
}

fn anchor_open(xml: &mut Xml, floating: &Floating, id: u32) {
    let height = crate::drawing::HEIGHT_STEP
        .saturating_mul(id)
        .saturating_add(crate::drawing::BOTTOM_HEIGHT)
        .to_string();
    xml.open(
        "wp:anchor",
        &[
            ("distT", "0"),
            ("distB", "0"),
            ("distL", "114300"),
            ("distR", "114300"),
            ("simplePos", "0"),
            ("relativeHeight", &height),
            ("behindDoc", if floating.behind_text { "1" } else { "0" }),
            ("locked", "0"),
            ("layoutInCell", "1"),
            ("allowOverlap", "1"),
        ],
    );
    xml.empty("wp:simplePos", &[("x", "0"), ("y", "0")]);
    let horizontal = match floating.horizontal_from {
        HorizontalFrom::Margin => "margin",
        HorizontalFrom::Page => "page",
        HorizontalFrom::Column => "column",
        HorizontalFrom::Character => "character",
    };
    xml.open("wp:positionH", &[("relativeFrom", horizontal)]);
    xml.element("wp:posOffset", &[], &floating.x.to_string());
    xml.close("wp:positionH");
    let vertical = match floating.vertical_from {
        VerticalFrom::Margin => "margin",
        VerticalFrom::Page => "page",
        VerticalFrom::Paragraph => "paragraph",
        VerticalFrom::Line => "line",
    };
    xml.open("wp:positionV", &[("relativeFrom", vertical)]);
    xml.element("wp:posOffset", &[], &floating.y.to_string());
    xml.close("wp:positionV");
}

/// Where a hyperlink field points.
enum HyperlinkTarget {
    Url(String),
    Anchor(String),
}

/// A `HYPERLINK` field starting at `start` whose result is plain runs: its
/// target, its result items and the index after its end.
fn hyperlink_at(inlines: &[Inline], start: usize) -> Option<(HyperlinkTarget, &[Inline], usize)> {
    if !matches!(inlines.get(start)?, Inline::FieldBegin(props) if props.revision.is_none()) {
        return None;
    }
    let mut code = String::new();
    let mut index = start + 1;
    while let Some(Inline::FieldCode { code: part, .. }) = inlines.get(index) {
        code.push_str(part);
        index += 1;
    }
    if !matches!(inlines.get(index)?, Inline::FieldSeparator(_)) {
        return None;
    }
    let result_start = index + 1;
    let mut end = result_start;
    loop {
        match inlines.get(end)? {
            Inline::FieldEnd(_) => break,
            Inline::Text { .. }
            | Inline::Tab(_)
            | Inline::Break { .. }
            | Inline::NoBreakHyphen(_)
            | Inline::SoftHyphen(_)
            | Inline::Symbol { .. }
            | Inline::Picture(_)
            | Inline::Equation { .. }
            | Inline::TextBox { .. } => end += 1,
            _ => return None,
        }
    }
    let target = parse_hyperlink(&code)?;
    Some((target, &inlines[result_start..end], end + 1))
}

/// The target of a `HYPERLINK` instruction with no switch other than `\l`.
fn parse_hyperlink(code: &str) -> Option<HyperlinkTarget> {
    let rest = code.trim_start();
    let keyword = rest.split_whitespace().next()?;
    if !keyword.eq_ignore_ascii_case("HYPERLINK") {
        return None;
    }
    let mut rest = rest[keyword.len()..].trim();
    let anchor = rest.starts_with("\\l");
    if anchor {
        rest = rest[2..].trim_start();
    }
    let value = rest.strip_prefix('"')?;
    let close = value.find('"')?;
    let target = &value[..close];
    if !value[close + 1..].trim().is_empty() || target.is_empty() {
        return None;
    }
    Some(if anchor {
        HyperlinkTarget::Anchor(target.to_owned())
    } else {
        HyperlinkTarget::Url(target.to_owned())
    })
}
