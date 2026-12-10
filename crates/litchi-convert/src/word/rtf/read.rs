//! Read the leaf's formatted runs and merge its UTF-8 positioned story events
//! before projecting paragraphs into Word blocks.

use super::format::Styles;
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use crate::word::{bridge, model::*};
use litchi_core::Metadata;
use litchi_rtf::raw as r;
use std::collections::{HashMap, VecDeque};

pub(in crate::word) fn read(bytes: &[u8], rec: &mut Recorder<'_>) -> Result<Document> {
    let source = super::open(bytes, rec.options())?;
    let doc = lower(&source, rec)?;
    bridge::count(&doc, rec);
    Ok(doc)
}

enum Event {
    Inline(Inline),
    Table(Table),
    Section(Option<usize>),
    Revision(Option<Revision>),
}

fn text_items(out: &mut Vec<Inline>, s: &str, p: &RunProps) {
    for part in s.split_inclusive(['\t', '\n', '\r']) {
        let word = part.trim_end_matches(['\t', '\n', '\r']);
        if !word.is_empty() {
            out.push(Inline::Text {
                text: word.to_owned(),
                props: p.clone(),
            });
        }
        match part.as_bytes().last() {
            Some(b'\t') => out.push(Inline::Tab(p.clone())),
            Some(b'\n' | b'\r') => out.push(Inline::Break {
                kind: BreakKind::Line,
                props: p.clone(),
            }),
            _ => {},
        }
    }
}

fn plain(s: &str, p: &RunProps) -> Vec<Block> {
    s.split('\n')
        .map(|t| {
            let mut v = Vec::new();
            text_items(&mut v, t, p);
            Block::Paragraph(Paragraph {
                inlines: v,
                ..Default::default()
            })
        })
        .collect()
}

fn field(f: &r::Field<'_>, p: &RunProps) -> Vec<Inline> {
    let mut items = vec![
        Inline::FieldBegin(p.clone()),
        Inline::FieldCode {
            code: f.instruction.to_string(),
            props: p.clone(),
        },
        Inline::FieldSeparator(p.clone()),
    ];
    text_items(&mut items, &f.result, p);
    items.push(Inline::FieldEnd(p.clone()));
    items
}

fn unsupported(rec: &mut Recorder<'_>, category: Category) -> Result<()> {
    rec.degraded(category, Location::Document, Reason::NotYetSupported)
}

pub(super) fn lower(source: &litchi_rtf::Package, rec: &mut Recorder<'_>) -> Result<Document> {
    let raw = source.raw();
    let info = source.info();
    let metadata = Metadata {
        title: info.title.as_deref().map(str::to_owned),
        subject: info.subject.as_deref().map(str::to_owned),
        author: info.author.as_deref().map(str::to_owned),
        last_modified_by: info.operator.as_deref().map(str::to_owned),
        company: info.company.as_deref().map(str::to_owned),
        manager: info.manager.as_deref().map(str::to_owned),
        category: info.category.as_deref().map(str::to_owned),
        description: info.comment.as_deref().map(str::to_owned),
        keywords: info
            .keywords
            .as_deref()
            .map(|s| s.split(';').map(|v| v.trim().to_owned()).collect())
            .unwrap_or_default(),
        revision: info.revision.map(|v| v.to_string()),
        editing_time_minutes: info.editing_time,
        ..Default::default()
    };
    let mut doc = Document {
        metadata,
        ..Default::default()
    };
    let mut styles = Styles::default();
    resources(source, &mut styles, &mut doc, rec)?;
    let mut events: Vec<(usize, Event)> = Vec::new();
    let p = RunProps::default();
    for t in source.tables() {
        let at = t.body_offset().unwrap_or(source.body().len());
        events.push((at, Event::Table(table(t, source, &styles, rec)?)));
    }
    for (i, pic) in source.pictures().iter().enumerate() {
        let at = source.picture_body_offset(i).or_else(|| {
            raw.picture_compatibility_records()
                .iter()
                .find(|v| v.picture_index == i)
                .map(|v| v.position)
        });
        let Some(at) = at else {
            unsupported(rec, Category::Images)?;
            continue;
        };
        let kind = bridge::model_kind(crate::shared::image::sniff(pic.data()));
        let k = if kind == ImageKind::Other {
            match pic.image_type {
                r::ImageType::Wmf => ImageKind::Wmf,
                r::ImageType::Emf => ImageKind::Emf,
                r::ImageType::Pict => ImageKind::Pict,
                _ => kind,
            }
        } else {
            kind
        };
        let dim = |goal: Option<i32>, natural: Option<i32>, scale: Option<i32>| {
            i64::from(goal.or(natural).unwrap_or(1440))
                .saturating_mul(635)
                .saturating_mul(i64::from(scale.unwrap_or(100)))
                / 100
        };
        let picture = Picture {
            image: doc.images.len(),
            width: dim(pic.goal_width, pic.width, pic.scale_x).max(1),
            height: dim(pic.goal_height, pic.height, pic.scale_y).max(1),
            floating: None,
            description: None,
            props: p.clone(),
        };
        doc.images.push(ImageData {
            kind: k,
            bytes: pic.data.to_vec(),
        });
        events.push((at, Event::Inline(Inline::Picture(picture))));
    }
    for (idx, a) in source.annotations().iter().enumerate() {
        doc.comments.push(Comment {
            author: a.author.to_string(),
            initials: a.initials.to_string(),
            date: a.date.as_deref().and_then(packed_date),
            blocks: plain(&a.text, &p),
        });
        if a.has_reference || a.position != a.range_end {
            events.push((
                a.position,
                Event::Inline(Inline::CommentStart { index: idx }),
            ));
            events.push((
                a.range_end,
                Event::Inline(Inline::CommentEnd { index: idx }),
            ));
        }
        events.push((
            a.range_end,
            Event::Inline(Inline::CommentReference {
                index: idx,
                props: p.clone(),
            }),
        ));
        if !a.story_events.is_empty() || a.parent_id.is_some() {
            unsupported(rec, Category::Comments)?;
        }
    }
    for note in source.notes() {
        let (kind, notes) = if note.is_footnote {
            (NoteKind::Footnote, &mut doc.footnotes)
        } else {
            (NoteKind::Endnote, &mut doc.endnotes)
        };
        let index = notes.len();
        let mut blocks = plain(&note.content, &styles.run(&note.formatting, raw));
        if let Some(Block::Paragraph(para)) = blocks.first_mut() {
            para.inlines.insert(
                0,
                Inline::NoteMark {
                    kind,
                    props: p.clone(),
                },
            );
        }
        if !note.story_events.is_empty() {
            unsupported(rec, Category::FootnotesEndnotes)?;
        }
        notes.push(Note { blocks });
        events.push((
            note.position,
            Event::Inline(Inline::NoteReference {
                kind,
                index,
                props: p.clone(),
            }),
        ));
    }
    for (id, b) in raw.bookmarks().bookmarks().iter().enumerate() {
        events.push((
            b.position,
            Event::Inline(Inline::BookmarkStart {
                id: id as u32,
                name: b.name.to_string(),
            }),
        ));
        events.push((
            b.position.saturating_add(b.content.len()),
            Event::Inline(Inline::BookmarkEnd { id: id as u32 }),
        ));
    }
    for f in source
        .fields()
        .iter()
        .filter(|f| f.owner == r::FieldOwner::Body)
    {
        for i in field(f, &p) {
            events.push((f.position, Event::Inline(i)));
        }
        if !f.result_events.is_empty() {
            unsupported(rec, Category::Fields)?;
        }
    }
    for shape in source.shapes() {
        unsupported(rec, Category::Shapes)?;
        if !shape.text.is_empty() {
            events.push((
                shape.position,
                Event::Inline(Inline::TextBox {
                    text: shape.text.to_string(),
                    floating: None,
                    props: p.clone(),
                }),
            ));
        }
    }
    for shape in raw.legacy_text_boxes() {
        unsupported(rec, Category::Shapes)?;
        events.push((
            shape.position,
            Event::Inline(Inline::TextBox {
                text: shape.text.to_string(),
                floating: None,
                props: p.clone(),
            }),
        ));
    }
    for change in source.revisions() {
        let kind = match change.revision_type {
            r::RevisionType::Insertion => RevisionKind::Inserted,
            r::RevisionType::Deletion => RevisionKind::Deleted,
            _ => {
                unsupported(rec, Category::TrackedChanges)?;
                continue;
            },
        };
        let revision = Revision {
            kind,
            author: change.author.to_string(),
            date: change.date.as_deref().and_then(packed_date),
        };
        if kind == RevisionKind::Deleted && change.position == change.range_end {
            events.push((
                change.position,
                Event::Inline(Inline::Text {
                    text: change.content.to_string(),
                    props: RunProps {
                        revision: Some(revision),
                        ..Default::default()
                    },
                }),
            ));
        } else {
            events.push((change.position, Event::Revision(Some(revision))));
            events.push((change.range_end, Event::Revision(None)));
        }
    }
    for e in raw.body_story_events() {
        use r::BodyStoryEvent as E;
        match e {
            E::PageBreak(b) => events.push((
                b.position,
                Event::Inline(Inline::Break {
                    kind: BreakKind::Page,
                    props: p.clone(),
                }),
            )),
            E::ColumnBreak(b) => events.push((
                b.position,
                Event::Inline(Inline::Break {
                    kind: BreakKind::Column,
                    props: p.clone(),
                }),
            )),
            E::SectionBreak(b) => events.push((b.position, Event::Section(b.next_section))),
            E::Object(_) => unsupported(rec, Category::EmbeddedObjects)?,
            E::MathZone(_) => unsupported(rec, Category::Equations)?,
            E::Drawing(r::StoryDrawing::ShapeGroup(_)) | E::LegacyDrawing(_) => {
                unsupported(rec, Category::Shapes)?
            },
            E::FormFieldStart(_) | E::NavigationEntry(_) => unsupported(rec, Category::Fields)?,
            E::MoveBookmarkStart(_) => unsupported(rec, Category::TrackedChanges)?,
            E::CustomXmlOpen(_) | E::SmartTagOpen(_) => unsupported(rec, Category::CustomXml)?,
            E::ProtectionRangeStart(_) | E::EditableRegionStart(_) => {
                unsupported(rec, Category::Protection)?
            },
            _ => {},
        }
    }
    for _ in source.opaque() {
        unsupported(rec, Category::Other)?;
    }
    for _ in 0..source.validation_report().counts().unknown_syntax_markers() {
        unsupported(rec, Category::Other)?;
    }
    events.sort_by_key(|v| v.0);
    let mut events: VecDeque<_> = events.into();
    let mut position = 0;
    let mut revision = None;
    let mut sections = Vec::new();
    let mut current_section = Some(0);
    for para in raw.paragraphs_with_content() {
        let mut paragraph = Paragraph {
            props: styles.paragraph(&para.properties),
            ..Default::default()
        };
        let mut separated = false;
        // The paragraph-end sentinel visits events at the end of the last run,
        // including on empty paragraphs.
        for run in para.runs.iter().map(Some).chain(std::iter::once(None)) {
            let (s, mut props) = run.map_or_else(
                || ("", RunProps::default()),
                |r| (r.text(), styles.run(&r.formatting, raw)),
            );
            let end = position + s.len();
            let mut from = 0;
            while events.front().is_some_and(|v| v.0 <= end) {
                let Some((at, event)) = events.pop_front() else {
                    break;
                };
                let to = at.saturating_sub(position);
                if let Some(part) = s.get(from..to) {
                    props.revision = revision.clone();
                    text_items(&mut paragraph.inlines, part, &props);
                    from = to;
                } else {
                    unsupported(rec, Category::Text)?;
                }
                match event {
                    Event::Inline(i) => paragraph.inlines.push(i),
                    Event::Table(t) => {
                        if !paragraph.inlines.is_empty() {
                            doc.body
                                .push(Block::Paragraph(std::mem::take(&mut paragraph)));
                        }
                        doc.body.push(Block::Table(t));
                        separated = true;
                    },
                    Event::Section(next) => {
                        if !paragraph.inlines.is_empty() {
                            doc.body
                                .push(Block::Paragraph(std::mem::take(&mut paragraph)));
                        }
                        sections.push((doc.body.len(), current_section));
                        current_section = next.or(current_section);
                        separated = true;
                    },
                    Event::Revision(v) => revision = v,
                }
            }
            props.revision = revision.clone();
            text_items(&mut paragraph.inlines, &s[from..], &props);
            position = end;
        }
        if !separated || !paragraph.inlines.is_empty() {
            doc.body.push(Block::Paragraph(paragraph));
        }
        position = position.saturating_add(1);
    }
    // A table-only document or a zero-width story may have no retained text.
    let mut tail = Paragraph::default();
    for (_, e) in events {
        match e {
            Event::Inline(i) => tail.inlines.push(i),
            Event::Table(t) => {
                if !tail.inlines.is_empty() {
                    doc.body.push(Block::Paragraph(std::mem::take(&mut tail)));
                }
                doc.body.push(Block::Table(t));
            },
            Event::Section(next) => {
                sections.push((doc.body.len(), current_section));
                current_section = next.or(current_section);
            },
            Event::Revision(_) => unsupported(rec, Category::TrackedChanges)?,
        }
    }
    if !tail.inlines.is_empty() {
        doc.body.push(Block::Paragraph(tail));
    }
    sections.push((doc.body.len(), current_section));
    for (end, index) in sections {
        let mut section = Section {
            end,
            props: SectionProps::default(),
            headers: Default::default(),
            footers: Default::default(),
        };
        if let Some(s) = index.and_then(|i| source.sections().get(i)) {
            section_props(s, &mut section, raw, &styles, rec)?;
        }
        doc.settings.even_and_odd_headers |=
            section.headers.even.is_some() || section.footers.even.is_some();
        doc.sections.push(section);
    }
    Ok(doc)
}

fn packed_date(s: &str) -> Option<CommentDate> {
    let d = s.parse::<i32>().ok()? as u32;
    Some(CommentDate {
        year: ((d >> 20) & 511) as u16 + 1900,
        month: ((d >> 16) & 15) as u8,
        day: ((d >> 11) & 31) as u8,
        hour: ((d >> 6) & 31) as u8,
        minute: (d & 63) as u8,
    })
}

fn resources(
    source: &litchi_rtf::Package,
    styles: &mut Styles,
    doc: &mut Document,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let mut defs = HashMap::new();
    for l in source.lists() {
        let mut levels = Vec::new();
        for item in &l.levels {
            use r::ListLevelType as T;
            let format = match item.level_type {
                T::Decimal => 0,
                T::UpperRoman => 1,
                T::LowerRoman => 2,
                T::UpperLetter => 3,
                T::LowerLetter => 4,
                T::Ordinal => 5,
                T::CardinalText => 6,
                T::OrdinalText => 7,
                T::Bullet => 23,
                T::None => 255,
                T::Other(v) => v.try_into().unwrap_or(255),
            };
            let mut text = Vec::new();
            for c in item.number_text.chars() {
                if u32::from(c) < 9 {
                    text.push(LevelText::Level(c as u8));
                } else if let Some(LevelText::Literal(s)) = text.last_mut() {
                    s.push(c);
                } else {
                    text.push(LevelText::Literal(c.to_string()));
                }
            }
            if text.is_empty() {
                text.push(if format == 23 {
                    LevelText::Literal("•".into())
                } else {
                    LevelText::Level(item.level)
                });
            }
            levels.push(ListLevel {
                start: item.start_at.max(0) as u32,
                format: NumberFormat(format),
                text,
                alignment: match item.justification {
                    r::ListJustification::Left => LevelAlignment::Left,
                    r::ListJustification::Center => LevelAlignment::Center,
                    r::ListJustification::Right => LevelAlignment::Right,
                },
                suffix: match item.follow {
                    r::ListFollow::Space => LevelSuffix::Space,
                    r::ListFollow::Tab => LevelSuffix::Tab,
                    r::ListFollow::Nothing => LevelSuffix::Nothing,
                },
                legal: item.legal_format,
                restart_after: item.no_restart.then_some(0),
                style: None,
                run: RunProps::default(),
                paragraph: ParaProps {
                    indent_left: item.left_indent,
                    indent_first_line: item.first_line_indent,
                    ..Default::default()
                },
            });
            if item.picture_index.is_some() {
                unsupported(rec, Category::Numbering)?;
            }
        }
        defs.insert(l.id, doc.numbering.definitions.len());
        doc.numbering.definitions.push(ListDefinition {
            id: l.id as u32,
            template: Some(l.template_id as u32),
            kind: if l.simple {
                ListKind::Single
            } else if l.hybrid {
                ListKind::HybridMulti
            } else {
                ListKind::Multi
            },
            levels,
            name: Some(l.name.to_string()),
        });
    }
    for ov in source.list_overrides() {
        if let Some(&definition) = defs.get(&ov.list_id) {
            let mut starts: Vec<_> = ov
                .levels
                .iter()
                .filter_map(|v| Some((v.level, v.start_at?.try_into().ok()?)))
                .collect();
            if let Some(v) = ov.start_at_override {
                starts.push((0, v.max(0) as u32));
            }
            styles.lists.insert(ov.index, doc.numbering.instances.len());
            doc.numbering.instances.push(ListInstance {
                definition,
                start_overrides: starts,
            });
        } else {
            unsupported(rec, Category::Numbering)?;
        }
    }
    for (i, s) in source.styles().iter().enumerate() {
        match s.style_type {
            r::StyleType::Paragraph => {
                styles.paragraphs.insert(s.id, i);
            },
            r::StyleType::Character => {
                styles.characters.insert(s.id, i);
            },
            _ => {},
        }
    }
    for (i, s) in source.styles().iter().enumerate() {
        let (kind, ids) = match s.style_type {
            r::StyleType::Paragraph => (StyleKind::Paragraph, &styles.paragraphs),
            r::StyleType::Character => (StyleKind::Character, &styles.characters),
            r::StyleType::Table => (StyleKind::Table, &styles.paragraphs),
            r::StyleType::Section => {
                unsupported(rec, Category::Styles)?;
                (StyleKind::Paragraph, &styles.paragraphs)
            },
        };
        doc.styles.push(Style {
            id: format!("RTF{i}"),
            name: s.name.to_string(),
            kind,
            based_on: s
                .based_on
                .and_then(|id| ids.get(&id).copied())
                .filter(|p| *p != i),
            next: s
                .next_style
                .and_then(|id| styles.paragraphs.get(&id).copied()),
            linked: s
                .linked_style
                .and_then(|id| {
                    if kind == StyleKind::Character {
                        styles.paragraphs.get(&id)
                    } else {
                        styles.characters.get(&id)
                    }
                })
                .copied(),
            builtin: (s.id == 0 && kind == StyleKind::Paragraph).then_some(BuiltinStyle::Normal),
            is_default: s.id == 0 && kind == StyleKind::Paragraph,
            hidden: s.hidden,
            semi_hidden: s.semi_hidden,
            unhide_when_used: s.unhide_when_used,
            quick_format: s.quick_format,
            locked: s.locked,
            priority: s.priority.and_then(|v| v.try_into().ok()),
            run: styles.run(&s.formatting, source.raw()),
            paragraph: s
                .paragraph
                .as_ref()
                .map(|v| styles.paragraph(v))
                .unwrap_or_default(),
            table: None,
        });
    }
    Ok(())
}

fn table(
    t: &litchi_rtf::table::Table<'_>,
    source: &litchi_rtf::Package,
    styles: &Styles,
    rec: &mut Recorder<'_>,
) -> Result<Table> {
    use litchi_rtf::table::{CellStoryEvent, TableCellMergeRole as Merge};
    let mut table = Table::default();
    table.props.bidi_visual = t.direction() == Some(r::TextDirection::RightToLeft);
    for (idx, row) in t.rows().iter().enumerate() {
        let mut output = Row::default();
        output.props.header = row.layout().header;
        output.props.cant_split = row.layout().keep_together;
        if let Some(style) = row.table_style() {
            table.props.style = source
                .styles()
                .iter()
                .position(|s| s.style_type == r::StyleType::Table && s.id == style);
        }
        let mut previous = row.geometry().left_edge_twips().unwrap_or(0);
        for c in row.cells() {
            let right = c.right_boundary();
            let width = right.map(|x| x.saturating_sub(previous));
            if let Some(r) = right {
                previous = r;
            }
            if idx == 0 {
                table.grid.push(width.unwrap_or(1440));
            }
            if c.merge().horizontal == Some(Merge::Continuation)
                && let Some(prev) = output.cells.last_mut()
            {
                prev.props.grid_span = prev.props.grid_span.saturating_add(1);
                if !c.text().is_empty() {
                    prev.blocks.extend(plain(c.text(), &RunProps::default()));
                    unsupported(rec, Category::Merges)?;
                }
                continue;
            }
            let layout = c.layout();
            let props = CellProps {
                width,
                grid_span: 1,
                vertical_merge: c.merge().vertical.map(|v| match v {
                    Merge::First => VerticalMerge::Restart,
                    Merge::Continuation => VerticalMerge::Continue,
                }),
                vertical_align: layout.vertical_alignment.map(|v| match v {
                    r::TableCellVerticalAlignment::Top => CellVerticalAlign::Top,
                    r::TableCellVerticalAlignment::Center => CellVerticalAlign::Center,
                    r::TableCellVerticalAlignment::Bottom => CellVerticalAlign::Bottom,
                }),
                fit_text: layout.fit_text,
                no_wrap: layout.no_wrap,
                ..Default::default()
            };
            let mut blocks = Vec::new();
            let mut events = Vec::new();
            for e in c.story_events() {
                match *e {
                    CellStoryEvent::NestedTable(i) => {
                        if let Some(v) = c.nested_tables().get(i) {
                            events.push((
                                v.text_offset,
                                Event::Table(self::table(&v.table, source, styles, rec)?),
                            ));
                        }
                    },
                    CellStoryEvent::Field(f) => {
                        if let Some(v) = source.fields().get(f.field_index) {
                            for i in field(v, &RunProps::default()) {
                                events.push((f.position, Event::Inline(i)));
                            }
                        }
                    },
                    CellStoryEvent::PageBreak(b) => events.push((
                        b.position,
                        Event::Inline(Inline::Break {
                            kind: BreakKind::Page,
                            props: RunProps::default(),
                        }),
                    )),
                    CellStoryEvent::ColumnBreak(b) => events.push((
                        b.position,
                        Event::Inline(Inline::Break {
                            kind: BreakKind::Column,
                            props: RunProps::default(),
                        }),
                    )),
                    _ => unsupported(rec, Category::Tables)?,
                }
            }
            let mut events = events.into_iter().peekable();
            let mut ranges: Vec<_> = c.paragraphs().iter().map(|p| p.text_range()).collect();
            if ranges.is_empty() {
                ranges.push(0..c.text().len());
            }
            for range in ranges {
                let mut p = Paragraph::default();
                let mut cursor = range.start;
                while events.peek().is_some_and(|(at, _)| *at <= range.end) {
                    let Some((at, e)) = events.next() else {
                        break;
                    };
                    if let Some(s) = c.text().get(cursor..at) {
                        text_items(&mut p.inlines, s, &RunProps::default());
                        cursor = at;
                    }
                    match e {
                        Event::Inline(i) => p.inlines.push(i),
                        Event::Table(t) => {
                            if !p.inlines.is_empty() {
                                blocks.push(Block::Paragraph(std::mem::take(&mut p)));
                            }
                            blocks.push(Block::Table(t));
                        },
                        _ => {},
                    }
                }
                if let Some(s) = c.text().get(cursor..range.end) {
                    text_items(&mut p.inlines, s, &RunProps::default());
                }
                blocks.push(Block::Paragraph(p));
            }
            output.cells.push(Cell { props, blocks });
        }
        table.rows.push(output);
    }
    Ok(table)
}

fn section_props(
    s: &r::Section<'_>,
    out: &mut Section,
    raw: &r::Tree<'_>,
    styles: &Styles,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let p = &s.properties;
    out.props = SectionProps {
        start: match p.break_type {
            r::SectionBreakType::Continuous => SectionStart::Continuous,
            r::SectionBreakType::Column => SectionStart::NewColumn,
            r::SectionBreakType::Page => SectionStart::NewPage,
            r::SectionBreakType::EvenPage => SectionStart::EvenPage,
            r::SectionBreakType::OddPage => SectionStart::OddPage,
        },
        page_width: p.page_width.max(1) as u32,
        page_height: p.page_height.max(1) as u32,
        landscape: p.orientation == r::PageOrientation::Landscape,
        margin_top: p.margin_top,
        margin_bottom: p.margin_bottom,
        margin_left: p.margin_left.max(0) as u32,
        margin_right: p.margin_right.max(0) as u32,
        gutter: p.margin_gutter.max(0) as u32,
        header_distance: p.header_distance.max(0) as u32,
        footer_distance: p.footer_distance.max(0) as u32,
        title_page: p.title_page,
        right_to_left: p.direction == Some(r::TextDirection::RightToLeft),
        columns: Columns {
            count: p.columns.count,
            space: p.columns.default_spacing.max(0) as u32,
            separator: p.columns.separator,
            explicit: p
                .columns
                .explicit
                .iter()
                .map(|v| {
                    (
                        v.width.max(0) as u32,
                        v.space_after.unwrap_or(0).max(0) as u32,
                    )
                })
                .collect(),
        },
        ..Default::default()
    };
    for hf in &s.headers_footers {
        use r::HeaderFooterType as H;
        let slot = match hf.header_type {
            H::Header | H::HeaderRight => &mut out.headers.default,
            H::Footer | H::FooterRight => &mut out.footers.default,
            H::HeaderFirst => &mut out.headers.first,
            H::FooterFirst => &mut out.footers.first,
            H::HeaderLeft => &mut out.headers.even,
            H::FooterLeft => &mut out.footers.even,
        };
        let mut blocks = Vec::new();
        for p in &hf.paragraphs {
            let mut inlines = Vec::new();
            text_items(&mut inlines, &p.text, &styles.run(&p.formatting, raw));
            blocks.push(Block::Paragraph(Paragraph {
                props: styles.paragraph(&p.paragraph),
                inlines,
                ..Default::default()
            }));
        }
        if !hf.story_events.is_empty() {
            unsupported(rec, Category::HeadersFooters)?;
        }
        *slot = Some(blocks);
    }
    Ok(())
}
