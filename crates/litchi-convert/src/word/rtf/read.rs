//! Read the leaf's formatted runs and merge its UTF-8 positioned story events
//! before projecting paragraphs into Word blocks.

mod stories;

use super::format::{Styles, page_numbers, rgb};
use super::{picture, table_props};
use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::word::{
    bridge,
    model::*,
    retained::{self, Budget},
};
use litchi_core::{FileFormat, Metadata};
use litchi_rtf::{picture::Owner, raw as r};
use std::collections::{HashMap, VecDeque};

pub(in crate::word) fn read(
    bytes: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Composition> {
    read_model(bytes, target, rec, false).map(|(doc, _)| doc)
}

pub(in crate::word) fn read_model(
    bytes: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
    resolve_source: bool,
) -> Result<(Composition, crate::word::equivalence::SourceDefaults)> {
    let mut rendering = crate::word::verified::Rendering::new(target);
    rendering.capture_source = resolve_source;
    let source = super::coverage::open(bytes, &mut rendering, rec)?;
    let mut doc = lower(&source, rec, target)?;
    rendering.finish(&mut doc.0, rec)?;
    if resolve_source {
        rendering.resolve_source(&mut doc.0, source.raw(), rec)?;
    } else if target == FileFormat::Docx {
        rendering.apply_mark_colors(&mut doc.0, source.raw());
    }
    bridge::count(&doc.0, rec);
    Ok((doc, rendering.defaults))
}

enum Event {
    Inline(Inline),
    Table(Table),
    Section(Option<usize>),
    Revision(Option<Revision>),
}

fn push_event<K>(
    events: &mut Vec<(K, Event)>,
    entry: (K, Event),
    budget: &mut Budget,
) -> Result<()> {
    let heap = match &entry.1 {
        Event::Inline(i) => retained::inline_heap(i),
        Event::Revision(Some(r)) => r.author.capacity(),
        _ => 0,
    };
    budget.reserve(events, 1)?;
    budget.charge(heap)?;
    events.push(entry);
    Ok(())
}

fn text_items(out: &mut Vec<Inline>, s: &str, p: &RunProps, budget: &mut Budget) -> Result<()> {
    for part in s.split_inclusive(['\t', '\n', '\r']) {
        let word = part.trim_end_matches(['\t', '\n', '\r']);
        budget.text(out, word, p)?;
        match part.as_bytes().last() {
            Some(b'\t') => budget.push_inline(out, Inline::Tab(p.clone()))?,
            Some(b'\n' | b'\r') => budget.push_inline(
                out,
                Inline::Break {
                    kind: BreakKind::Line,
                    props: p.clone(),
                },
            )?,
            _ => {},
        }
    }
    Ok(())
}

fn plain(s: &str, p: &RunProps, budget: &mut Budget) -> Result<Vec<Block>> {
    let mut blocks = Vec::new();
    for paragraph in s.split('\n') {
        budget.reserve(&mut blocks, 1)?;
        let mut inlines = Vec::new();
        text_items(&mut inlines, paragraph, p, budget)?;
        blocks.push(Block::Paragraph(Paragraph {
            inlines,
            ..Default::default()
        }));
    }
    Ok(blocks)
}

/// The RTF reader keeps a note's first format and the changes to its font.
/// Interleave links at their native note offsets, including at a font change.
fn story_blocks(
    raw: &r::Tree<'_>,
    changes: &[(u32, u16)],
    text: &str,
    mut props: RunProps,
    links: Vec<(usize, Vec<Inline>)>,
    budget: &mut Budget,
) -> Result<Vec<Block>> {
    let mut changes = changes.iter().peekable();
    if changes.peek().is_none() && links.is_empty() {
        return plain(text, &props, budget);
    }
    let mut links = links.into_iter().peekable();
    let mut blocks = Vec::new();
    let mut start = 0;
    for part in text.split('\n') {
        let end = start + part.len();
        let mut inlines = Vec::new();
        loop {
            let stop = links.peek().map_or(end, |(at, _)| end.min(*at));
            while let Some(&(at, font)) = changes.next_if(|(at, _)| (*at as usize) <= stop) {
                text_items(&mut inlines, &text[start..at as usize], &props, budget)?;
                start = at as usize;
                let name = raw.font_table().get(font).map(|f| f.name.to_string());
                props.fonts.ascii.clone_from(&name);
                props.fonts.high_ansi = name;
            }
            text_items(&mut inlines, &text[start..stop], &props, budget)?;
            start = stop;
            let Some((_, items)) = links.next_if(|(at, _)| *at <= end) else {
                break;
            };
            budget.reserve(&mut inlines, items.len())?;
            inlines.extend(items);
        }
        budget.reserve(&mut blocks, 1)?;
        blocks.push(Block::Paragraph(Paragraph {
            inlines,
            ..Default::default()
        }));
        start = end + 1;
    }
    Ok(blocks)
}

fn field(
    index: usize,
    source: &litchi_rtf::Package,
    styles: &Styles,
    rec: &mut Recorder<'_>,
    depth: usize,
    budget: &mut Budget,
) -> Result<Vec<Inline>> {
    let raw = source.raw();
    let Some(f) = raw.fields().get(index) else {
        unsupported(rec, Category::Fields)?;
        return Ok(Vec::new());
    };
    let p = &if let Some(format) = raw.field_character_format(index) {
        audit_run(format, raw, Location::Document, None, rec)?;
        styles.run(format, raw)
    } else {
        RunProps::default()
    };
    let xml_character = |c: char| matches!(c,'\t'|'\r'|'\n'|' '..='\u{d7ff}'|'\u{e000}'..='\u{fffd}'|'\u{10000}'..='\u{10ffff}');
    if f.status != Default::default() {
        unsupported(rec, Category::Fields)?;
    }
    if f.shape_field().is_some() {
        rec.degraded(
            Category::Shapes,
            Location::Document,
            Reason::CachedValueOnly,
        )?;
    }
    let valid_code = f.instruction.chars().all(xml_character);
    let mut runs = source.hyperlink_visibility(index).peekable();
    let mut override_props = None;
    let mut cursor = 0;
    // Both field events and visibility ranges use offsets into the same
    // cache. A run can straddle a nested field or a drawing.
    let mut append = |out: &mut Vec<Inline>,
                      end: usize,
                      budget: &mut Budget,
                      rec: &mut Recorder<'_>|
     -> Result<()> {
        while cursor < end {
            while runs.peek().is_some_and(|(range, _)| range.end <= cursor) {
                runs.next();
            }
            let (stop, hide) = match runs.peek() {
                Some((range, hidden)) if range.start <= cursor => {
                    (end.min(range.end), Some(*hidden))
                },
                Some((range, _)) => (end.min(range.start), None),
                None => (end, None),
            };
            let Some(chunk) = f.result.get(cursor..stop) else {
                return unsupported(rec, Category::Fields);
            };
            let mut part = std::borrow::Cow::Borrowed(chunk);
            if !valid_code {
                part.to_mut().retain(xml_character);
            }
            let props = if hide.is_some() && hide != p.hidden {
                let changed = override_props.get_or_insert_with(|| p.clone());
                changed.hidden = hide;
                &*changed
            } else {
                p
            };
            text_items(out, &part, props, budget)?;
            cursor = stop;
        }
        Ok(())
    };
    if !valid_code {
        // Removing characters from an address could select another
        // destination. Keep only this field's cached display.
        let category = if f.hyperlink().is_some() {
            Category::Hyperlinks
        } else {
            Category::Fields
        };
        rec.degraded(category, Location::Document, Reason::CachedValueOnly)?;
        let mut items = Vec::new();
        append(&mut items, f.result.len(), budget, rec)?;
        return Ok(items);
    }
    let mut items = Vec::new();
    for item in [
        Inline::FieldBegin(p.clone()),
        Inline::FieldCode {
            code: f.instruction.to_string(),
            props: p.clone(),
        },
        Inline::FieldSeparator(p.clone()),
    ] {
        budget.push_inline(&mut items, item)?;
    }
    if depth >= 32 {
        unsupported(rec, Category::Fields)?;
        append(&mut items, f.result.len(), budget, rec)?;
    } else {
        for event in &f.result_events {
            let (position, inlines) = match event {
                r::StoryEvent::Field(nested) => (
                    nested.position,
                    field(nested.field_index, source, styles, rec, depth + 1, budget)?,
                ),
                r::StoryEvent::PageBreak(b) => {
                    budget.charge(size_of::<Inline>() + retained::run_heap(p))?;
                    (
                        b.position,
                        vec![Inline::Break {
                            kind: BreakKind::Page,
                            props: p.clone(),
                        }],
                    )
                },
                r::StoryEvent::Drawing(_) => {
                    unsupported(rec, Category::Shapes)?;
                    let Some((position, text)) = f.hyperlink_drawing(*event) else {
                        continue;
                    };
                    let mut label = Vec::new();
                    text_items(&mut label, text, p, budget)?;
                    (position, label)
                },
            };
            append(&mut items, position, budget, rec)?;
            budget.reserve(&mut items, inlines.len())?;
            items.extend(inlines);
        }
        append(&mut items, f.result.len(), budget, rec)?;
    }
    budget.push_inline(&mut items, Inline::FieldEnd(p.clone()))?;
    Ok(items)
}

pub(super) fn unsupported(rec: &mut Recorder<'_>, category: Category) -> Result<()> {
    rec.degraded(category, Location::Document, Reason::NotYetSupported)
}

/// Consecutive page breaks in one Word run sequence can collapse into a
/// single page. Terminate the paragraph at the break and retain an empty
/// paragraph for a final page. A leading break already has a boundary.
fn page_paragraphs(
    body: &mut Vec<Block>,
    mut para: Paragraph,
    section_start: usize,
    budget: &mut Budget,
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let page = |i: &Inline| matches!(i,Inline::Break{kind:BreakKind::Page,props} if props.revision.is_none());
    // Splitting a tracked break creates an untracked paragraph boundary
    // that survives rejection. Keep the range intact and flag the layout.
    for (index, item) in para.inlines.iter().enumerate() {
        if matches!(item, Inline::Break{kind:BreakKind::Page,props} if props.revision.is_some())
            && para.inlines.get(index + 1).is_none_or(|next| {
                matches!(
                    next,
                    Inline::Break {
                        kind: BreakKind::Page,
                        ..
                    }
                )
            })
        {
            rec.degraded(
                Category::TrackedChanges,
                Location::Document,
                Reason::Approximated,
            )?;
            break;
        }
    }
    let binary = target == FileFormat::Doc;
    let split_pages = match target {
        FileFormat::Doc => para.inlines.iter().any(page),
        FileFormat::Docx => {
            para.inlines.last().is_some_and(page)
                || para.inlines.windows(2).any(|pair| pair.iter().all(page))
        },
        _ => false,
    };
    if !split_pages {
        budget.reserve(body, 1)?;
        body.push(Block::Paragraph(para));
        return Ok(());
    }
    if binary {
        // DOC consumers paginate on the paragraph flag. Preserve visible
        // pagination and report the change from a manual break to a property.
        rec.degraded(
            Category::ParagraphFormatting,
            Location::Document,
            Reason::Approximated,
        )?;
    }
    let mut depth = 0usize;
    let items = std::mem::take(&mut para.inlines);
    for (index, item) in items.into_iter().enumerate() {
        match &item {
            Inline::FieldBegin(_) => depth += 1,
            Inline::FieldEnd(_) => depth = depth.saturating_sub(1),
            _ => {},
        }
        let split = depth == 0 && page(&item);
        if split
            && index == 0
            && body.len() > section_start
            && let Some(Block::Paragraph(previous)) = body.last_mut()
            && previous.mark.revision.is_none()
            && !previous.inlines.last().is_some_and(page)
        {
            if binary {
                para.props.page_break_before = Some(true);
            } else {
                budget.reserve(&mut previous.inlines, 1)?;
                previous.inlines.push(item);
            }
            continue;
        }
        if !split || !binary {
            budget.reserve(&mut para.inlines, 1)?;
            para.inlines.push(item);
        }
        if split {
            budget.reserve(body, 1)?;
            budget.charge(retained::para_heap(&para.props))?;
            let mut continued = Paragraph {
                props: para.props.clone(),
                mark: std::mem::take(&mut para.mark),
                ..Default::default()
            };
            if let Some(list) = &mut continued.props.numbering {
                list.instance = None;
            }
            continued.props.page_break_before = binary.then_some(true);
            body.push(Block::Paragraph(para));
            para = continued;
        }
    }
    budget.reserve(body, 1)?;
    body.push(Block::Paragraph(para));
    Ok(())
}

pub(super) fn lower(
    source: &litchi_rtf::Package,
    rec: &mut Recorder<'_>,
    target: FileFormat,
) -> Result<Composition> {
    let raw = source.raw();
    let budget = &mut Budget::new(FileFormat::Rtf);
    let estimate = raw
        .blocks()
        .len()
        .saturating_mul(size_of::<Inline>())
        .saturating_add(source.paragraph_count().saturating_mul(size_of::<Block>()))
        .saturating_add(table_model_bytes(source.tables()))
        .saturating_add(source.body().len());
    let maximum = litchi_rtf::read::SourceLimits::DEFAULT_MAX_DECOMPRESSED_BYTES;
    if estimate > maximum {
        return Err(crate::Error::read(
            FileFormat::Rtf,
            litchi_rtf::Error::LimitExceeded {
                resource: "Word composition bytes",
                observed: estimate,
                limit: maximum,
            },
        ));
    }
    if let Some(warning) = source.deletion_warning() {
        rec.degraded(
            Category::TrackedChanges,
            Location::Document,
            Reason::UnresolvedDeletion { warning },
        )?;
    }
    if source.has_formatted_cell_text() || source.has_flattened_story_formatting() {
        unsupported(rec, Category::CharacterFormatting)?;
    }
    if source.has_discarded_field_result_controls() {
        unsupported(rec, Category::Fields)?;
    }
    if source.has_flattened_story_paragraphs() {
        unsupported(rec, Category::ParagraphFormatting)?;
    }
    let info = source.info();
    if !raw.user_properties().is_empty()
        || (info.document_comment.is_some()
            && info.comment.is_some()
            && info.document_comment != info.comment)
    {
        unsupported(rec, Category::Metadata)?;
    }
    let metadata = Metadata {
        title: info.title.as_deref().map(str::to_owned),
        subject: info.subject.as_deref().map(str::to_owned),
        author: info.author.as_deref().map(str::to_owned),
        last_modified_by: info.operator.as_deref().map(str::to_owned),
        company: info.company.as_deref().map(str::to_owned),
        manager: info.manager.as_deref().map(str::to_owned),
        category: info.category.as_deref().map(str::to_owned),
        description: info
            .document_comment
            .as_deref()
            .or(info.comment.as_deref())
            .map(str::to_owned),
        application: raw.generator().map(|v| v.value.to_string()),
        identifier: info.id.map(|v| v.to_string()),
        keywords: info
            .keywords
            .as_deref()
            .map(litchi_core::metadata::keywords::split)
            .unwrap_or_default(),
        revision: info.version.map(|v| v.to_string()),
        version: info.revision.map(|v| v.to_string()),
        created: info_time(info.creation_timestamp.as_ref(), rec)?,
        modified: info_time(info.revision_timestamp.as_ref(), rec)?,
        last_printed: info_time(info.print_timestamp.as_ref(), rec)?,
        last_backup: info_time(info.backup_timestamp.as_ref(), rec)?,
        page_count: info.pages,
        word_count: info.words,
        character_count: info.characters,
        character_count_with_spaces: info.characters_with_spaces,
        hyperlink_base: info.hyperlink_base.as_deref().map(str::to_owned),
        editing_time_minutes: info.editing_time,
        ..Default::default()
    };
    budget.charge(retained::metadata_bytes(&metadata))?;
    let mut doc = Document {
        metadata,
        ..Default::default()
    };
    doc.settings.default_tab_stop = raw
        .default_tab_width_twips()
        .and_then(|v| v.try_into().ok());
    let security = raw.protection();
    if security.is_protected() {
        doc.settings.protection = if security.forms == Some(true) {
            Some(Protection::Forms)
        } else if security.annotations == Some(true) {
            Some(Protection::Comments)
        } else if security.revisions == Some(true) {
            Some(Protection::TrackedChanges)
        } else {
            Some(Protection::ReadOnly)
        };
        if security.password_hash.is_some() || security.password_hash_data.is_some() {
            unsupported(rec, Category::Protection)?;
        }
    }
    let mut styles = Styles::default();
    let mut extra = CompositionResources::default();
    resources(source, &mut styles, &mut doc, &mut extra, rec, budget)?;
    let default = raw.default_formatting();
    let mut formatting = default
        .character()
        .map(|c| c.formatting)
        .unwrap_or_default();
    if let Some(primary) = default.fonts.primary {
        formatting.font_ref = primary;
    }
    doc.defaults.run = styles.run(&formatting, raw);
    let lang = raw.language_defaults();
    doc.defaults.run.language.latin = doc
        .defaults
        .run
        .language
        .latin
        .or(lang.primary.map(|id| id.value()));
    doc.defaults.run.language.east_asia = doc
        .defaults
        .run
        .language
        .east_asia
        .or(lang.east_asian.map(|id| id.value()));
    doc.defaults.run.language.bidi = doc
        .defaults
        .run
        .language
        .bidi
        .or(lang.complex_script.map(|id| id.value()));
    let font = |id: Option<u16>| raw.font_table().get(id?).map(|f| f.name.to_string());
    if let Some(c) = default.character() {
        if let Some(name) = font(c.low_ansi_font) {
            doc.defaults.run.fonts.ascii = Some(name);
        }
        if let Some(name) = font(c.high_ansi_font) {
            doc.defaults.run.fonts.high_ansi = Some(name);
        }
        doc.defaults.run.fonts.east_asia = font(c.double_byte_font);
    }
    if let Some(name) = font(default.fonts.associated) {
        doc.defaults.run.fonts.complex_script = Some(name);
    }
    doc.defaults.paragraph = default
        .paragraph()
        .map(|p| styles.paragraph(&p.paragraph, raw))
        .unwrap_or_else(|| styles.paragraph(&r::Paragraph::default(), raw));
    budget.charge(
        retained::run_heap(&doc.defaults.run) + retained::para_heap(&doc.defaults.paragraph),
    )?;
    // Family-specific model tables own the payloads; the story event list
    // supplies their relative order, including events of zero text width.
    use r::BodyStoryEvent as E;
    #[derive(Clone, Copy, PartialEq, Eq, Hash)]
    enum Anchor {
        Equation,
        Field,
        Note,
        CommentStart,
        CommentEnd,
        BookmarkStart,
        BookmarkEnd,
        Shape,
        TextBox,
        Picture,
        RevisionStart,
        RevisionEnd,
        Deletion,
    }
    let mut orders = HashMap::new();
    for (ordinal, event) in raw.body_story_events().iter().enumerate() {
        let key = match *event {
            E::MathZone(i) => (Anchor::Equation, i),
            E::Field(i) => (Anchor::Field, i),
            E::Note(i) => (Anchor::Note, i),
            E::AnnotationStart(i) => (Anchor::CommentStart, i),
            E::AnnotationEnd(i) => (Anchor::CommentEnd, i),
            E::BookmarkStart(i) => (Anchor::BookmarkStart, i),
            E::BookmarkEnd(i) => (Anchor::BookmarkEnd, i),
            E::Drawing(r::StoryDrawing::Shape(i)) => (Anchor::Shape, i),
            E::LegacyTextBox(i) => (Anchor::TextBox, i),
            E::PictureCompatibility(i) => {
                let Some(record) = raw.picture_compatibility_records().get(i) else {
                    continue;
                };
                (Anchor::Picture, record.picture_index)
            },
            E::RevisionStart(i) => (Anchor::RevisionStart, i),
            E::RevisionEnd(i) => (Anchor::RevisionEnd, i),
            E::RevisionDeletion(i) => (Anchor::Deletion, i),
            _ => continue,
        };
        budget.insert(&mut orders, key, (ordinal, usize::MAX))?;
    }
    let order = |key, index| {
        orders
            .get(&(key, index))
            .copied()
            .unwrap_or((usize::MAX, usize::MAX))
    };
    let mut events = Vec::new();
    let mut stories = stories::collect(
        source,
        target,
        &mut events,
        &|zone| order(Anchor::Equation, zone),
        &mut doc.images,
        rec,
        budget,
    )?;
    audit_source(source, rec)?;
    let p = RunProps::default();
    // An explicit left alignment is needed only if the Word paragraph would
    // otherwise inherit a different alignment in an unstyled table cell.
    let explicit_left = doc
        .styles
        .iter()
        .find(|s| s.is_default && s.kind == StyleKind::Paragraph)
        .and_then(|s| s.paragraph.alignment)
        .or(doc.defaults.paragraph.alignment)
        .is_some_and(|alignment| alignment != Alignment::Left);
    for (i, t) in source.tables().iter().enumerate() {
        let Some(at) = source.table_body_offset(i) else {
            // A secondary story retains its own cell text.
            continue;
        };
        push_event(
            &mut events,
            (
                (at, source.table_body_order(i).unwrap_or_default()),
                Event::Table(table(
                    t,
                    source,
                    &styles,
                    explicit_left,
                    rec,
                    budget,
                    (
                        stories.has_cells().then_some((i, &mut stories)),
                        &mut doc.images,
                        target,
                    ),
                )?),
            ),
            budget,
        )?;
    }
    let mut wrappers = raw.picture_compatibility_records().iter().peekable();
    for (i, pic) in source.pictures().iter().enumerate() {
        let wrapper = wrappers.next_if(|record| record.picture_index == i);
        if source.picture_is_alternate(i) {
            continue;
        }
        if source.cell_picture_order(i).is_some() {
            // A stray table flag need not lead to a cell. A wrapper
            // still has its original main-story position in that case.
            if raw.unplaced_cell_pictures().binary_search(&i).is_err() {
                continue;
            }
            if wrapper.is_none() {
                rec.dropped(
                    Category::Images,
                    Location::Image { index: i },
                    Reason::StoryPicture {
                        message: "A picture was left out because its table cell has no location.",
                    },
                )?;
                continue;
            }
        }
        let at = wrapper
            .map(|r| r.position)
            .or_else(|| source.picture_body_offset(i));
        let Some(at) = at else {
            unsupported(rec, Category::Images)?;
            continue;
        };
        let Some(picture) = picture::collect(pic, &mut doc.images, target, rec, budget)? else {
            continue;
        };
        push_event(
            &mut events,
            (
                (
                    at,
                    source
                        .picture_body_order(i)
                        .unwrap_or_else(|| order(Anchor::Picture, i)),
                ),
                Event::Inline(picture.inline()),
            ),
            budget,
        )?;
    }
    for (idx, a) in source.annotations().iter().enumerate() {
        budget.reserve(&mut doc.comments, 1)?;
        budget.charge(a.author.len() + a.initials.len())?;
        let mut additions = Vec::new();
        stories
            .story(Owner::Comment(idx))
            .append(0, &mut additions, budget)?;
        doc.comments.push(Comment {
            author: a.author.to_string(),
            initials: a.initials.to_string(),
            date: packed_date(a.date.as_deref(), rec, Category::Comments)?,
            blocks: story_blocks(raw, &[], &a.text, p.clone(), additions, budget)?,
        });
        if a.has_reference || a.position != a.range_end {
            push_event(
                &mut events,
                (
                    (a.position, order(Anchor::CommentStart, idx)),
                    Event::Inline(Inline::CommentStart { index: idx }),
                ),
                budget,
            )?;
            push_event(
                &mut events,
                (
                    (a.range_end, order(Anchor::CommentEnd, idx)),
                    Event::Inline(Inline::CommentEnd { index: idx }),
                ),
                budget,
            )?;
        }
        push_event(
            &mut events,
            (
                (a.range_end, order(Anchor::CommentEnd, idx)),
                Event::Inline(Inline::CommentReference {
                    index: idx,
                    props: p.clone(),
                }),
            ),
            budget,
        )?;
        if !a.story_events.is_empty()
            || a.parent_id.is_some()
            || a.icon.is_some()
            || a.time.is_some()
        {
            unsupported(rec, Category::Comments)?;
        }
    }
    // Several notes can force the text onto a different page when a
    // consumer synthesizes spacing for the footnote area.
    if source.notes().len() > 1 {
        rec.degraded(
            Category::FootnotesEndnotes,
            Location::Document,
            Reason::Approximated,
        )?;
    }
    for (note_index, (note, in_body)) in raw.notes_with_placement().into_iter().enumerate() {
        let (kind, notes) = if note.is_footnote {
            (NoteKind::Footnote, &mut doc.footnotes)
        } else {
            if target == FileFormat::Docx {
                // RTF readers can start the endnote area on a new page.
                // The DOCX endnote collection does not carry that boundary.
                rec.degraded(
                    Category::FootnotesEndnotes,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
            (NoteKind::Endnote, &mut doc.endnotes)
        };
        budget.reserve(notes, 1)?;
        let index = notes.len();
        let at = Location::Note {
            story: if note.is_footnote {
                Story::Footnote
            } else {
                Story::Endnote
            },
            index,
        };
        if !in_body {
            // The RTF reader gives only the preceding body offset for a
            // reference inside a cell or a field result.
            rec.degraded(Category::FootnotesEndnotes, at, Reason::Approximated)?;
        }
        audit_run(&note.formatting, raw, at, None, rec)?;
        if raw
            .note_font_changes(note_index)
            .iter()
            .any(|&(_, id)| raw.font_table().get(id).is_none())
        {
            rec.degraded(Category::Fonts, at, Reason::UnreadableSource)?;
        }
        let mut links = Vec::new();
        let mut items = stories.story(Owner::Text(stories::Story::Note(note_index)));
        let mut unmapped = note.story_events.len();
        for (n, event) in note.story_events.iter().enumerate() {
            items.append(n, &mut links, budget)?;
            if let r::StoryEvent::Field(f) = event
                && source
                    .fields()
                    .get(f.field_index)
                    .is_some_and(|field| field.field_type == r::FieldType::Hyperlink)
                && note.content.is_char_boundary(f.position)
            {
                unmapped -= 1;
                budget.reserve(&mut links, 1)?;
                links.push((
                    f.position,
                    field(f.field_index, source, &styles, rec, 0, budget)?,
                ));
            }
        }
        items.append(note.story_events.len(), &mut links, budget)?;
        if unmapped != 0 {
            unsupported(rec, Category::FootnotesEndnotes)?;
        }
        let mut blocks = story_blocks(
            raw,
            raw.note_font_changes(note_index),
            &note.content,
            styles.run(&note.formatting, raw),
            links,
            budget,
        )?;
        if let Some(Block::Paragraph(para)) = blocks.first_mut() {
            budget.reserve(&mut para.inlines, 1)?;
            para.inlines.insert(
                0,
                Inline::NoteMark {
                    kind,
                    props: p.clone(),
                },
            );
        }
        if !raw.note_line_breaks(note_index).is_empty() {
            unsupported(rec, Category::ParagraphFormatting)?;
        }
        notes.push(Note { blocks });
        push_event(
            &mut events,
            (
                (note.position, order(Anchor::Note, note_index)),
                Event::Inline(Inline::NoteReference {
                    kind,
                    index,
                    props: p.clone(),
                }),
            ),
            budget,
        )?;
    }
    for (id, b) in raw.bookmarks().bookmarks().iter().enumerate() {
        push_event(
            &mut events,
            (
                (b.position, order(Anchor::BookmarkStart, id)),
                Event::Inline(Inline::BookmarkStart {
                    id: id as u32,
                    name: b.name.to_string(),
                }),
            ),
            budget,
        )?;
        push_event(
            &mut events,
            (
                (
                    b.position.saturating_add(b.content.len()),
                    order(Anchor::BookmarkEnd, id),
                ),
                Event::Inline(Inline::BookmarkEnd { id: id as u32 }),
            ),
            budget,
        )?;
    }
    for (index, f) in source
        .fields()
        .iter()
        .enumerate()
        .filter(|(_, f)| f.owner == r::FieldOwner::Body)
    {
        for i in field(index, source, &styles, rec, 0, budget)? {
            budget.reserve(&mut events, 1)?;
            events.push(((f.position, order(Anchor::Field, index)), Event::Inline(i)));
        }
    }
    for (shape_index, shape) in source.shapes().iter().enumerate() {
        unsupported(rec, Category::Shapes)?;
        let mut pictures = stories.story(Owner::TextBox(Some(shape_index)));
        if pictures.has_items() {
            pictures.text_box(
                &shape.text,
                (shape.position, order(Anchor::Shape, shape_index)),
                &mut events,
                rec,
                budget,
            )?;
        } else if !shape.text.is_empty() {
            push_event(
                &mut events,
                (
                    (shape.position, order(Anchor::Shape, shape_index)),
                    Event::Inline(Inline::TextBox {
                        text: shape.text.to_string(),
                        floating: None,
                        props: p.clone(),
                    }),
                ),
                budget,
            )?;
        }
    }
    for (shape_index, shape) in raw.legacy_text_boxes().iter().enumerate() {
        unsupported(rec, Category::Shapes)?;
        push_event(
            &mut events,
            (
                (shape.position, order(Anchor::TextBox, shape_index)),
                Event::Inline(Inline::TextBox {
                    text: shape.text.to_string(),
                    floating: None,
                    props: p.clone(),
                }),
            ),
            budget,
        )?;
    }
    let mut breaks = raw.deleted_breaks().iter().copied().peekable();
    for (index, change) in source.revisions().iter().enumerate() {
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
            date: packed_date(change.date.as_deref(), rec, Category::TrackedChanges)?,
        };
        if kind == RevisionKind::Deleted && change.position == change.range_end {
            let mut start = 0;
            let mut props = RunProps::default();
            for (end, next) in source
                .deleted_character_formats(index)
                .map(|(at, f)| (at, Some(f)))
                .chain(std::iter::once((change.content.len(), None)))
            {
                // A deletion occupies one main-story position. Merge its
                // character runs and manual breaks in deletion coordinates.
                loop {
                    let boundary =
                        breaks.next_if(|&(_, owner, offset)| owner == index && offset <= end);
                    let stop = boundary.map_or(end, |(_, _, offset)| offset);
                    if let Some(text) = change.content.get(start..stop).filter(|s| !s.is_empty()) {
                        props.revision = Some(revision.clone());
                        push_event(
                            &mut events,
                            (
                                (change.position, order(Anchor::Deletion, index)),
                                Event::Inline(Inline::Text {
                                    text: text.to_owned(),
                                    props: props.clone(),
                                }),
                            ),
                            budget,
                        )?;
                    }
                    let Some((ordinal, _, _)) = boundary else {
                        break;
                    };
                    let kind = match raw.body_story_events().get(ordinal) {
                        Some(E::PageBreak(_)) => BreakKind::Page,
                        Some(E::ColumnBreak(_)) => BreakKind::Column,
                        _ => {
                            unsupported(rec, Category::TrackedChanges)?;
                            continue;
                        },
                    };
                    props.revision = Some(revision.clone());
                    push_event(
                        &mut events,
                        (
                            (change.position, order(Anchor::Deletion, index)),
                            Event::Inline(Inline::Break {
                                kind,
                                props: props.clone(),
                            }),
                        ),
                        budget,
                    )?;
                    start = stop;
                }
                if let Some(f) = next {
                    audit_run(f, raw, Location::Document, None, rec)?;
                    props = styles.run(f, raw).minus(&doc.defaults.run);
                }
                start = end;
            }
        } else {
            push_event(
                &mut events,
                (
                    (change.position, order(Anchor::RevisionStart, index)),
                    Event::Revision(Some(revision)),
                ),
                budget,
            )?;
            push_event(
                &mut events,
                (
                    (change.range_end, order(Anchor::RevisionEnd, index)),
                    Event::Revision(None),
                ),
                budget,
            )?;
        }
    }
    let mut deleted = raw.deleted_breaks().iter().peekable();
    for (ordinal, e) in raw.body_story_events().iter().enumerate() {
        if deleted.next_if(|b| b.0 == ordinal).is_some() {
            continue;
        }
        let rank = (ordinal, usize::MAX);
        match e {
            E::PageBreak(b) => push_event(
                &mut events,
                (
                    (b.position, rank),
                    Event::Inline(Inline::Break {
                        kind: BreakKind::Page,
                        props: p.clone(),
                    }),
                ),
                budget,
            )?,
            E::ColumnBreak(b) => push_event(
                &mut events,
                (
                    (b.position, rank),
                    Event::Inline(Inline::Break {
                        kind: BreakKind::Column,
                        props: p.clone(),
                    }),
                ),
                budget,
            )?,
            E::SectionBreak(b) => push_event(
                &mut events,
                ((b.position, rank), Event::Section(b.next_section)),
                budget,
            )?,
            E::Object(_) => rec.dropped(
                Category::EmbeddedObjects,
                Location::Document,
                Reason::NotYetSupported,
            )?,
            E::Drawing(r::StoryDrawing::ShapeGroup(_)) | E::LegacyDrawing(_) => {
                unsupported(rec, Category::Shapes)?
            },
            E::FormFieldStart(i) => {
                unsupported(rec, Category::Controls)?;
                if let Some(f) = raw.form_fields().get(*i) {
                    let code = match f.field_type {
                        r::FormFieldType::Text => "FORMTEXT",
                        r::FormFieldType::CheckBox => "FORMCHECKBOX",
                        r::FormFieldType::DropDown => "FORMDROPDOWN",
                    };
                    for inline in [
                        Inline::FieldBegin(p.clone()),
                        Inline::FieldCode {
                            code: code.to_owned(),
                            props: p.clone(),
                        },
                        Inline::FieldSeparator(p.clone()),
                    ] {
                        push_event(
                            &mut events,
                            ((f.position, rank), Event::Inline(inline)),
                            budget,
                        )?;
                    }
                }
            },
            E::FormFieldEnd(i) => {
                if let Some(f) = raw.form_fields().get(*i) {
                    push_event(
                        &mut events,
                        (
                            (f.range_end, rank),
                            Event::Inline(Inline::FieldEnd(p.clone())),
                        ),
                        budget,
                    )?;
                }
            },
            E::NavigationEntry(_) => unsupported(rec, Category::Fields)?,
            E::MoveBookmarkStart(_) => unsupported(rec, Category::TrackedChanges)?,
            E::CustomXmlOpen(_) | E::SmartTagOpen(_) => unsupported(rec, Category::CustomXml)?,
            E::ProtectionRangeStart(_) | E::EditableRegionStart(_) => {
                unsupported(rec, Category::Protection)?
            },
            _ => {},
        }
    }
    for _ in source.opaque() {
        rec.dropped(Category::Other, Location::Document, Reason::NotYetSupported)?;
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
    // Table events already carry their source positions.
    for (index, para) in raw.iter_paragraphs().enumerate() {
        // Raw blocks include a separate paragraph terminator with the final
        // run's formatting. Audit only the text spans that are projected.
        let location = Location::Paragraph {
            story: Story::Main,
            index,
        };
        audit_paragraph(&para.properties, location, rec)?;
        let mut previous = None;
        for run in &para.runs {
            if previous != Some(&run.formatting) {
                audit_run(&run.formatting, raw, location, previous, rec)?;
                previous = Some(&run.formatting);
            }
        }
        let mut paragraph = Paragraph {
            props: styles
                .paragraph_of_text(&para.properties, raw)
                .minus(&doc.defaults.paragraph),
            ..Default::default()
        };
        if paragraph.props.bidi == Some(true) && paragraph.props.alignment.is_none() {
            // An explicit logical start must survive a different style's alignment.
            paragraph.props.alignment = Some(Alignment::Left);
        }
        budget.charge(retained::para_heap(&paragraph.props))?;
        let mut separated = false;
        // The paragraph-end sentinel visits events at the end of the last run,
        // including on empty paragraphs.
        for run in para.runs.iter().map(Some).chain(std::iter::once(None)) {
            let (s, mut props) = run.map_or_else(
                || ("", RunProps::default()),
                |r| {
                    let mut resolved = styles.run(&r.formatting, raw);
                    // Without a foreground selector RTF body text uses
                    // automatic black, even when entry zero is concrete.
                    // Keep the ordinary automatic-table representation.
                    if r.formatting.color_ref == 0
                        && resolved.color.flatten().is_some()
                        && !source.body_selects_color_zero(position)
                    {
                        resolved.color = Some(Some(litchi_core::RGBColor::new(0, 0, 0)));
                    }
                    (
                        r.text(),
                        super::format::direct_run(resolved, paragraph.props.style, &doc),
                    )
                },
            );
            let end = position + s.len();
            let mut from = 0;
            while events.front().is_some_and(|((at, _), _)| *at <= end) {
                let Some(((at, _), event)) = events.pop_front() else {
                    break;
                };
                let to = at.saturating_sub(position);
                if let Some(part) = s.get(from..to) {
                    props.revision = revision.clone();
                    text_items(&mut paragraph.inlines, part, &props, budget)?;
                    from = to;
                } else {
                    unsupported(rec, Category::Text)?;
                }
                match event {
                    Event::Inline(mut i) => {
                        crate::word::revision::own_event(&mut i, revision.as_ref(), budget)?;
                        budget.reserve(&mut paragraph.inlines, 1)?;
                        paragraph.inlines.push(i);
                    },
                    Event::Table(t) => {
                        if !paragraph.inlines.is_empty() {
                            budget.reserve(&mut doc.body, 1)?;
                            doc.body
                                .push(Block::Paragraph(std::mem::take(&mut paragraph)));
                        }
                        budget.reserve(&mut doc.body, 1)?;
                        doc.body.push(Block::Table(t));
                        separated = !para.runs.is_empty();
                    },
                    Event::Section(next) => {
                        if matches!(
                            paragraph.inlines.last(),
                            Some(Inline::Break {
                                kind: BreakKind::Page,
                                ..
                            })
                        ) {
                            rec.degraded(
                                Category::ParagraphFormatting,
                                Location::Document,
                                Reason::Approximated,
                            )?;
                        }
                        if !paragraph.inlines.is_empty() {
                            budget.reserve(&mut doc.body, 1)?;
                            doc.body
                                .push(Block::Paragraph(std::mem::take(&mut paragraph)));
                        }
                        budget.reserve(&mut sections, 1)?;
                        sections.push((doc.body.len(), current_section));

                        current_section = next.or(current_section);
                        separated = true;
                    },
                    Event::Revision(v) => revision = v,
                }
            }
            props.revision = revision.clone();
            text_items(&mut paragraph.inlines, &s[from..], &props, budget)?;
            position = end;
        }
        if !separated || !paragraph.inlines.is_empty() {
            crate::word::revision::finish(&mut paragraph, revision.as_ref(), budget, rec)?;
            page_paragraphs(
                &mut doc.body,
                paragraph,
                sections.last().map_or(0, |v| v.0),
                budget,
                target,
                rec,
            )?;
        }
        position = position.saturating_add(1);
    }
    // A table-only document or a zero-width story may have no retained text.
    let mut tail = Paragraph::default();
    for (_, e) in events {
        match e {
            Event::Inline(mut i) => {
                crate::word::revision::own_event(&mut i, revision.as_ref(), budget)?;
                budget.reserve(&mut tail.inlines, 1)?;
                tail.inlines.push(i);
            },
            Event::Table(t) => {
                if !tail.inlines.is_empty() {
                    budget.reserve(&mut doc.body, 1)?;
                    doc.body.push(Block::Paragraph(std::mem::take(&mut tail)));
                }
                budget.reserve(&mut doc.body, 1)?;
                doc.body.push(Block::Table(t));
            },
            Event::Section(next) => {
                budget.reserve(&mut sections, 1)?;
                sections.push((doc.body.len(), current_section));

                current_section = next.or(current_section);
            },
            Event::Revision(owner) => revision = owner,
        }
    }
    if !tail.inlines.is_empty() {
        crate::word::revision::finish(&mut tail, revision.as_ref(), budget, rec)?;
        page_paragraphs(
            &mut doc.body,
            tail,
            sections.last().map_or(0, |v| v.0),
            budget,
            target,
            rec,
        )?;
    }
    budget.reserve(&mut sections, 1)?;
    sections.push((doc.body.len(), current_section));
    let mut preceding = 0;
    let mut nonempty = Vec::new();
    budget.reserve(&mut nonempty, sections.len())?;
    for (end, section) in sections {
        if end > preceding || doc.body.is_empty() && nonempty.is_empty() {
            nonempty.push((end, section));
            preceding = end;
        } else {
            unsupported(rec, Category::Sections)?;
        }
    }
    doc.settings.even_and_odd_headers = raw.print_layout_settings().facing_pages;
    let sections = nonempty;
    for (end, index) in sections {
        let mut section = Section {
            end,
            props: SectionProps::default(),
            headers: Default::default(),
            footers: Default::default(),
        };
        if let Some(i) = index
            && let Some(s) = source.sections().get(i)
        {
            section_props(
                s,
                &mut section,
                source,
                &styles,
                rec,
                budget,
                (i, &mut stories),
            )?;
            // Word-compatible import uses one inch for omitted horizontal
            // margins. An explicit 1.25 inches equals the native parser
            // fallback, so preserve control presence separately.
            let (left, right) = raw.explicit_horizontal_margins(i);
            if !left {
                section.props.margin_left = 1440;
            }
            if !right {
                section.props.margin_right = 1440;
            }
            if s.properties.page_width <= 0
                || s.properties.page_height <= 0
                || section
                    .props
                    .margin_left
                    .saturating_add(section.props.margin_right)
                    >= section.props.page_width
            {
                rec.degraded(Category::Sections, Location::Document, Reason::Approximated)?;
            }
        }
        budget.reserve(&mut doc.sections, 1)?;
        budget.charge(section.props.columns.explicit.capacity() * size_of::<(u32, u32)>())?;
        doc.sections.push(section);
    }
    stories.finish(source, rec)?;
    Ok((doc, extra))
}

fn packed_date(
    value: Option<&str>,
    rec: &mut Recorder<'_>,
    category: Category,
) -> Result<Option<CommentDate>> {
    let Some(s) = value else { return Ok(None) };
    if let Ok(packed) = s.parse::<i32>() {
        let d = packed as u32;
        let date = CommentDate {
            year: ((d >> 20) & 511) as u16 + 1900,
            month: ((d >> 16) & 15) as u8,
            day: ((d >> 11) & 31) as u8,
            hour: ((d >> 6) & 31) as u8,
            minute: (d & 63) as u8,
        };
        if (litchi_rtf::metadata::Timestamp {
            year: Some(i32::from(date.year)),
            month: Some(i32::from(date.month)),
            day: Some(i32::from(date.day)),
            hour: Some(i32::from(date.hour)),
            minute: Some(i32::from(date.minute)),
            second: None,
        })
        .is_valid()
        {
            return Ok(Some(date));
        }
    }
    rec.degraded(category, Location::Document, Reason::UnreadableSource)?;
    Ok(None)
}

fn resources(
    source: &litchi_rtf::Package,
    styles: &mut Styles,
    doc: &mut Document,
    extra: &mut CompositionResources,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
) -> Result<()> {
    use litchi_docx::font::{Charset, Family, Font, Pitch};
    for f in source.fonts().iter() {
        let Ok(mut face) = Font::new(f.name()) else {
            unsupported(rec, Category::Fonts)?;
            continue;
        };
        let family = match f.family() {
            r::FontFamily::Roman => Family::Roman,
            r::FontFamily::Swiss => Family::Swiss,
            r::FontFamily::Modern => Family::Modern,
            r::FontFamily::Decor => Family::Decorative,
            r::FontFamily::Script => Family::Script,
            r::FontFamily::Nil | r::FontFamily::Tech => Family::Auto,
        };
        let pitch = match f.pitch() {
            r::FontPitch::Default => Pitch::Default,
            r::FontPitch::Fixed => Pitch::Fixed,
            r::FontPitch::Variable => Pitch::Variable,
        };
        face = face.with_family(family).with_pitch(pitch);
        if let Some(c) = f.charset() {
            face = face.with_charset(Charset::from_legacy(c.id()));
        }
        if let Some(p) = f.panose() {
            face = face.with_panose(*p);
        }
        if let Some(alt) = f.alternate_name() {
            if let Ok(other) = face.clone().with_alt(alt) {
                face = other;
            } else {
                unsupported(rec, Category::Fonts)?;
            }
        }
        budget.font(&mut extra.font_faces, face, rec)?;
    }
    if let Some(styles) = source.raw().latent_styles() {
        budget.charge(size_of::<LatentStyles>())?;
        let mut exceptions = Vec::new();
        budget.reserve(&mut exceptions, styles.exceptions.len())?;
        for e in &styles.exceptions {
            budget.charge(e.name.len())?;
            exceptions.push((
                e.name.to_string(),
                LatentProperties {
                    locked: e.locked,
                    semi_hidden: e.semi_hidden,
                    unhide_when_used: e.unhide_when_used,
                    quick_format: e.quick_format,
                    priority: e.priority,
                },
            ));
        }
        extra.latent_styles = Some(Box::new(LatentStyles {
            count: styles.max_style_index,
            exceptions,
            defaults: LatentProperties {
                locked: styles.locked_default,
                semi_hidden: styles.semi_hidden_default,
                unhide_when_used: styles.unhide_when_used_default,
                quick_format: styles.quick_format_default,
                priority: styles.priority_default,
            },
        }));
    }
    let mut defs = HashMap::new();
    for l in source.lists() {
        let mut levels = Vec::new();
        budget.reserve(&mut levels, l.levels.len())?;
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
                run: item
                    .formatting
                    .as_deref()
                    .map_or_else(RunProps::default, |f| {
                        let plain = styles.run(&r::Formatting::default(), source.raw());
                        styles.run(f, source.raw()).minus(&plain)
                    }),
                paragraph: ParaProps {
                    indent_left: item.left_indent,
                    indent_first_line: item.first_line_indent,
                    tabs: item
                        .tabs
                        .iter()
                        .map(|&position| TabStop {
                            position,
                            alignment: TabAlignment::Left,
                            leader: TabLeader::None,
                        })
                        .collect(),
                    ..Default::default()
                },
            });
            if item.picture_index.is_some() {
                unsupported(rec, Category::Numbering)?;
            }
        }
        budget.insert(&mut defs, l.id, doc.numbering.definitions.len())?;
        budget.reserve(&mut doc.numbering.definitions, 1)?;
        budget.charge(
            l.name.len()
                + levels
                    .iter()
                    .map(|level| retained::level_bytes(level) - size_of::<ListLevel>())
                    .sum::<usize>(),
        )?;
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
            let mut starts = Vec::new();
            for level in &ov.levels {
                if let Some(start) = level.start_at.and_then(|v| u32::try_from(v).ok()) {
                    budget.reserve(&mut starts, 1)?;
                    starts.push((level.level, start));
                }
            }
            // The table repeats the last start of its levels here.
            if ov.levels.is_empty()
                && let Some(start) = ov.start_at_override
            {
                budget.reserve(&mut starts, 1)?;
                starts.push((0, start.max(0) as u32));
            }
            budget.insert(&mut styles.lists, ov.index, doc.numbering.instances.len())?;
            budget.reserve(&mut doc.numbering.instances, 1)?;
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
                budget.insert(&mut styles.paragraphs, s.id, i)?;
            },
            r::StyleType::Character => {
                budget.insert(&mut styles.characters, s.id, i)?;
            },
            _ => {},
        }
    }
    for (i, s) in source.styles().iter().enumerate() {
        if let Some(paragraph) = &s.paragraph {
            let props = styles.paragraph(paragraph, source.raw());
            let listed = props.numbering.is_some();
            if listed || props.borders != ParagraphBorders::default() {
                budget.insert(&mut styles.decorated, i, (props.borders, listed))?;
            }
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
        let mut style = Style {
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
                .map(|v| styles.paragraph(v, source.raw()))
                .unwrap_or_default(),
            table: None,
        };
        styles.switch_off(&mut style.paragraph, style.based_on);
        budget.reserve(&mut doc.styles, 1)?;
        budget.charge(retained::style_bytes(&style) - size_of::<Style>())?;
        doc.styles.push(style);
    }
    Ok(())
}

fn table_model_bytes(tables: &[litchi_rtf::table::Table<'_>]) -> usize {
    let mut bytes = 0usize;
    for table in tables {
        bytes = bytes.saturating_add(table.rows().len().saturating_mul(size_of::<Row>()));
        for cell in table.rows().iter().flat_map(|row| row.cells()) {
            let paragraphs = cell.paragraphs().len().max(1);
            // Each tab or break can split a text run into two inline items.
            let separators = cell
                .text()
                .bytes()
                .filter(|b| matches!(b, b'\t' | b'\r' | b'\n'))
                .count();
            let inlines = paragraphs
                .saturating_add(separators.saturating_mul(2))
                .saturating_add(cell.story_events().len());
            bytes = bytes
                .saturating_add(size_of::<Cell>())
                .saturating_add(paragraphs.saturating_mul(size_of::<Block>()))
                .saturating_add(inlines.saturating_mul(size_of::<Inline>()))
                .saturating_add(cell.text().len());
            for nested in cell.nested_tables() {
                bytes =
                    bytes.saturating_add(table_model_bytes(std::slice::from_ref(&nested.table)));
            }
        }
    }
    bytes
}

fn table(
    t: &litchi_rtf::table::Table<'_>,
    source: &litchi_rtf::Package,
    styles: &Styles,
    explicit_left: bool,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
    (mut items, images, target): (
        Option<(usize, &mut stories::Stories)>,
        &mut Vec<ImageData>,
        FileFormat,
    ),
) -> Result<Table> {
    use litchi_rtf::table::{CellStoryEvent, TableCellMergeRole as Merge};
    let mut table = crate::word::cells::table();
    // Word states the direction on the rows only.
    let direction = t
        .direction()
        .or_else(|| t.rows().first().and_then(|row| row.direction()));
    table.props.bidi_visual = direction == Some(r::TextDirection::RightToLeft);
    for (idx, row) in t.rows().iter().enumerate() {
        let style = table.props.style;
        let props = table_props::row(row, source.raw());
        if idx == 0 {
            table.props = TableProps {
                bidi_visual: table.props.bidi_visual,
                cell_margins: table.props.cell_margins,
                style,
                ..props
            };
        } else if (TableProps {
            bidi_visual: table.props.bidi_visual,
            cell_margins: table.props.cell_margins,
            style,
            ..props
        }) != table.props
        {
            rec.degraded(Category::Tables, Location::Document, Reason::Approximated)?;
        }
        if table_props::has_unmapped(row, direction) {
            unsupported(rec, Category::Tables)?;
        }
        budget.reserve(&mut table.rows, 1)?;
        let mut output = Row::default();
        budget.reserve(&mut output.cells, row.cells().len())?;
        output.props.header = row.layout().header;
        output.props.height = match row.geometry().height() {
            r::TableRowHeight::Automatic => None,
            r::TableRowHeight::Minimum(v) => Some(RowHeight::AtLeast(v)),
            r::TableRowHeight::Exact(v) => Some(RowHeight::Exact(v)),
        };
        output.props.cant_split = row.layout().keep_together;
        if let Some(style) = row.table_style() {
            table.props.style = source
                .styles()
                .iter()
                .position(|s| s.style_type == r::StyleType::Table && s.id == style);
        }
        let mut previous = row.geometry().left_edge_twips().unwrap_or(0);
        for (column, c) in row.cells().iter().enumerate() {
            let shade = c.shading();
            if *c.spacing() != Default::default()
                || c.preferred_width().is_some()
                || c.revision().is_some()
                || c.layout().hide_mark
                || c.borders().upper_left_to_lower_right.is_some()
                || c.borders().upper_right_to_lower_left.is_some()
                || shade.raw_amount.is_some()
                || shade.raw_nil
                || shade.pattern_index.is_some()
            {
                unsupported(rec, Category::Tables)?;
            }
            let right = c.right_boundary();
            let width = right.map(|x| x.saturating_sub(previous));
            if let Some(r) = right {
                previous = r;
            }
            if idx == 0 {
                budget.reserve(&mut table.grid, 1)?;
                table.grid.push(width.unwrap_or(1440));
            }
            if c.merge().horizontal == Some(Merge::Continuation)
                && let Some(prev) = output.cells.last_mut()
            {
                prev.props.grid_span = prev.props.grid_span.saturating_add(1);
                if !c.text().is_empty() {
                    let continued = plain(c.text(), &RunProps::default(), budget)?;
                    budget.reserve(&mut prev.blocks, continued.len())?;
                    prev.blocks.extend(continued);
                    unsupported(rec, Category::Merges)?;
                }
                continue;
            }
            let layout = c.layout();
            let props = CellProps {
                margins: table_props::cell_margins(row, c),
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
                borders: table_props::cell_borders(row, c, source.raw()),
                shading: table_props::cell_shading(c, source.raw()),
                text_direction: layout.text_flow.and_then(table_props::text_direction),
                fit_text: layout.fit_text,
                no_wrap: layout.no_wrap,
            };
            let mut blocks = Vec::new();
            budget.reserve(&mut blocks, c.paragraphs().len().max(1))?;
            let mut events = Vec::new();
            let mut items = items.as_mut().map(|(i, stories)| {
                stories.story(Owner::Text(stories::Story::Cell(*i, idx, column)))
            });
            let mut pictures = c.picture_references().iter().peekable();
            for n in 0..=c.story_events().len() {
                while let Some(pic) = pictures.peek() {
                    let Some((before, equations)) = source.cell_picture_order(pic.index) else {
                        break;
                    };
                    if before > n {
                        break;
                    }
                    if let Some(eq) = &mut items {
                        eq.cell(n, equations, &mut events, budget)?;
                    }
                    if !source.picture_is_alternate(pic.index)
                        && let Some(data) = source.pictures().get(pic.index)
                        && let Some(picture) = picture::collect(data, images, target, rec, budget)?
                    {
                        push_event(
                            &mut events,
                            (pic.position, Event::Inline(picture.inline())),
                            budget,
                        )?;
                    }
                    pictures.next();
                }
                if let Some(eq) = &mut items {
                    eq.cell(n, usize::MAX, &mut events, budget)?;
                }
                let Some(e) = c.story_events().get(n) else {
                    break;
                };
                match *e {
                    CellStoryEvent::NestedTable(i) => {
                        if let Some(v) = c.nested_tables().get(i) {
                            push_event(
                                &mut events,
                                (
                                    v.text_offset,
                                    Event::Table(self::table(
                                        &v.table,
                                        source,
                                        styles,
                                        explicit_left,
                                        rec,
                                        budget,
                                        (None, images, target),
                                    )?),
                                ),
                                budget,
                            )?;
                        }
                    },
                    CellStoryEvent::Field(f) => {
                        if f.field_index < source.fields().len() {
                            for i in field(f.field_index, source, styles, rec, 0, budget)? {
                                budget.reserve(&mut events, 1)?;
                                events.push((f.position, Event::Inline(i)));
                            }
                        }
                    },
                    CellStoryEvent::PageBreak(b) => push_event(
                        &mut events,
                        (
                            b.position,
                            Event::Inline(Inline::Break {
                                kind: BreakKind::Page,
                                props: RunProps::default(),
                            }),
                        ),
                        budget,
                    )?,
                    CellStoryEvent::ColumnBreak(b) => push_event(
                        &mut events,
                        (
                            b.position,
                            Event::Inline(Inline::Break {
                                kind: BreakKind::Column,
                                props: RunProps::default(),
                            }),
                        ),
                        budget,
                    )?,
                    _ => unsupported(rec, Category::Tables)?,
                }
            }
            let mut events = events.into_iter().peekable();
            for index in 0..c.paragraphs().len().max(1) {
                let source_para = c.paragraphs().get(index);
                let range = source_para.map_or(0..c.text().len(), |p| p.text_range());
                let mut p = Paragraph::default();
                if let Some(source_para) = source_para {
                    p.props.alignment = match source_para.alignment() {
                        r::Alignment::Left => explicit_left.then_some(Alignment::Left),
                        r::Alignment::Right => Some(Alignment::Right),
                        r::Alignment::Center => Some(Alignment::Center),
                        r::Alignment::Justify => Some(Alignment::Justify),
                    };
                    if source_para.has_additional_formatting() {
                        unsupported(rec, Category::ParagraphFormatting)?;
                    }
                }
                let mut cursor = range.start;
                while events.peek().is_some_and(|(at, _)| *at <= range.end) {
                    let Some((at, e)) = events.next() else {
                        break;
                    };
                    if let Some(s) = c.text().get(cursor..at) {
                        text_items(&mut p.inlines, s, &RunProps::default(), budget)?;
                        cursor = at;
                    }
                    match e {
                        Event::Inline(i) => {
                            budget.reserve(&mut p.inlines, 1)?;
                            p.inlines.push(i);
                        },
                        Event::Table(t) => {
                            if !p.inlines.is_empty() {
                                budget.reserve(&mut blocks, 1)?;
                                let continuation = Paragraph {
                                    props: p.props.clone(),
                                    ..Default::default()
                                };
                                blocks.push(Block::Paragraph(std::mem::replace(
                                    &mut p,
                                    continuation,
                                )));
                            }
                            budget.reserve(&mut blocks, 1)?;
                            blocks.push(Block::Table(t));
                        },
                        _ => {},
                    }
                }
                if let Some(s) = c.text().get(cursor..range.end) {
                    text_items(&mut p.inlines, s, &RunProps::default(), budget)?;
                }
                budget.reserve(&mut blocks, 1)?;
                blocks.push(Block::Paragraph(p));
            }
            output.cells.push(Cell { props, blocks });
        }
        table.rows.push(output);
    }
    crate::word::cells::check_widths(&table, rec)?;
    Ok(table)
}

fn section_props(
    s: &r::Section<'_>,
    out: &mut Section,
    source: &litchi_rtf::Package,
    styles: &Styles,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
    (index, stories): (usize, &mut stories::Stories),
) -> Result<()> {
    let raw = source.raw();
    let p = &s.properties;
    if p.note_options != Default::default() {
        unsupported(rec, Category::FootnotesEndnotes)?;
    }
    let default = r::SectionProperties::default();
    if p.section_style.is_some()
        || p.section_rsid.is_some()
        || p.rendering.is_some()
        || !p.balance_columns
        || page_numbers(p.page_number_format).is_none()
        || p.page_number_start != default.page_number_start
            && p.page_number_restart != Some(r::PageNumberRestart::Restart)
        || p.page_number_offset_x.is_some()
        || p.page_number_offset_y.is_some()
        || p.page_number_heading != default.page_number_heading
        || p.paper_source != default.paper_source
        || p.revision != default.revision
        || p.page_borders != default.page_borders
    {
        unsupported(rec, Category::Sections)?;
    }
    out.props = SectionProps {
        // A stored starting number can remain dormant across sections.
        page_number_start: match p.page_number_restart {
            Some(r::PageNumberRestart::Restart) => u32::try_from(p.page_number_start).ok(),
            _ => None,
        },
        vertical_align: match p.vertical_alignment {
            r::VerticalAlignment::Top => SectionVerticalAlign::Top,
            r::VerticalAlignment::Center => SectionVerticalAlign::Center,
            r::VerticalAlignment::Justify => SectionVerticalAlign::Justify,
            r::VerticalAlignment::Bottom => SectionVerticalAlign::Bottom,
        },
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
        page_number_format: page_numbers(p.page_number_format)
            .filter(|format| *format != NumberFormat::DECIMAL),
        line_numbering: p
            .line_numbering
            .increment
            .filter(|count| *count > 0)
            .map(|count_by| LineNumbering {
                count_by,
                start: p
                    .line_numbering
                    .start
                    .and_then(|start| u16::try_from(start).ok())
                    .unwrap_or(1),
                distance: p
                    .line_numbering
                    .distance
                    .and_then(|distance| u16::try_from(distance).ok())
                    .unwrap_or(0),
                restart: match p.line_numbering.restart {
                    Some(r::SectionLineNumberRestart::Section) => LineNumberRestart::EachSection,
                    Some(r::SectionLineNumberRestart::Continuous) => LineNumberRestart::Continuous,
                    Some(r::SectionLineNumberRestart::Page) | None => LineNumberRestart::EachPage,
                },
            }),
        line_pitch: p
            .document_grid
            .line_grid
            .and_then(|pitch| u32::try_from(pitch).ok()),
        document_grid: match p.document_grid.grid_type {
            Some(r::SectionDocumentGridType::LinesAndCharacters) => DocumentGrid::Lines,
            Some(r::SectionDocumentGridType::CharactersOnly) => DocumentGrid::LinesAndCharacters,
            Some(r::SectionDocumentGridType::SnapToGrid) => DocumentGrid::SnapToCharacters,
            Some(r::SectionDocumentGridType::Default) | None => DocumentGrid::None,
        },
        text_direction: None,
    };
    for (slot_index, hf) in s.headers_footers.iter().enumerate() {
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
        let mut cursor = 0usize;
        let mut additions = Vec::new();
        let mut items = stories.story(Owner::Text(stories::Story::HeaderFooter(index, slot_index)));
        for (n, e) in hf.story_events.iter().enumerate() {
            items.append(n, &mut additions, budget)?;
            budget.reserve(&mut additions, 1)?;
            match *e {
                r::StoryEvent::Field(f) => {
                    if f.field_index < raw.fields().len() {
                        additions.push((
                            f.position,
                            field(f.field_index, source, styles, rec, 0, budget)?,
                        ));
                    }
                },
                r::StoryEvent::PageBreak(b) => {
                    budget.charge(size_of::<Inline>())?;
                    additions.push((
                        b.position,
                        vec![Inline::Break {
                            kind: BreakKind::Page,
                            props: RunProps::default(),
                        }],
                    ));
                },
                r::StoryEvent::Drawing(_) => unsupported(rec, Category::Shapes)?,
            }
        }
        items.append(hf.story_events.len(), &mut additions, budget)?;
        let mut additions = additions.into_iter().peekable();
        for p in &hf.paragraphs {
            let props = styles.run(&p.formatting, raw);
            let mut inlines = Vec::new();
            let end = cursor + p.text.len();
            let mut from = 0usize;
            while additions.peek().is_some_and(|(at, _)| *at <= end) {
                let Some((at, items)) = additions.next() else {
                    break;
                };
                let to = at.saturating_sub(cursor);
                if let Some(text) = p.text.get(from..to) {
                    text_items(&mut inlines, text, &props, budget)?;
                    from = to;
                } else {
                    unsupported(rec, Category::HeadersFooters)?;
                }
                budget.reserve(&mut inlines, items.len())?;
                inlines.extend(items);
            }
            text_items(&mut inlines, &p.text[from..], &props, budget)?;
            let props = styles.paragraph_of_text(&p.paragraph, raw);
            budget.charge(retained::para_heap(&props))?;
            budget.reserve(&mut blocks, 1)?;
            blocks.push(Block::Paragraph(Paragraph {
                props,
                inlines,
                ..Default::default()
            }));
            cursor = end + 1;
        }
        let mut tail = Vec::new();
        for (_, items) in additions {
            budget.reserve(&mut tail, items.len())?;
            tail.extend(items);
        }
        if !tail.is_empty() {
            budget.reserve(&mut blocks, 1)?;
            blocks.push(Block::Paragraph(Paragraph {
                inlines: tail,
                ..Default::default()
            }));
        }
        *slot = Some(blocks);
    }
    Ok(())
}

fn info_time(
    value: Option<&litchi_rtf::metadata::Timestamp>,
    rec: &mut Recorder<'_>,
) -> Result<Option<litchi_core::metadata::Timestamp>> {
    let Some(value) = value else { return Ok(None) };
    let result = timestamp(value);
    if result.is_none() {
        rec.degraded(
            Category::Metadata,
            Location::Document,
            Reason::UnreadableSource,
        )?;
    }
    Ok(result)
}

fn timestamp(t: &litchi_rtf::metadata::Timestamp) -> Option<litchi_core::metadata::Timestamp> {
    if !t.is_valid() {
        return None;
    }
    litchi_core::metadata::Timestamp::parse(&format!(
        "{:04}-{:02}-{:02}T{:02}:{:02}:{:02}",
        t.year?,
        t.month?,
        t.day?,
        t.hour.unwrap_or(0),
        t.minute.unwrap_or(0),
        t.second.unwrap_or(0)
    ))
    .ok()
}

// The leaf retains many passive producer settings outside Word composition.
// Report these even when the surrounding paragraph and its text survive.
fn audit_source(source: &litchi_rtf::Package, rec: &mut Recorder<'_>) -> Result<()> {
    let t = source.raw();
    macro_rules! nondefault {
        ($category:expr,$($method:ident),+)=>{$(if *t.$method()!=Default::default(){unsupported(rec,$category)?;})+};
    }
    nondefault!(
        Category::Settings,
        review_display,
        kinsoku,
        save_preferences,
        file_settings,
        output_settings,
        rendering_settings,
        processing_settings,
        drawing_grid,
        theme_languages,
        xml_policies,
        embedding_policies,
        revision_policies,
        style_policies,
        style_restrictions,
        booklet_printing,
        privacy_policies,
        line_spacing_compatibility,
        east_asian_compatibility,
        table_layout_compatibility,
        legacy_layout_compatibility,
        asian_grid_compatibility,
        word_2003_compatibility
    );
    // Normal editor view and unrestricted UI feature selection are
    // passive preferences. All other view and compatibility flags still
    // require accounting, including visibility and zoom.
    let mut view = *t.document_view();
    if view.kind == Some(r::DocumentViewKind::Normal) {
        view.kind = None;
    }
    let mut compatibility = *t.compatibility_policy();
    if compatibility.feature_throttle == Some(r::DocumentFeatureThrottle::Unrestricted) {
        compatibility.feature_throttle = None;
    }
    if view != Default::default() || compatibility != Default::default() {
        unsupported(rec, Category::Settings)?;
    }
    let mut layout = *t.print_layout_settings();
    layout.facing_pages = false;
    // The reader copies the document gutter into the effective section
    // props. Only claim it when every section actually carries that value.
    if let Some(gutter) = layout.document_gutter_twips
        && !source.sections().is_empty()
        && source
            .sections()
            .iter()
            .all(|s| u32::try_from(s.properties.margin_gutter) == Ok(gutter))
    {
        layout.document_gutter_twips = None;
    }
    if layout != Default::default() {
        unsupported(rec, Category::Settings)?;
    }
    let mut notes = *t.note_options();
    if notes.footnote_placement == Some(r::NotePlacement::BottomOfPage) {
        notes.footnote_placement = None;
    }
    if let Some(kinds) = notes.present_kinds {
        let foot = source.notes().iter().any(|n| n.is_footnote);
        let end = source.notes().iter().any(|n| !n.is_footnote);
        if matches!(
            (kinds, foot, end),
            (r::PresentNoteKinds::FootnotesOnly, true, false)
                | (r::PresentNoteKinds::EndnotesOnly, false, true)
                | (r::PresentNoteKinds::FootnotesAndEndnotes, true, true)
        ) {
            notes.present_kinds = None;
        }
    }
    if !notes.is_empty() {
        unsupported(rec, Category::FootnotesEndnotes)?;
    }
    nondefault!(Category::Protection, write_reservations);
    nondefault!(Category::ExternalLinks, external_references);
    for (present, category) in [
        (t.window_caption().is_some(), Category::Metadata),
        (t.xsl_transform().is_some(), Category::CustomXml),
        (t.theme().is_some(), Category::Themes),
        (t.file_table().is_some(), Category::ExternalLinks),
        (t.mail_merge().is_some(), Category::Fields),
        (!t.document_variables().is_empty(), Category::Fields),
        (t.math_properties().is_some(), Category::Equations),
        (t.data_store().is_some(), Category::CustomXml),
    ] {
        if present {
            unsupported(rec, category)?;
        }
    }
    for font in source.fonts().iter() {
        if font.embedded().is_some() {
            unsupported(rec, Category::Fonts)?;
        }
    }
    let mut header_index = 0;
    let mut footer_index = 0;
    for section in source.sections() {
        for hf in &section.headers_footers {
            use r::HeaderFooterType as H;
            let (story, index) = match hf.header_type {
                H::Header | H::HeaderFirst | H::HeaderLeft | H::HeaderRight => {
                    (Story::Header, &mut header_index)
                },
                H::Footer | H::FooterFirst | H::FooterLeft | H::FooterRight => {
                    (Story::Footer, &mut footer_index)
                },
            };
            for p in &hf.paragraphs {
                let location = Location::Paragraph {
                    story,
                    index: *index,
                };
                *index += 1;
                audit_run(&p.formatting, t, location, None, rec)?;
                audit_paragraph(&p.paragraph, location, rec)?;
            }
        }
    }
    for s in source.styles().iter() {
        audit_run(&s.formatting, t, Location::Document, None, rec)?;
        if let Some(p) = &s.paragraph {
            audit_paragraph(p, Location::Document, rec)?;
        }
    }
    Ok(())
}
macro_rules! differs {($one:expr,$base:expr,$($k:ident),+) => {false $(|| $one.$k!=$base.$k)+};}

fn audit_run(
    f: &r::Formatting,
    raw: &r::Tree<'_>,
    location: Location,
    previous: Option<&r::Formatting>,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let default_language = raw.language_defaults().primary.map(|id| id.value());
    let background = f
        .character_shading
        .and_then(|s| s.background_color)
        .or(f.background_color);
    if let Some(id) = f.highlight_color
        && rgb(raw, id).is_some()
        && previous
            .is_none_or(|p| differs!(p, f, background_color, character_shading, highlight_color))
        && super::format::highlight(raw, id).is_none()
    {
        let reason = Reason::UnmappedSourceItem {
            name: format!("RTF highlight{id}"),
        };
        if background.is_some() {
            rec.dropped(Category::CharacterFormatting, location, reason)?;
        } else {
            rec.degraded(Category::CharacterFormatting, location, reason)?;
        }
    }
    let base = r::Formatting::default();
    let unmapped_associated = r::AssociatedCharacterFormatting {
        bold: None,
        italic: None,
        font_ref: None,
        font_size: None,
        language: None,
        ..f.associated
    };
    if unmapped_associated != Default::default()
        || (f.language_no_proof.is_some()
            && f.language_no_proof.map(|l| l.value())
                != f.language
                    .map(|l| super::format::language(l.value(), default_language)))
        || (f.east_asian_language_no_proof.is_some()
            && f.east_asian_language_no_proof != f.east_asian_language)
        || f.underline == r::UnderlineStyle::Hairline
        || f.character_shading.is_some_and(|s| {
            f.background_color.is_some()
                && s.background_color.is_some()
                && f.background_color != s.background_color
        })
        || differs!(
            f,
            base,
            animated_text,
            fit_text,
            character_grid,
            insert_rsid,
            delete_rsid,
            char_style_rsid
        )
    {
        rec.degraded(
            Category::CharacterFormatting,
            location,
            Reason::NotYetSupported,
        )?;
    }
    Ok(())
}
fn audit_paragraph(p: &r::Paragraph, location: Location, rec: &mut Recorder<'_>) -> Result<()> {
    let para = r::Paragraph::default();
    if !p.spacing_policy.snap_to_line_grid
        || p.line_breaking.adjust_right_indent
        || p.line_breaking.font_alignment != Default::default()
        || differs!(
            p,
            para,
            frame,
            drop_cap,
            revision,
            legacy_numbering,
            side_by_side,
            no_auto_tab_indent,
            paragraph_rsid
        )
    {
        rec.degraded(
            Category::ParagraphFormatting,
            location,
            Reason::NotYetSupported,
        )?;
    }
    Ok(())
}

#[cfg(test)]
mod retained_tests {
    use super::*;

    #[test]
    fn plain_story_charges_its_paragraph_buffer_capacity() {
        let mut budget = Budget::new(FileFormat::Rtf);
        let blocks = plain("Just a note", &RunProps::default(), &mut budget).unwrap();
        let Block::Paragraph(p) = &blocks[0] else {
            panic!()
        };
        let owned = blocks.capacity() * size_of::<Block>()
            + p.inlines.capacity() * size_of::<Inline>()
            + p.inlines.iter().map(retained::inline_heap).sum::<usize>();
        assert_eq!(budget.used, owned);
    }

    #[test]
    fn formatted_text_charges_each_owned_font_before_adding_a_run() {
        let mut budget = Budget::new(FileFormat::Rtf);
        let mut out = Vec::new();
        let mut props = RunProps::default();
        props.fonts.ascii = Some("Long font name".repeat(20));
        budget.used = litchi_rtf::read::SourceLimits::DEFAULT_MAX_DECOMPRESSED_BYTES
            - size_of::<Inline>()
            - 1;
        assert!(text_items(&mut out, "x", &props, &mut budget).is_err());
        assert!(out.is_empty());
    }
}
