//! RTF inline projection: hyperlinks, field results and note references
//! placed in the body paragraphs, table cells and notes by their offsets.
//!
//! An RTF field keeps its cached result apart from the text around it and
//! records where it stands. A `HYPERLINK` field becomes a Markdown link
//! around its result at that place, and another field shows its result as
//! plain text there, with the results of the fields nested in it. A result
//! that spans lines continues as new paragraphs (as lines in a table cell or
//! note), and a result after the last paragraph mark ends the document. A
//! footnote or endnote reference becomes a note reference, and the note's
//! text its definition after the body.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::ops::Range;

use litchi_markdown::{LineBreakStyle, escape};

use super::inline::{EmbeddedImage, NoteKey, Piece};
use super::unrepresentable;
use super::writer::CellPart;
use crate::Result;

/// The hyperlinks and notes of an RTF document, by body paragraph.
pub(super) struct RtfContext {
    /// What each body paragraph shows besides its runs, by its index in
    /// body order, each at a byte offset in the paragraph's text.
    inserts: HashMap<usize, Vec<(usize, Insert)>>,
    /// The note definitions, in source order: each note's key and its
    /// escaped Markdown text.
    notes: Vec<(NoteKey, String)>,
    /// What the fields in table cells show, by field index.
    cells: HashMap<usize, Vec<Segment>>,
    /// The cell fields written so far.
    placed_cells: RefCell<HashSet<usize>>,
    /// What the fields after the last paragraph mark show.
    trailing: Vec<Segment>,
    trailing_images: String,
    cell_images: Vec<(usize, EmbeddedImage)>,
    after_table: RefCell<String>,
}

/// A part of what a field shows.
enum Segment {
    /// Plain text on one line.
    Text(String),
    /// A paragraph mark between lines of the result.
    Break,
    /// A hyperlink with its shown text and escaped destination.
    Link {
        text: String,
        destination: String,
        title: Option<String>,
    },
}

/// Something the projection places between the characters of a paragraph.
enum Insert {
    #[cfg(feature = "markdown-equations")]
    Math(std::rc::Rc<str>, bool, usize),
    /// What a field shows.
    Result(Vec<Segment>, usize),
    /// A note reference.
    Note(NoteKey, usize),
    Image(EmbeddedImage),
}

fn collect_cell_pictures(table: &litchi_rtf::Table<'_>, ids: &mut [usize]) {
    for row in table.rows() {
        for cell in row.cells() {
            // Body offsets do not distinguish neighbouring cells. Identify
            // each local position by the first picture anchored there.
            let mut anchor = None;
            for picture in cell.picture_references() {
                if anchor.is_none_or(|(at, _)| at != picture.position) {
                    anchor = Some((picture.position, picture.index));
                }
                if let Some(id) = ids.get_mut(picture.index) {
                    *id = anchor.map_or(picture.index, |(_, id)| id);
                }
            }
            for nested in cell.nested_tables() {
                collect_cell_pictures(&nested.table, ids);
            }
        }
    }
}

impl RtfContext {
    /// Read the hyperlinks and notes of `document`.
    ///
    /// # Errors
    ///
    /// Refuses what Markdown cannot place: a note referenced from a table
    /// cell or a field result, a field result in a story the export does not
    /// hold, a hyperlink inside another hyperlink and a hyperlink whose shown
    /// text spans lines.
    pub(super) fn new(
        rtf: &crate::format::rtf::Rtf,
        images: &super::inline::ImageBudget,
        style: LineBreakStyle,
        omit_empty: bool,
    ) -> Result<Self> {
        let document = rtf.document();
        let ranges = document.paragraph_text_ranges();
        let mut inserts: HashMap<usize, Vec<(usize, Insert)>> = HashMap::new();
        let place = |inserts: &mut HashMap<usize, Vec<(usize, Insert)>>,
                     position: usize,
                     insert: Insert,
                     what: &str|
         -> Result<()> {
            let (index, offset) = locate(&ranges, position).ok_or_else(|| {
                unrepresentable(format!(
                    "Markdown export cannot place an RTF {what} outside the body paragraphs"
                ))
            })?;
            inserts.entry(index).or_default().push((offset, insert));
            Ok(())
        };

        let fields = document.fields();
        let mut cells = HashMap::new();
        let mut trailing = Vec::new();
        let mut in_notes: HashMap<usize, Vec<Segment>> = HashMap::new();
        for (field_index, field) in fields.iter().enumerate() {
            match field.owner {
                // Header and footer stories are not part of the export.
                litchi_rtf::FieldOwner::Header | litchi_rtf::FieldOwner::Footer => continue,
                // A field in another field's result shows inside that
                // field's text, and a form field's result is already part
                // of the text around it.
                litchi_rtf::FieldOwner::FieldResult | litchi_rtf::FieldOwner::FormField => {
                    continue;
                },
                _ => {},
            }
            if hides_result(&field.instruction) {
                continue;
            }
            let preserve_manual = style == LineBreakStyle::Hard
                || matches!(field.owner, litchi_rtf::FieldOwner::TableCell(_));
            let segments = displayed(document, field_index, 0, preserve_manual, omit_empty)?;
            if segments.is_empty() {
                // A field with no cached result shows nothing.
                continue;
            }
            let blank = segments.iter().all(|segment| match segment {
                Segment::Text(text) => text.trim().is_empty(),
                Segment::Break => true,
                Segment::Link { .. } => false,
            });
            let spans_lines = segments
                .iter()
                .any(|segment| matches!(segment, Segment::Break));
            match field.owner {
                litchi_rtf::FieldOwner::Body => {
                    if spans_lines && blank {
                        continue;
                    }
                    let what = if field.hyperlink().is_some() {
                        "hyperlink"
                    } else {
                        "field result"
                    };
                    if ranges.last().is_none_or(|last| field.position > last.end) {
                        // A result after the last paragraph mark ends the
                        // document.
                        if !trailing.is_empty() {
                            trailing.push(Segment::Break);
                        }
                        trailing.extend(segments);
                    } else {
                        place(
                            &mut inserts,
                            field.position,
                            Insert::Result(segments, field_index),
                            what,
                        )?;
                    }
                },
                // Blank space, such as a placeholder, where the body
                // paragraphs cannot hold it carries no content.
                _ if blank => {},
                litchi_rtf::FieldOwner::TableCell(_) => {
                    cells.insert(field_index, segments);
                },
                litchi_rtf::FieldOwner::Footnote | litchi_rtf::FieldOwner::Endnote => {
                    in_notes.insert(field_index, segments);
                },
                _ => {
                    return Err(unrepresentable(
                        "Markdown export cannot place an RTF field result outside the document's text",
                    ));
                },
            }
        }

        let mut notes = Vec::new();
        let (mut footnotes, mut endnotes) = (0u32, 0u32);
        for (index, (note, in_body_text)) in document.notes_with_placement().into_iter().enumerate()
        {
            let key = if note.is_footnote {
                footnotes = footnotes.saturating_add(1);
                NoteKey::Footnote(footnotes)
            } else {
                endnotes = endnotes.saturating_add(1);
                NoteKey::Endnote(endnotes)
            };
            if !in_body_text {
                return Err(unrepresentable(
                    "Markdown export cannot place an RTF note referenced from a table cell or field result",
                ));
            }
            place(
                &mut inserts,
                note.position,
                Insert::Note(key, index),
                "note reference",
            )?;
            let mut results = Vec::new();
            for event in &note.story_events {
                if let litchi_rtf::StoryEvent::Field(field) = event
                    && let Some(segments) = in_notes.remove(&field.field_index)
                {
                    results.push((field.position, segments));
                }
            }
            notes.push((
                key,
                note_markdown(
                    &note.content,
                    results,
                    document.note_line_breaks(index),
                    style,
                ),
            ));
        }
        if !in_notes.is_empty() {
            return Err(unrepresentable(
                "Markdown export cannot place an RTF field result in a note it does not export",
            ));
        }
        let mut trailing_images = String::new();
        let mut cell_images = Vec::new();
        if images.export.is_some() {
            use litchi_rtf::{ImageType, PictureCompatibilityKind};
            let mut in_cells = Vec::new();
            if !document.pictures().is_empty() && !document.tables().is_empty() {
                in_cells.resize(document.pictures().len(), usize::MAX);
                for table in document.tables() {
                    collect_cell_pictures(table, &mut in_cells);
                }
            }
            let mut wrappers = document.picture_compatibility_records().iter().peekable();
            let mut unplaced = document.unplaced_cell_pictures().iter().copied().peekable();
            let mut preferred = None;
            for (index, picture) in document.pictures().iter().enumerate() {
                // Word may follow a preferred picture with an older rendering
                // of the same object at the very same text offset.
                let wrapper = wrappers.next_if(|record| record.picture_index == index);
                let cell = in_cells.get(index).copied().filter(|v| *v != usize::MAX);
                let Some(position) = cell
                    .or_else(|| unplaced.next_if_eq(&index).map(|_| usize::MAX))
                    .or_else(|| rtf.picture_offset(index))
                    .or_else(|| wrapper.map(|r| r.position))
                else {
                    continue;
                };
                if wrapper.is_some_and(|r| r.kind == PictureCompatibilityKind::NonShapePicture)
                    && preferred.take() == Some((cell.is_some(), position))
                {
                    continue;
                }
                preferred = None;
                let hint = match picture.image_type {
                    ImageType::Png => "png",
                    ImageType::Jpeg => "jpg",
                    ImageType::Wmf => "wmf",
                    ImageType::Emf => "emf",
                    ImageType::Pict => "pict",
                    ImageType::Dib => "dib",
                    ImageType::Unknown => "",
                };
                if let Some(image) = images.picture(hint, picture.data(), "") {
                    if !image.is_placeholder()
                        && wrapper.is_some_and(|r| r.kind == PictureCompatibilityKind::ShapePicture)
                    {
                        preferred = Some((cell.is_some(), position));
                    }
                    if cell.is_some() {
                        cell_images.push((index, image));
                    } else if let Some((index, offset)) = locate(&ranges, position) {
                        inserts
                            .entry(index)
                            .or_default()
                            .push((offset, Insert::Image(image)));
                    } else {
                        image.write(&mut trailing_images);
                        trailing_images.push_str("\n\n");
                    }
                }
            }
        }
        // Other stories use their own offsets. Never guess a body
        // position for their equations, even when the offsets coincide.
        let package = rtf.package();
        for i in 0..package.equation_count() {
            #[cfg(feature = "markdown-equations")]
            if let Some((at, id)) = package.equation_body_anchor(i)
                && let Some((index, offset)) = locate(&ranges, at)
                && let Some(latex) = crate::format::rtf::equation::latex(package, i)
                && let Some(zone) = package.equation(i)
            {
                inserts.entry(index).or_default().push((
                    offset,
                    Insert::Math(
                        latex.into(),
                        zone.kind == litchi_rtf::MathZoneKind::Inline,
                        id,
                    ),
                ));
                continue;
            }
            let (n, first) = images.warnings.omitted_math.get().unwrap_or((0, i));
            images.warnings.omitted_math.set(Some((n + 1, first)));
        }
        // A field, note and equation can all stand at the same byte.
        // Use the recorded story events to order these zero-width items.
        let mut fields: Vec<usize> = Vec::new();
        let mut notes_order = Vec::new();
        let mut zones = Vec::new();
        if cfg!(feature = "markdown-equations")
            && !document.math_zones().is_empty()
            && (!document.fields().is_empty() || !notes.is_empty())
        {
            use litchi_rtf::BodyStoryEvent as Event;
            fields.resize(document.fields().len(), 0);
            notes_order.resize(document.notes().len(), 0);
            zones.resize(document.math_zones().len(), 0);
            for (order, event) in document.body_story_events().iter().enumerate() {
                let slot = match *event {
                    Event::Field(i) => fields.get_mut(i),
                    Event::Note(i) => notes_order.get_mut(i),
                    Event::MathZone(i) => zones.get_mut(i),
                    _ => continue,
                };
                *slot.ok_or_else(|| super::invariant("missing RTF story item"))? = order;
            }
        }
        for paragraph in inserts.values_mut() {
            paragraph.sort_by_key(|(offset, item)| {
                let order = match item {
                    Insert::Note(_, i) => notes_order.get(*i),
                    Insert::Result(_, i) => fields.get(*i),
                    #[cfg(feature = "markdown-equations")]
                    Insert::Math(_, _, i) => zones.get(*i),
                    Insert::Image(_) => None,
                };
                (*offset, order.copied().unwrap_or_default())
            });
        }
        Ok(Self {
            inserts,
            notes,
            cells,
            placed_cells: RefCell::new(HashSet::new()),
            trailing,
            trailing_images,
            cell_images,
            after_table: RefCell::default(),
        })
    }

    /// Whether the document has nothing to place.
    pub(super) fn is_empty(&self) -> bool {
        self.inserts.is_empty()
            && self.notes.is_empty()
            && self.cells.is_empty()
            && self.trailing.is_empty()
            && self.trailing_images.is_empty()
            && self.cell_images.is_empty()
    }

    /// The pieces of the body paragraph at `index` whose runs show `texts`,
    /// leaving out its first `skip` bytes (a list marker), or `None` when
    /// the paragraph shows only its runs.
    ///
    /// # Errors
    ///
    /// Refuses a list marker that holds a hyperlink or note reference.
    pub(super) fn project(
        &self,
        index: usize,
        texts: &[String],
        skip: usize,
    ) -> Result<Option<Vec<(usize, Piece)>>> {
        let Some(inserts) = self.inserts.get(&index) else {
            return Ok(None);
        };
        if inserts.iter().any(|(offset, item)| {
            *offset < skip && matches!(item, Insert::Note(..) | Insert::Result(..))
        }) {
            return Err(unrepresentable(
                "Markdown export cannot keep an RTF hyperlink or note reference inside a list marker",
            ));
        }
        let mut pieces = Vec::new();
        let mut inserts = inserts.iter().peekable();
        let mut start = 0usize;
        let last = texts.len().saturating_sub(1);
        for (run, text) in texts.iter().enumerate() {
            let end = start.saturating_add(text.len());
            let mut cursor = start;
            while let Some((offset, insert)) =
                inserts.next_if(|(offset, _)| *offset < end || run == last)
            {
                let offset = (*offset).min(end);
                push_text(&mut pieces, run, text, cursor.max(skip), offset, start);
                cursor = cursor.max(offset);
                push_insert(&mut pieces, run, insert);
            }
            push_text(&mut pieces, run, text, cursor.max(skip), end, start);
            start = end;
        }
        // A paragraph with no runs still shows what it holds.
        for (_, insert) in inserts {
            push_insert(&mut pieces, 0, insert);
        }
        // A paragraph mark ending a field result at the end of the
        // paragraph is the paragraph's own.
        while matches!(pieces.last(), Some((_, Piece::Break))) {
            pieces.pop();
        }
        Ok(Some(pieces))
    }

    /// The parts of the RTF table cell `cell`: its text, with the results of
    /// the fields in it at their places.
    pub(super) fn cell_parts(context: Option<&Self>, cell: &litchi_rtf::Cell<'_>) -> Vec<CellPart> {
        enum At<'a> {
            Field(&'a [Segment]),
            Image(&'a EmbeddedImage),
            Nested(&'a litchi_rtf::Table<'a>),
            Break,
        }
        let text = cell.text();
        // Each source already has cell-local positions in order. Merge
        // them as we render, without allocating and sorting another event list.
        let mut pictures = cell
            .picture_references()
            .iter()
            .filter_map(|entry| {
                let context = context?;
                let index = context
                    .cell_images
                    .binary_search_by_key(&entry.index, |p| p.0)
                    .ok()?;
                let picture = &context.cell_images[index].1;
                let merge = cell.merge();
                if [merge.horizontal, merge.vertical]
                    .contains(&Some(litchi_rtf::TableCellMergeRole::Continuation))
                    || !text.is_char_boundary(entry.position)
                {
                    let mut after = context.after_table.borrow_mut();
                    picture.write(&mut after);
                    after.push_str("\n\n");
                    return None;
                }
                Some((entry.position, At::Image(picture)))
            })
            .peekable();
        let mut events = cell
            .story_events()
            .iter()
            .filter_map(|event| {
                let context = context?;
                match *event {
                    litchi_rtf::CellStoryEvent::Field(field) => {
                        let segments = context.cells.get(&field.field_index)?;
                        context.placed_cells.borrow_mut().insert(field.field_index);
                        Some((field.position, At::Field(segments)))
                    },
                    litchi_rtf::CellStoryEvent::NestedTable(index)
                        if !context.cell_images.is_empty() =>
                    {
                        let nested = cell.nested_tables().get(index)?;
                        Some((nested.text_offset, At::Nested(&nested.table)))
                    },
                    _ => None,
                }
            })
            .peekable();
        let mut breaks = cell
            .paragraphs()
            .iter()
            .filter_map(|p| {
                let at = p.text_range().end;
                (p.has_paragraph_break() && text.as_bytes().get(at) == Some(&b'\n'))
                    .then_some((at, At::Break))
            })
            .peekable();
        let mut parts = Vec::new();
        let mut current = String::new();
        let mut at = 0usize;
        loop {
            let event = events.peek().map_or(usize::MAX, |e| e.0);
            let end = breaks.peek().map_or(usize::MAX, |e| e.0);
            let next = pictures
                .next_if(|e| e.0 <= event.min(end))
                .or_else(|| events.next_if(|e| e.0 <= end))
                .or_else(|| breaks.next());
            let Some((position, segments)) = next else {
                break;
            };
            let position = floor_boundary(text, position.clamp(at, text.len()));
            current.push_str(&text[at..position]);
            at = position;
            if !matches!(segments, At::Field(_)) {
                parts.push(CellPart::Text(std::mem::take(&mut current)));
            }
            match segments {
                At::Image(image) => parts.push(CellPart::Image(image.clone())),
                At::Nested(table) => {
                    // A pipe cell has no nested grid. Keep the child cell's
                    // text around its pictures at the nested table's offset.
                    for row in table.rows() {
                        for child in row.cells() {
                            let nested = Self::cell_parts(context, child);
                            if nested.iter().any(|p| matches!(p, CellPart::Image(_))) {
                                parts.extend(nested);
                            }
                        }
                    }
                },
                At::Break => {
                    parts.push(CellPart::ParagraphBreak);
                    at += 1;
                },
                At::Field(segments) => {
                    for segment in segments {
                        match segment {
                            Segment::Text(piece) => current.push_str(piece),
                            Segment::Break => {
                                parts.push(CellPart::Text(std::mem::take(&mut current)));
                                parts.push(CellPart::ParagraphBreak);
                            },
                            Segment::Link {
                                text,
                                destination,
                                title,
                            } => {
                                parts.push(CellPart::Text(std::mem::take(&mut current)));
                                parts.push(CellPart::LinkStart {
                                    destination: destination.clone(),
                                    title: title.clone(),
                                });
                                parts.push(CellPart::Text(text.clone()));
                                parts.push(CellPart::LinkEnd);
                            },
                        }
                    }
                },
            }
        }
        current.push_str(&text[at..]);
        parts.push(CellPart::Text(current));
        if parts.len() > 1 {
            parts.retain(|part| !matches!(part, CellPart::Text(text) if text.is_empty()));
        }
        parts
    }

    /// Pictures without a visible cell belong immediately after this table.
    pub(super) fn finish_table(&self, output: &mut String) {
        let mut after = self.after_table.borrow_mut();
        output.push_str(&after);
        after.clear();
    }

    /// Refuse a field result in a table cell that no written cell placed,
    /// such as one in a nested table.
    ///
    /// # Errors
    ///
    /// Returns `unsupported_element` when a cell's field result was not
    /// written.
    pub(super) fn check_cells_placed(&self) -> Result<()> {
        if self.placed_cells.borrow().len() < self.cells.len() {
            return Err(unrepresentable(
                "Markdown export cannot place an RTF field result in a nested table cell",
            ));
        }
        Ok(())
    }

    /// The Markdown of the field results after the document's last
    /// paragraph mark, as paragraphs, or an empty string.
    pub(super) fn trailing_markdown(&self, style: LineBreakStyle) -> String {
        let mut markdown = render_segments(&self.trailing, style, "\n\n");
        let kept = markdown.trim_end().len();
        markdown.truncate(kept);
        if !markdown.is_empty() {
            markdown.push_str("\n\n");
        }
        markdown.push_str(&self.trailing_images);
        markdown
    }

    /// The note definitions, in source order.
    pub(super) fn notes(&self) -> &[(NoteKey, String)] {
        &self.notes
    }
}

/// What field `index` of `fields` shows: its cached result, with the
/// results of the fields nested in it at their places, split into lines;
/// a `HYPERLINK` field with a target shows it as one link.
fn displayed(
    document: &litchi_rtf::raw::Tree<'_>,
    index: usize,
    depth: usize,
    preserve_manual: bool,
    omit_empty: bool,
) -> Result<Vec<Segment>> {
    let fields = document.fields();
    if depth >= MAX_FIELD_DEPTH {
        return Err(unrepresentable(
            "Markdown export cannot show RTF fields nested this deeply",
        ));
    }
    let field = fields
        .get(index)
        .ok_or_else(|| super::invariant("an RTF nested field refers to a missing field"))?;
    let result = field.result.as_ref();
    let link = field.hyperlink();
    let preserve_manual = preserve_manual || link.is_some();
    let manual = if preserve_manual {
        document.field_line_breaks(index)
    } else {
        &[]
    };
    let mut segments = Vec::new();
    let mut at = 0usize;
    // Native story events are validated in source order, including ties.
    for &event in &field.result_events {
        let drawing = field.hyperlink_drawing(event);
        let position = match (event, drawing) {
            (litchi_rtf::StoryEvent::Field(nested), _) => nested.position,
            (_, Some((position, _))) => position,
            _ => continue,
        };
        let position = floor_boundary(result, position.clamp(at, result.len()));
        push_lines(&mut segments, &result[at..position], at, manual);
        at = position;
        if let Some((_, text)) = drawing {
            push_lines(&mut segments, text, 0, &[]);
        } else if let litchi_rtf::StoryEvent::Field(nested) = event
            && fields
                .get(nested.field_index)
                .is_some_and(|inner| !hides_result(&inner.instruction))
        {
            segments.extend(displayed(
                document,
                nested.field_index,
                depth + 1,
                preserve_manual,
                omit_empty,
            )?);
        }
    }
    push_lines(&mut segments, &result[at..], at, manual);
    let segments = normalize(segments);
    let Some(link) = link else {
        return Ok(segments);
    };
    let mut destination = String::new();
    if let Some(target) = link.external_target() {
        destination.push_str(target);
    }
    if let Some(bookmark) = link.bookmark() {
        destination.push('#');
        destination.push_str(bookmark);
    }
    if destination.is_empty() || (omit_empty && destination.trim().is_empty()) {
        // A field with no target shows its result as plain text.
        return Ok(segments);
    }
    let mut text = String::new();
    for segment in segments {
        match segment {
            Segment::Text(piece) => text.push_str(&piece),
            Segment::Break => {
                return Err(unrepresentable(
                    "Markdown export cannot keep an RTF hyperlink whose text spans paragraphs",
                ));
            },
            Segment::Link { .. } => {
                return Err(unrepresentable(
                    "Markdown export cannot place an RTF hyperlink inside another hyperlink",
                ));
            },
        }
    }
    if text.is_empty() || (omit_empty && text.trim().is_empty()) {
        return Ok(Vec::new());
    }
    Ok(vec![Segment::Link {
        text,
        destination: escape::link_destination(&destination).into_owned(),
        title: link.screen_tip().map(str::to_owned),
    }])
}

/// Append `text` to `segments`, a paragraph mark between its lines.
fn push_lines(segments: &mut Vec<Segment>, text: &str, offset: usize, manual: &[usize]) {
    let mut start = 0;
    for (at, _) in text.match_indices(['\n', '\r']) {
        if manual.binary_search(&(offset + at)).is_ok() {
            continue;
        }
        if start < at {
            segments.push(Segment::Text(text[start..at].to_owned()));
        }
        segments.push(Segment::Break);
        start = at + 1;
    }
    if start < text.len() {
        segments.push(Segment::Text(text[start..].to_owned()));
    }
}

/// `segments` with adjacent text joined, and no paragraph mark at the start
/// or after another.
fn normalize(segments: Vec<Segment>) -> Vec<Segment> {
    let mut normalized: Vec<Segment> = Vec::with_capacity(segments.len());
    for segment in segments {
        match (normalized.last_mut(), segment) {
            (Some(Segment::Text(previous)), Segment::Text(text)) => previous.push_str(&text),
            (None | Some(Segment::Break), Segment::Break) => {},
            (_, segment) => normalized.push(segment),
        }
    }
    normalized
}

/// The largest character boundary of `text` at or before `index`.
fn floor_boundary(text: &str, mut index: usize) -> usize {
    index = index.min(text.len());
    while !text.is_char_boundary(index) {
        index -= 1;
    }
    index
}

/// The Markdown text of a note's `content`, with field `results` placed at
/// their offsets in it.
fn note_markdown(
    content: &str,
    mut results: Vec<(usize, Vec<Segment>)>,
    manual: &[usize],
    style: LineBreakStyle,
) -> String {
    let manual = if style == LineBreakStyle::Hard {
        manual
    } else {
        &[]
    };
    results.sort_by_key(|(position, _)| *position);
    let mut segments = Vec::new();
    let mut at = 0;
    for (position, fields) in results {
        let position = floor_boundary(content, position.clamp(at, content.len()));
        push_lines(&mut segments, &content[at..position], at, manual);
        at = position;
        segments.extend(fields);
    }
    push_lines(&mut segments, &content[at..], at, manual);
    render_segments(&segments, style, "\n").trim().to_owned()
}

/// Keep manual breaks pending across field and link boundaries, just as in a body paragraph.
fn render_segments(segments: &[Segment], style: LineBreakStyle, separator: &str) -> String {
    let mut output = String::new();
    let options = litchi_markdown::MarkdownOptions::new().with_line_break_style(style);
    for (index, block) in segments
        .split(|segment| matches!(segment, Segment::Break))
        .enumerate()
    {
        if index > 0 {
            output.push_str(separator);
        }
        let mut writer = super::writer::MarkdownWriter::new(options);
        for segment in block {
            match segment {
                Segment::Text(text) => writer.write_literal(text),
                Segment::Link {
                    text,
                    destination,
                    title,
                } => writer.write_plain_link(text, destination, title.as_deref()),
                Segment::Break => {},
            }
        }
        output.push_str(writer.finish().trim_end());
    }
    output
}

/// The deepest nesting of field results the export reads.
const MAX_FIELD_DEPTH: usize = 32;

/// Whether Word hides the result of the field whose instruction is
/// `instruction`: a `SEQ` field with the `\\h` switch.
fn hides_result(instruction: &str) -> bool {
    let mut words = instruction.split_whitespace();
    words
        .next()
        .is_some_and(|keyword| keyword.eq_ignore_ascii_case("SEQ"))
        && words.any(|word| word.eq_ignore_ascii_case("\\h"))
}

/// The paragraph whose text holds `position`, and the offset there. A
/// position at a paragraph's end stands before its paragraph mark.
fn locate(ranges: &[Range<usize>], position: usize) -> Option<(usize, usize)> {
    let index = ranges.partition_point(|range| range.end < position);
    let range = ranges.get(index)?;
    (range.start <= position).then(|| (index, position - range.start))
}

/// Push the text of run `run` between paragraph offsets `from` and `to`; the
/// run's text starts at paragraph offset `start`.
fn push_text(
    pieces: &mut Vec<(usize, Piece)>,
    run: usize,
    text: &str,
    from: usize,
    to: usize,
    start: usize,
) {
    let from = from.saturating_sub(start).min(text.len());
    let to = to.saturating_sub(start).min(text.len());
    if let Some(slice) = text.get(from..to)
        && !slice.is_empty()
    {
        pieces.push((run, Piece::Text(slice.to_owned())));
    }
}

fn push_insert(pieces: &mut Vec<(usize, Piece)>, run: usize, insert: &Insert) {
    match insert {
        Insert::Result(segments, _) => {
            for segment in segments {
                match segment {
                    Segment::Text(text) => pieces.push((run, Piece::Plain(text.clone()))),
                    Segment::Break => pieces.push((run, Piece::Break)),
                    Segment::Link {
                        text,
                        destination,
                        title,
                    } => {
                        pieces.push((run, Piece::LinkStart));
                        pieces.push((run, Piece::Plain(text.clone())));
                        pieces.push((
                            run,
                            Piece::LinkEnd {
                                destination: destination.clone(),
                                title: title.clone(),
                            },
                        ));
                    },
                }
            }
        },
        #[cfg(feature = "markdown-equations")]
        Insert::Math(text, inline, _) => pieces.push((run, Piece::Math(text.clone(), *inline))),
        Insert::Note(key, _) => pieces.push((run, Piece::Note(*key))),
        Insert::Image(image) => pieces.push((run, Piece::Image(image.clone()))),
    }
}

#[cfg(test)]
mod tests {
    use super::locate;

    #[test]
    fn hidden_sequence_results_are_recognized() {
        assert!(super::hides_result("seq User_Box  \\* Arabic  \\h"));
        assert!(!super::hides_result("SEQ Figure \\* ARABIC"));
        assert!(!super::hides_result("PAGE \\h"));
    }

    #[test]
    fn locates_positions_in_paragraphs() {
        let ranges = [0..6, 7..12, 13..13];
        assert_eq!(locate(&ranges, 0), Some((0, 0)));
        assert_eq!(locate(&ranges, 6), Some((0, 6)));
        assert_eq!(locate(&ranges, 7), Some((1, 0)));
        assert_eq!(locate(&ranges, 12), Some((1, 5)));
        assert_eq!(locate(&ranges, 13), Some((2, 0)));
        assert_eq!(locate(&ranges, 14), None);
    }
}
