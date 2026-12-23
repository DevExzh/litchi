//! Character runs and text-range hyperlinks of one text body.
//!
//! A shape's text body is its `ClientTextbox` records, or, for a title or
//! body placeholder whose textbox holds only an `OutlineTextRefAtom`, the
//! slide-list body the reference selects. Its character formatting is the
//! `StyleTextPropAtom` that follows the text atom ([MS-PPT] 2.9.44): runs of
//! `TextCFException` values over UTF-16 code units, together covering the
//! text and its final paragraph mark. Its text hyperlinks are
//! `InteractiveInfo` containers each followed by a `TextInteractiveInfoAtom`
//! range ([MS-PPT] 2.9.?).
//!
//! An edit rewrites the body's style atom or interaction pairs and re-frames
//! only the records that contain them; every other record keeps its bytes.

pub(crate) mod language;

use crate::SourceLimits;
use crate::consts::RecordType;
use crate::hyperlink::{Interaction, InteractionLimits};
use crate::package::Error as PackageError;
use crate::text_format_exception::TextCFException;

use super::{
    Error, OFFICEART_CLIENT_TEXTBOX, OFFICEART_SP_CONTAINER, Refusal, Result, TextKind, children,
    decode_utf16, drawing_payload, find_ppt_record, for_each_outline_body, outline_reference,
    rebuild, record_type, record_version, rewrite_ppt_record, shape_id_of, slide_list_of,
};

/// Walk the original text atom in native paragraph order. Each range
/// counts UTF-16 units and includes the terminating CR or the implicit
/// final mark. The borrowed text excludes that mark. Empty paragraphs,
/// including those before the first printable character, occupy a slot.
pub fn paragraphs(text: &str) -> impl Iterator<Item = (&str, std::ops::Range<usize>)> {
    let mut start = 0;
    text.split('\r').map(move |part| {
        let end = start + part.encode_utf16().count() + 1;
        let range = start..end;
        start = end;
        (part, range)
    })
}

/// One character-formatting run of a text body.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CharacterRun {
    /// First UTF-16 code unit the run covers.
    pub start: usize,
    /// Number of UTF-16 code units the run covers; the last run of a body
    /// also covers the final paragraph mark.
    pub length: usize,
    /// The run's character formatting; a body without a style atom reads as
    /// one run with no explicit formatting.
    pub format: TextCFException,
}

/// One click or mouse-over hyperlink over a range of a text body.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextLink {
    /// First UTF-16 code unit of the range.
    pub start: usize,
    /// One past the last UTF-16 code unit of the range.
    pub end: usize,
    /// The interaction; resolve it with
    /// [`crate::Presentation::resolve_click`].
    pub interaction: Interaction,
}

/// The text, character runs and hyperlinks of one text body.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TextRuns {
    // No style atom implies level zero. Unreadable runs cannot select an
    // inherited style or a shared ruler slot.
    unknown_levels: bool,
    ruler: Option<Box<crate::TextRuler>>,
    text_type: u16,
    text: String,
    runs: Vec<CharacterRun>,
    links: Vec<TextLink>,
    languages: Vec<(usize, Option<u16>)>,
    paragraphs: Vec<(usize, u16, crate::text_format_exception::TextPFException)>,
}

impl TextRuns {
    /// Character properties at a UTF-16 offset with the current master level
    /// and scheme applied. The original sparse exceptions remain in [`Self::runs`].
    #[must_use]
    pub fn effective_character(
        &self,
        presentation: &crate::Presentation,
        slide: &crate::Slide<'_>,
        offset: usize,
    ) -> Option<TextCFException> {
        let run = self
            .runs
            .get(self.runs.partition_point(|r| r.start + r.length <= offset))?;
        let defaults = crate::slide_order::effective::Defaults::for_slide(presentation, slide);
        let level = self.paragraph_style_at(offset).map_or(0, |(n, _)| n);
        if self.unknown_levels {
            return Some(run.format.clone());
        }
        let mut style = defaults
            .text(self.text_type)
            .character_style(level, &run.format);
        // Preserve sparse flags when neither the run nor its parent applies
        // the effect. An explicit false remains distinguishable from absence.
        if style.character.bold == Some(false) {
            style.character.bold = None;
        }
        if style.character.italic == Some(false) {
            style.character.italic = None;
        }
        if style.character.underline == Some(false) {
            style.character.underline = None;
        }
        if style.baseline == Some(0) {
            style.baseline = None;
        }
        Some(run.format.styled(&style))
    }

    /// Paragraph properties after applying the active master style. The
    /// local exceptions remain available through [`Self::paragraph_style_at`].
    #[must_use]
    pub fn effective_paragraph(
        &self,
        presentation: &crate::Presentation,
        slide: &crate::Slide<'_>,
        offset: usize,
    ) -> Option<ParagraphFormat> {
        if self.unknown_levels || offset >= self.runs.last().map_or(0, |run| run.start + run.length)
        {
            return None;
        }
        let empty = crate::text_format_exception::TextPFException::default();
        let (level, pf) = self.paragraph_style_at(offset).unwrap_or((0, &empty));
        let defaults = crate::slide_order::effective::Defaults::for_slide(presentation, slide);
        Some(defaults.text(self.text_type).paragraph_style(level, pf))
    }

    /// The selected paragraph, including its paragraph mark, or the entire
    /// body when no paragraph index is supplied. Offsets count UTF-16 units.
    #[must_use]
    pub fn paragraph_range(&self, index: Option<usize>) -> Option<std::ops::Range<usize>> {
        let Some(index) = index else {
            return Some(0..self.text.encode_utf16().count() + 1);
        };
        paragraphs(&self.text).nth(index).map(|(_, range)| range)
    }

    /// Effective properties shared by every character and paragraph run in
    /// a nonempty UTF-16 range. A mixed property is omitted independently.
    #[must_use]
    pub fn common_style(
        &self,
        presentation: &crate::Presentation,
        slide: &crate::Slide<'_>,
        range: std::ops::Range<usize>,
    ) -> Option<TextStyle> {
        if self.unknown_levels
            || range.is_empty()
            || range.end > self.runs.last().map(|r| r.start + r.length)?
        {
            return None;
        }
        let defaults = crate::slide_order::effective::Defaults::for_slide(presentation, slide);
        let defaults = defaults.text(self.text_type);
        let empty = crate::text_format_exception::TextPFException::default();
        let mut offset = range.start;
        let mut common: Option<TextStyle> = None;
        let mut character = self.runs.partition_point(|r| r.start + r.length <= offset);
        let mut paragraph = self
            .paragraphs
            .partition_point(|(end, _, _)| *end <= offset);
        while offset < range.end {
            let run = self.runs.get(character)?;
            let (end, level, pf) = self
                .paragraphs
                .get(paragraph)
                .map_or((range.end, 0, &empty), |(e, l, p)| (*e, *l, p));
            let mut current = defaults.character_style(level, &run.format);
            current.paragraph = defaults.paragraph_style(level, pf);
            if let Some(first) = common.as_mut() {
                first.retain_common(current);
            } else {
                common = Some(current);
            }
            // Character runs can span paragraphs with different master levels.
            offset = end.min(run.start + run.length);
            if offset == end {
                paragraph += 1;
            }
            if offset == run.start + run.length {
                character += 1;
            }
        }
        common
    }

    /// Common left margin and relative first-line indentation, in master
    /// units. A mixed or unavailable value is omitted.
    #[must_use]
    pub fn indentation(
        &self,
        presentation: &crate::Presentation,
        slide: &crate::Slide<'_>,
        index: Option<usize>,
    ) -> (Option<i16>, Option<i32>) {
        let defaults = crate::slide_order::effective::Defaults::for_slide(presentation, slide);
        if self.unknown_levels {
            return (None, None);
        }
        let styles = defaults.text(self.text_type);
        let Some(range) = self.paragraph_range(index) else {
            return (None, None);
        };
        let mut at = range.start;
        let mut common = None;
        while at < range.end {
            let idx = self.paragraphs.partition_point(|(end, _, _)| *end <= at);
            let para = self.paragraphs.get(idx);
            let level = para.map_or(0, |(_, l, _)| *l);
            let local = self
                .ruler
                .as_ref()
                .and_then(|r| r.levels.get(usize::from(level)));
            let (margin, first) = styles.offsets(level);
            let margin = para
                .and_then(|(_, _, pf)| pf.left_margin())
                .or_else(|| local?.left_margin)
                .unwrap_or(margin);
            let first = para
                .and_then(|(_, _, pf)| pf.indent())
                .or_else(|| local?.indent)
                .unwrap_or(first);
            let indent = i32::from(first) - i32::from(margin);
            let (left, delta) = common.get_or_insert((Some(margin), Some(indent)));
            if *left != Some(margin) {
                *left = None;
            }
            if *delta != Some(indent) {
                *delta = None;
            }
            at = para.map_or(range.end, |(end, _, _)| *end);
        }
        common.unwrap_or_default()
    }

    /// The body's text; paragraphs end at `\r`.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// The character runs, in order, covering the text and its final mark.
    #[must_use]
    pub fn runs(&self) -> &[CharacterRun] {
        &self.runs
    }

    /// Local indent level and paragraph properties at a UTF-16 position.
    /// The final paragraph mark is addressable at the serialized text length.
    #[must_use]
    pub fn paragraph_style_at(
        &self,
        offset: usize,
    ) -> Option<(u16, &crate::text_format_exception::TextPFException)> {
        let index = self
            .paragraphs
            .partition_point(|(end, _, _)| *end <= offset);
        self.paragraphs
            .get(index)
            .map(|(_, level, pf)| (*level, pf))
    }

    /// The text hyperlinks, in record order.
    #[must_use]
    pub fn links(&self) -> &[TextLink] {
        &self.links
    }
}

/// Character formatting to apply to a range; `None` keeps a property.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct RunFormat {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    /// Font size in points, 1..=4000.
    pub size: Option<u16>,
    /// sRGB color.
    pub color: Option<[u8; 3]>,
}

/// Direct paragraph changes. Positive spacing values denote a percentage
/// of line height and negative values denote eighths of a point.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct ParagraphFormat {
    /// Paragraph alignment.
    pub alignment: Option<crate::text_run::ParagraphAlignment>,
    /// Reading order.
    pub direction: Option<crate::text_run::ParagraphTextDirection>,
    /// Line spacing, in native ParaSpacing units.
    pub line: Option<i16>,
    /// Space above the paragraph.
    pub before: Option<i16>,
    /// Space below the paragraph.
    pub after: Option<i16>,
    /// Zero-based list level, up to four.
    pub level: Option<u16>,
    /// A BMP bullet character, or an explicit request to disable bullets.
    pub bullet: Option<Option<char>>,
}

/// Formatting applied to existing text without replacing its characters.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct TextStyle {
    /// Character settings.
    pub character: RunFormat,
    /// Baseline shift as an integral percentage from -100 through 100.
    pub baseline: Option<i16>,
    /// Index in the presentation's existing base font collection.
    pub font: Option<u16>,
    /// Existing font index for East Asian characters.
    pub east_asian_font: Option<u16>,
    /// Paragraph settings. The range must cover complete paragraphs.
    pub paragraph: ParagraphFormat,
}

impl TextStyle {
    fn retain_common(&mut self, other: Self) {
        fn retain<T: PartialEq>(a: &mut Option<T>, b: Option<T>) {
            if *a != b {
                *a = None;
            }
        }
        let a = &mut self.character;
        let b = other.character;
        retain(&mut a.bold, b.bold);
        retain(&mut a.italic, b.italic);
        retain(&mut a.underline, b.underline);
        retain(&mut a.color, b.color);
        retain(&mut a.size, b.size);
        retain(&mut self.font, other.font);
        retain(&mut self.east_asian_font, other.east_asian_font);
        retain(&mut self.baseline, other.baseline);
        let a = &mut self.paragraph;
        let b = other.paragraph;
        retain(&mut a.alignment, b.alignment);
        retain(&mut a.direction, b.direction);
        retain(&mut a.level, b.level);
        retain(&mut a.bullet, b.bullet);
        retain(&mut a.line, b.line);
        retain(&mut a.before, b.before);
        retain(&mut a.after, b.after);
    }
}

impl RunFormat {
    pub(crate) fn apply(&self, format: &TextCFException) -> TextCFException {
        let mut format = format.clone();
        for (mask, value) in [
            (0x0001, self.bold),
            (0x0002, self.italic),
            (0x0004, self.underline),
        ] {
            if let Some(value) = value {
                format = format.with_style_flag(mask, value);
            }
        }
        if let Some(size) = self.size.and_then(|size| i16::try_from(size).ok()) {
            format = format.with_size(size);
        }
        if let Some(color) = self.color {
            format = format.with_rgb(color);
        }
        format
    }
}

/// Parse one body's records.
fn parse_body<'a>(
    records: impl IntoIterator<Item = &'a [u8]>,
    interaction_limits: InteractionLimits,
) -> Result<TextRuns> {
    let records = records.into_iter().collect::<Vec<_>>();
    let mut text = None;
    for record in &records {
        let kind = record_type(record)?;
        let decoded = if kind == RecordType::TextCharsAtom as u16 {
            decode_utf16(drawing_payload(record)?)?
        } else if kind == RecordType::TextBytesAtom as u16 {
            drawing_payload(record)?
                .iter()
                .map(|byte| char::from(*byte))
                .collect()
        } else {
            continue;
        };
        if text.replace(decoded).is_some() {
            return Err(Error::Refused(Refusal::MultipleTextAtoms));
        }
    }
    let text = text.unwrap_or_default();
    let units = text.encode_utf16().count();
    let mut runs = Vec::new();
    let mut paragraphs = Vec::new();
    let mut unknown_levels = false;
    for record in &records {
        if record_type(record)? != RecordType::StyleTextPropAtom as u16 {
            continue;
        }
        let (parsed, _) = crate::Record::parse_strict(record, 0)?;
        let characters = match crate::StyleTextPropAtom::parse_record(&parsed, units) {
            Ok(style) => {
                let mut end = 0usize;
                for run in style.paragraph_runs() {
                    end += run.count() as usize;
                    paragraphs.push((end, run.indent_level(), run.paragraph().clone()));
                }
                style
                    .character_runs()
                    .iter()
                    .map(|run| (run.count(), run.character().clone()))
                    .collect()
            },
            // Paragraph runs whose masks set fields MS-PPT 2.9.45 reserves
            // for master styles (LibreOffice writes them) are framed by their
            // masks, as the shape reader frames them; the character runs are
            // read as usual.
            Err(strict) => {
                let (pf, cf, _) =
                    crate::StyleTextPropAtom::frame_runs(&parsed.data, units + 1).ok_or(strict)?;
                let mut end = 0usize;
                for (count, bytes) in pf {
                    end += count as usize;
                    // Writers use master-style margin masks in ordinary text.
                    // Read the framed exception independently of that restriction.
                    let level = u16::from_le_bytes([bytes[4], bytes[5]]);
                    if level <= 4
                        && end <= units + 1
                        && let Ok((format, used)) =
                            crate::text_format_exception::TextPFException::parse_prefix(&bytes[6..])
                        && used == bytes.len() - 6
                    {
                        paragraphs.push((end, level, format));
                    } else {
                        unknown_levels = true;
                        paragraphs.clear();
                        break;
                    }
                }
                cf.into_iter()
                    .map(|(count, bytes)| {
                        let (run, _) = crate::TextCFRun::parse_prefix(bytes)?;
                        Ok((count, run.character().clone()))
                    })
                    .collect::<Result<Vec<_>>>()?
            },
        };
        let mut start = 0usize;
        for (count, format) in characters {
            let length = count as usize;
            runs.push(CharacterRun {
                start,
                length,
                format,
            });
            start += length;
        }
        break;
    }
    if runs.is_empty() {
        runs.push(CharacterRun {
            start: 0,
            length: units + 1,
            format: TextCFException::default(),
        });
    }
    let mut links = Vec::new();
    let mut pending: Option<Interaction> = None;
    for record in &records {
        let kind = record_type(record)?;
        if kind == RecordType::InteractiveInfo as u16 {
            pending = Some(Interaction::parse_bytes(record, &interaction_limits)?);
        } else if kind == RecordType::TextInteractiveInfoAtom as u16 {
            let Some(interaction) = pending.take() else {
                continue;
            };
            let payload = drawing_payload(record)?;
            let field = |offset: usize| -> Result<usize> {
                let bytes: [u8; 4] = payload
                    .get(offset..offset + 4)
                    .and_then(|bytes| bytes.try_into().ok())
                    .ok_or_else(|| {
                        PackageError::Corrupted("TextInteractiveInfoAtom is truncated".into())
                    })?;
                usize::try_from(i32::from_le_bytes(bytes))
                    .map_err(|_err| PackageError::Corrupted("text range is negative".into()).into())
            };
            links.push(TextLink {
                start: field(0)?,
                end: field(4)?,
                interaction,
            });
        } else {
            pending = None;
        }
    }
    let kind = records
        .iter()
        .find(|r| record_type(r).ok() == Some(RecordType::TextHeaderAtom as u16))
        .and_then(|r| litchi_core::binary::read_u32_le(drawing_payload(r).ok()?, 0).ok())
        .and_then(|n| crate::text_interaction::TextType::parse(n).ok())
        .map_or(4, |t| t.value() as u16);
    Ok(TextRuns {
        unknown_levels,
        ruler: None,
        text_type: kind,
        languages: language::read(&records, units).unwrap_or_default(),
        text,
        runs,
        links,
        paragraphs,
    })
}

/// The `ClientTextbox` of the shape with `OfficeArt` ID `shape_id` in a
/// drawing payload, or `None` when the shape has none.
fn textbox_in(record: &[u8], shape_id: u32, depth: usize) -> Result<Option<Option<&[u8]>>> {
    if depth >= 128 {
        return Err(
            PackageError::Corrupted("OfficeArt nesting exceeds the run limit".into()).into(),
        );
    }
    if record_type(record)? == OFFICEART_SP_CONTAINER && shape_id_of(record)? == Some(shape_id) {
        let mut textbox = None;
        for child in children(record)? {
            let child = child?;
            if record_type(child)? == OFFICEART_CLIENT_TEXTBOX && textbox.replace(child).is_some() {
                return Err(Error::Refused(Refusal::AmbiguousTextbox));
            }
        }
        return Ok(Some(textbox));
    }
    if record_version(record)? != 0x0F {
        return Ok(None);
    }
    for child in children(record)? {
        if let Some(found) = textbox_in(child?, shape_id, depth + 1)? {
            return Ok(Some(found));
        }
    }
    Ok(None)
}

/// The outline body a textbox's `OutlineTextRefAtom` selects.
fn outline_index(textbox: &[u8]) -> Result<Option<usize>> {
    let mut found = None;
    for child in children(textbox)? {
        let child = child?;
        let kind = record_type(child)?;
        if kind == RecordType::OutlineTextRefAtom as u16 {
            let payload: [u8; 4] = drawing_payload(child)?
                .try_into()
                .map_err(|_err| PackageError::Corrupted("malformed OutlineTextRefAtom".into()))?;
            found = usize::try_from(i32::from_le_bytes(payload)).ok();
        } else if kind != RecordType::TextRulerAtom as u16 {
            return Ok(None);
        }
    }
    Ok(found)
}

/// Index each shape's record span once when a second shape on the same
/// slide needs runs. A failed index build leaves lookup to the original
/// ordered search, which can still read shapes before a malformed sibling.
pub(crate) struct ShapeSpans(std::collections::HashMap<u32, std::ops::Range<usize>>);

impl ShapeSpans {
    pub(crate) fn build(drawing: &[u8], maximum: usize) -> Option<Self> {
        let mut spans = std::collections::HashMap::new();
        let mut pending = vec![super::ChildrenWithOffsets {
            payload: drawing,
            payload_offset: 0,
            offset: 0,
        }];
        let mut remaining = maximum;
        while let Some(records) = pending.last_mut() {
            let Some(next) = records.next() else {
                pending.pop();
                continue;
            };
            let (offset, record) = next.ok()?;
            remaining = remaining.checked_sub(1)?;
            if pending.len() > 128 {
                return None;
            }
            if record_type(record).ok()? == OFFICEART_SP_CONTAINER
                && let Some(id) = shape_id_of(record).ok()?
            {
                spans.try_reserve(1).ok()?;
                spans
                    .entry(id)
                    .or_insert(offset..offset.checked_add(record.len())?);
            }
            if record_version(record).ok()? == 0x0f {
                pending.push(super::children_with_offsets(record, offset).ok()?);
            }
        }
        Some(Self(spans))
    }

    pub(crate) fn shape<'a>(&self, drawing: &'a [u8], id: u32) -> Option<&'a [u8]> {
        drawing.get(self.0.get(&id)?.clone())
    }
}

/// Read the runs of the shape with `shape_id` from a slide's drawing payload
/// and its slide-list bodies; `None` for a shape without a text body.
pub(crate) fn read(
    drawing: &[u8],
    outline: &[crate::OutlineTextBody],
    shape_id: u32,
    source_limits: SourceLimits,
) -> Result<Option<TextRuns>> {
    let mut found = None;
    let records = super::ChildRecords {
        payload: drawing,
        offset: 0,
    };
    for record in records {
        if let Some(textbox) = textbox_in(record?, shape_id, 0)? {
            found = Some(textbox);
            break;
        }
    }
    let Some(Some(textbox)) = found else {
        return Ok(None);
    };
    let local = children(textbox)?.collect::<crate::package::Result<Vec<_>>>()?;
    let limits = interaction_limits_for_source(source_limits);
    let mut runs = if let Some(index) = outline_index(textbox)? {
        let Some(body) = outline.get(index) else {
            return Ok(None);
        };
        let records = super::ChildRecords {
            payload: body.records(),
            offset: 0,
        }
        .collect::<crate::package::Result<Vec<_>>>()?;
        parse_body(records, limits)?
    } else {
        parse_body(local.iter().copied(), limits)?
    };
    runs.ruler = local_ruler(&local).ok().flatten().map(Box::new);
    Ok(Some(runs))
}

fn local_ruler(records: &[&[u8]]) -> Result<Option<crate::TextRuler>> {
    let mut result = None;
    for record in records {
        if record_type(record)? == RecordType::TextRulerAtom as u16 {
            if result.is_some()
                || record_version(record)? != 0
                || crate::record_wire::record_instance(record)? != 0
            {
                return Err(Error::Refused(Refusal::DependencyClosure));
            }
            result = Some(crate::TextRuler::parse(drawing_payload(record)?)?);
        }
    }
    Ok(result)
}

/// The text-body rewrite of an element edit: the new body records, or
/// `None` to keep the body.
type BodyEdit<'e> = &'e dyn Fn(&[&[u8]]) -> Result<Option<Vec<u8>>>;

fn outline_owners(record: &[u8], index: usize, depth: usize) -> Result<usize> {
    if depth >= 128 {
        return Err(Error::Refused(Refusal::DependencyClosure));
    }
    if record_type(record)? == OFFICEART_CLIENT_TEXTBOX {
        let mut count = 0;
        for child in children(record)? {
            let child = child?;
            if record_type(child)? == RecordType::OutlineTextRefAtom as u16 {
                let bytes = drawing_payload(child)?
                    .try_into()
                    .map_err(|_| Error::Refused(Refusal::DependencyClosure))?;
                count += usize::from(u32::from_le_bytes(bytes) as usize == index);
            }
        }
        return Ok(count);
    }
    if record_version(record)? != 0xf {
        return Ok(0);
    }
    let mut count = 0;
    for child in children(record)? {
        count += outline_owners(child?, index, depth + 1)?;
    }
    Ok(count)
}

/// Apply `edit` to the text body of the shape with `shape_id` on the slide
/// record `slide` whose persist identifier is `slide_persist_id`; the live
/// document `document` holds outline bodies. Returns the new slide and
/// document records, `None` for an unchanged one.
pub(crate) fn rewrite(
    slide: &[u8],
    document: &[u8],
    slide_persist_id: u32,
    shape_id: u32,
    edit: BodyEdit<'_>,
) -> Result<(Option<Vec<u8>>, Option<Vec<u8>>)> {
    if let Some(body) = outline_reference(slide, shape_id)? {
        let drawing = find_ppt_record(slide, RecordType::PPDrawing as u16, 0)?
            .ok_or(Error::Refused(Refusal::ShapeNotFound))?;
        if outline_owners(drawing_payload(drawing)?, body, 0)? != 1 {
            return Err(Error::Refused(Refusal::AmbiguousTextbox));
        }

        let document = rewrite_outline(document, slide_persist_id, body, edit)?;
        let changed = if document.is_some() {
            super::invalidate_outline_shapes(slide, &std::collections::BTreeSet::from([shape_id]))?
        } else {
            None
        };
        return Ok((changed, document));
    }
    rewrite_textbox(slide, shape_id, edit).map(|slide| (slide, None))
}

fn rewrite_textbox(slide: &[u8], shape_id: u32, edit: BodyEdit<'_>) -> Result<Option<Vec<u8>>> {
    let drawing = find_ppt_record(slide, RecordType::PPDrawing as u16, 0)?
        .ok_or(Error::Refused(Refusal::ShapeNotFound))?;
    let mut matches = 0usize;
    let mut changed = false;
    let data = rewrite_officeart(
        drawing_payload(drawing)?,
        shape_id,
        edit,
        0,
        &mut matches,
        &mut changed,
    )?;
    match matches {
        0 => return Err(Error::Refused(Refusal::ShapeNotFound)),
        1 => {},
        _ => return Err(Error::Refused(Refusal::AmbiguousShape)),
    }
    if !changed {
        return Ok(None);
    }
    let drawing_record = rebuild(drawing, &data)?;
    let slide = rewrite_ppt_record(slide, 0, &mut |record| {
        if std::ptr::eq(record.as_ptr(), drawing.as_ptr()) && record.len() == drawing.len() {
            return Ok(Some(drawing_record.clone()));
        }
        Ok(None)
    })?;
    Ok(slide)
}

/// The ruler belongs to the shape's ClientTextbox even when the
/// corresponding text and formatting live in the slide-list outline.
pub(crate) fn rewrite_ruler(
    slide: &[u8],
    shape_id: u32,
    body: &TextRuns,
    defaults: &crate::slide_order::effective::Defaults<'_>,
    paragraph: Option<usize>,
    margin: Option<i16>,
    indent: Option<i16>,
) -> Result<Option<Vec<u8>>> {
    if let Some(index) = outline_reference(slide, shape_id)? {
        let drawing = find_ppt_record(slide, RecordType::PPDrawing as u16, 0)?
            .ok_or(Error::Refused(Refusal::ShapeNotFound))?;
        if outline_owners(drawing_payload(drawing)?, index, 0)? != 1 {
            return Err(Error::Refused(Refusal::AmbiguousTextbox));
        }
    }
    if body.unknown_levels {
        return Err(Error::Refused(Refusal::UnsupportedDependency));
    }
    let styles = defaults.text(body.text_type);
    let mut selected = 0u8;
    let mut others = 0u8;
    for (index, (_, range)) in paragraphs(body.text()).enumerate() {
        let para = body.paragraph_style_at(range.start);
        let level = para.map_or(0, |(l, _)| l);
        if level > 4 {
            return Err(Error::Refused(Refusal::DependencyClosure));
        }
        if paragraph.is_none_or(|n| n == index) {
            // Some producers place master-only offsets in a TextPFRun.
            // A ruler must not compete with those local overrides.
            if para.is_some_and(|(_, pf)| pf.left_margin().is_some() || pf.indent().is_some()) {
                return Err(Error::Refused(Refusal::UnsupportedDependency));
            }
            selected |= 1 << level;
        } else {
            others |= 1 << level;
        }
    }
    if selected == 0 || selected & others != 0 {
        return Err(Error::Refused(Refusal::DependencyClosure));
    }
    rewrite_textbox(slide, shape_id, &|records| {
        let original = local_ruler(records)?;
        let mut ruler = match original.as_ref() {
            Some(r) => r.clone(),
            None => crate::TextRuler::parse(&[0; 4])?,
        };
        for (i, entry) in ruler.levels.iter_mut().enumerate() {
            if selected & (1 << i) == 0 {
                continue;
            }
            let (left, first) = styles.offsets(i as u16);
            let old = entry.left_margin.unwrap_or(left);
            let old_first = entry.indent.unwrap_or(first);
            let new = margin.unwrap_or(old);
            let relative = indent.map_or(i32::from(old_first) - i32::from(old), i32::from);
            let first = i16::try_from(i32::from(new) + relative)
                .ok()
                .filter(|&v| v >= 0)
                .ok_or(Error::Refused(Refusal::UnsupportedDependency))?;
            if old != new {
                entry.left_margin = Some(new);
            }
            if first != old_first {
                entry.indent = Some(first);
            }
        }
        let encoded = ruler.encode_record()?;
        let mut out = Vec::new();
        for record in records {
            if record_type(record)? == RecordType::TextRulerAtom as u16 {
                if original
                    .as_ref()
                    .ok_or(Error::Refused(Refusal::DependencyClosure))?
                    .encode_record()?
                    != *record
                {
                    return Err(Error::Refused(Refusal::DependencyClosure));
                }
                out.extend_from_slice(&encoded);
            } else {
                out.extend_from_slice(record);
            }
        }
        if original.is_none() {
            if encoded.len() == 12 {
                return Ok(None);
            }
            out.extend_from_slice(&encoded);
        }
        Ok(Some(out))
    })
}

fn rewrite_officeart(
    record: &[u8],
    shape_id: u32,
    edit: BodyEdit<'_>,
    depth: usize,
    matches: &mut usize,
    changed: &mut bool,
) -> Result<Vec<u8>> {
    if depth >= 128 {
        return Err(
            PackageError::Corrupted("OfficeArt nesting exceeds the run limit".into()).into(),
        );
    }
    if record_type(record)? == OFFICEART_SP_CONTAINER && shape_id_of(record)? == Some(shape_id) {
        *matches += 1;
        let mut data = Vec::with_capacity(record.len() + 64);
        let mut textboxes = 0usize;
        for child in children(record)? {
            let child = child?;
            if record_type(child)? != OFFICEART_CLIENT_TEXTBOX {
                data.extend_from_slice(child);
                continue;
            }
            textboxes += 1;
            let records = children(child)?.collect::<crate::package::Result<Vec<_>>>()?;
            match edit(&records)? {
                Some(body) => {
                    *changed = true;
                    data.extend_from_slice(&rebuild(child, &body)?);
                },
                None => data.extend_from_slice(child),
            }
        }
        return match textboxes {
            0 => Err(Error::Refused(Refusal::NoTextbox)),
            1 => rebuild(record, &data).map_err(Into::into),
            _ => Err(Error::Refused(Refusal::AmbiguousTextbox)),
        };
    }
    if record_version(record)? != 0x0F {
        return Ok(record.to_vec());
    }
    let mut data = Vec::with_capacity(drawing_payload(record)?.len());
    for child in children(record)? {
        data.extend_from_slice(&rewrite_officeart(
            child?,
            shape_id,
            edit,
            depth + 1,
            matches,
            changed,
        )?);
    }
    rebuild(record, &data).map_err(Into::into)
}

/// Apply `edit` to one slide-list body of the live document.
fn rewrite_outline(
    document: &[u8],
    slide_persist_id: u32,
    body: usize,
    edit: BodyEdit<'_>,
) -> Result<Option<Vec<u8>>> {
    let slide_list = slide_list_of(document)?;
    let mut list = Vec::with_capacity(drawing_payload(slide_list)?.len() + 64);
    let mut selected = 0usize;
    let mut changed = false;
    for_each_outline_body(slide_list, |key, records| {
        if key == Some((slide_persist_id, body)) {
            selected += 1;
            if let Some(rewritten) = edit(records)? {
                changed = true;
                list.extend_from_slice(&rewritten);
                return Ok(());
            }
        }
        for record in records {
            list.extend_from_slice(record);
        }
        Ok(())
    })?;
    match selected {
        0 => return Err(Error::Refused(Refusal::NoTextAtom)),
        1 => {},
        _ => return Err(Error::Refused(Refusal::AmbiguousTextbox)),
    }
    if !changed {
        return Ok(None);
    }
    let list = rebuild(slide_list, &list)?;
    let mut data = Vec::with_capacity(drawing_payload(document)?.len() + 64);
    for child in children(document)? {
        let child = child?;
        if std::ptr::eq(child.as_ptr(), slide_list.as_ptr()) {
            data.extend_from_slice(&list);
        } else {
            data.extend_from_slice(child);
        }
    }
    rebuild(document, &data).map(Some).map_err(Into::into)
}

/// The UTF-16 length of a body's text.
fn text_units(records: &[&[u8]]) -> Result<usize> {
    for record in records {
        let kind = record_type(record)?;
        if kind == RecordType::TextCharsAtom as u16 {
            return super::text_units(TextKind::Chars, drawing_payload(record)?.len());
        }
        if kind == RecordType::TextBytesAtom as u16 {
            return Ok(drawing_payload(record)?.len());
        }
    }
    Err(Error::Refused(Refusal::NoTextAtom))
}

/// Replace a single run using its original UTF-16 boundaries. A common
/// prefix or suffix still belongs to that run, even when the edit looks
/// like an insertion at the start of the next run.
pub(crate) fn replace_run(
    records: &[&[u8]],
    range: std::ops::Range<usize>,
    value: &str,
    limits: InteractionLimits,
) -> Result<Option<Vec<u8>>> {
    let body = parse_body(records.iter().copied(), limits)?;
    let old = body.text.encode_utf16().collect::<Vec<_>>();
    let selected = old
        .get(range.clone())
        .filter(|piece| !piece.is_empty())
        .ok_or(Error::Refused(Refusal::DependencyClosure))?;
    if selected.contains(&13)
        || selected.contains(&11)
        || !body
            .runs
            .iter()
            .any(|r| r.start <= range.start && range.end <= r.start + r.length)
    {
        return Err(Error::Refused(Refusal::DependencyClosure));
    }
    String::from_utf16(selected).map_err(|_| Error::Refused(Refusal::IncompatibleEncoding))?;
    if value.encode_utf16().eq(selected.iter().copied()) {
        return Ok(None);
    }
    let atom = super::inspect_text_records(records.iter().copied().map(Ok))?;
    let suffix = old.len() - range.end;
    let len = range
        .start
        .checked_add(value.encode_utf16().count())
        .and_then(|n| n.checked_add(suffix))
        .filter(|&n| n <= limits.max_record_payload_bytes)
        .ok_or_else(|| {
            PackageError::ResourceLimit("PPT run replacement exceeds the text limit".into())
        })?;
    let mut units = Vec::new();
    units
        .try_reserve_exact(len)
        .map_err(|_| PackageError::AllocationFailed("PPT replacement text"))?;
    units.extend_from_slice(&old[..range.start]);
    units.extend(value.encode_utf16());
    units.extend_from_slice(&old[range.end..]);
    let replacement =
        String::from_utf16(&units).map_err(|_| Error::Refused(Refusal::IncompatibleEncoding))?;
    let kind = super::replacement_kind(&replacement, atom.kind);
    if super::encoded_replacement_len(&replacement, kind)? > limits.max_record_payload_bytes {
        return Err(PackageError::ResourceLimit(
            "PPT encoded text exceeds the record limit".into(),
        )
        .into());
    }
    let change = super::body::TextChange::with_edges(&old, &units, range.start, suffix);
    if old.len() != units.len()
        && let Some(reason) = atom.resize_blocker
    {
        return Err(Error::Refused(reason));
    }
    for pin in &atom.pins {
        if pin.check(&change)?.is_some() {
            return Err(Error::Refused(Refusal::DependencyClosure));
        }
    }
    let encoded = super::encode_replacement(&replacement, kind)?;
    super::rewrite_changed_records(
        records.iter().copied().map(Ok),
        atom.kind,
        &atom.payload,
        kind,
        &encoded,
        &change,
    )
    .map(Some)
}

/// Apply a direct style without disturbing other atoms or shortening the
/// terminal paragraph mark. Shared ranges are resolved by the caller.
pub(crate) fn style_body(
    records: &[&[u8]],
    range: std::ops::Range<usize>,
    style: &TextStyle,
    limits: InteractionLimits,
    defaults: &crate::slide_order::effective::Defaults<'_>,
) -> Result<Option<Vec<u8>>> {
    let body = parse_body(records.iter().copied(), limits)?;
    let units = body.text.encode_utf16().count();
    if body.unknown_levels {
        return Err(Error::Refused(Refusal::UnsupportedDependency));
    }
    let pf = style.paragraph != ParagraphFormat::default();
    let boundary = |at: usize| {
        if at == 0 || at == units + 1 {
            return true;
        }
        let Some(prev) = body.text.encode_utf16().nth(at - 1) else {
            return false;
        };
        if pf {
            prev == 13
        } else {
            !(0xd800..=0xdbff).contains(&prev)
        }
    };
    if range.is_empty() || range.end > units + 1 || !boundary(range.start) || !boundary(range.end) {
        return Err(Error::Refused(Refusal::DependencyClosure));
    }
    let mut old = None;
    let mut text = None;
    for (i, &record) in records.iter().enumerate() {
        let kind = record_type(record)?;
        if kind == RecordType::StyleTextPropAtom as u16 && old.replace(i).is_some() {
            return Err(Error::Refused(Refusal::DependencyClosure));
        }
        if kind == RecordType::TextBytesAtom as u16 || kind == RecordType::TextCharsAtom as u16 {
            text = Some(i);
        }
        if kind == RecordType::OutlineTextRefAtom as u16 {
            return Err(Error::Refused(Refusal::DependencyClosure));
        }
    }
    let text = text.ok_or(Error::Refused(Refusal::NoTextAtom))?;
    let original = old.map(|i| records[i]);
    let defaults = defaults.text(body.text_type);
    let effective = |cf: &TextCFException, selected: std::ops::Range<usize>| {
        let mut offset = selected.start;
        let mut change = TextStyle::default();
        let mut scheme_color = style.character.color.and_then(|rgb| {
            let level = body.paragraph_style_at(offset).map_or(0, |(l, _)| l);
            defaults.scheme_color(level, cf, rgb)
        });
        while offset < selected.end {
            let idx = body
                .paragraphs
                .partition_point(|(end, _, _)| *end <= offset);
            let (end, level) = body
                .paragraphs
                .get(idx)
                .map_or((selected.end, 0), |(e, l, _)| (*e, *l));
            let local = defaults.character(style.paragraph.level.unwrap_or(level), cf, *style);
            if let Some(rgb) = style.character.color
                && defaults.scheme_color(level, cf, rgb) != scheme_color
            {
                scheme_color = None;
            }
            // A character run can cross paragraph levels. Only omit an
            // assignment when all intersecting levels already supply it.
            change.character.bold = change.character.bold.or(local.character.bold);
            change.character.italic = change.character.italic.or(local.character.italic);
            change.character.underline = change.character.underline.or(local.character.underline);
            change.character.size = change.character.size.or(local.character.size);
            change.character.color = change.character.color.or(local.character.color);
            change.font = change.font.or(local.font);
            change.east_asian_font = change.east_asian_font.or(local.east_asian_font);
            change.baseline = change.baseline.or(local.baseline);
            offset = end;
        }
        let applied = cf.styled(&change);
        if let Some(index) = scheme_color.filter(|_| change.character.color.is_some()) {
            applied.with_color_index(index)
        } else {
            applied
        }
    };
    let mut style_bytes = if pf
        && (original.is_some()
            || defaults.paragraph(0, &Default::default(), style.paragraph)
                != ParagraphFormat::default())
    {
        Some(crate::StyleTextPropAtom::rewrite_paragraph_format(
            original,
            units,
            range.clone(),
            &style.paragraph,
            &defaults,
        )?)
    } else {
        None
    };
    if style.character != RunFormat::default()
        || style.font.is_some()
        || style.east_asian_font.is_some()
        || style.baseline.is_some()
    {
        let current = style_bytes.as_deref().or(original);
        let result = crate::StyleTextPropAtom::rewrite_character_format(
            current,
            units,
            range.start,
            range.end,
            effective,
        )?;
        if result.is_none()
            && body
                .runs
                .iter()
                .filter(|r| r.start < range.end && r.start + r.length > range.start)
                .any(|r| {
                    effective(
                        &r.format,
                        r.start.max(range.start)..(r.start + r.length).min(range.end),
                    ) != r.format
                })
        {
            return Err(Error::Refused(Refusal::UnsupportedDependency));
        }
        style_bytes = result.or(style_bytes);
    }
    let Some(bytes) = style_bytes else {
        return Ok(None);
    };
    if original == Some(bytes.as_slice()) {
        return Ok(None);
    }
    let mut data = Vec::new();
    for (i, &record) in records.iter().enumerate() {
        if Some(i) != old {
            data.extend_from_slice(record);
        }
        if i == old.unwrap_or(text) {
            data.extend_from_slice(&bytes);
        }
    }
    Ok(Some(data))
}

/// Derive the interaction family profile from the selected package source
/// profile.  Text-run readback is source-backed, so it must not silently
/// reopen an `InteractiveInfo` child with an unrelated default budget.
pub(crate) fn interaction_limits_for_source(source_limits: SourceLimits) -> InteractionLimits {
    InteractionLimits {
        max_record_bytes: source_limits.max_record_bytes(),
        max_macro_name_bytes: source_limits
            .max_record_payload_bytes()
            .min(InteractionLimits::default().max_macro_name_bytes),
        max_events: source_limits.max_events(),
        max_depth: source_limits.max_depth(),
        max_record_payload_bytes: source_limits.max_record_payload_bytes(),
        max_aggregate_payload_bytes: source_limits.max_aggregate_payload_bytes(),
    }
}

/// The body with its click hyperlink over exactly `start..end` replaced by
/// `click` (an `InteractiveInfo` container) or removed; `None` when nothing
/// changes. A click over an overlapping, different range refuses.
pub(crate) fn link_body(
    records: &[&[u8]],
    start: usize,
    end: usize,
    click: Option<&[u8]>,
    limits: &SourceLimits,
) -> Result<Option<Vec<u8>>> {
    use crate::text_interaction::{TextInteraction, TextRange};
    let units = u32::try_from(text_units(records)?)
        .map_err(|_| Error::Refused(Refusal::DependencyClosure))?;
    let position = |v| u32::try_from(v).map_err(|_| Error::Refused(Refusal::DependencyClosure));
    let range = TextRange::new(position(start)?, position(end)?)?;
    range.validate_for_text(units)?;
    if click.is_some() {
        // A field owns its character and is expanded at presentation time.
        // A text link over that position disappears during import.
        for pin in super::body::positioned_ranges(records.iter().copied(), units as usize + 1)? {
            if let super::body::PositionedRange::Field {
                position, record, ..
            } = pin
                && (start..end).contains(&position)
            {
                return Err(Error::Refused(Refusal::TextRangeDependency { record }));
            }
        }
    }
    let bounds = crate::text_interaction::limits_for_source(*limits);
    let mut parsed = records
        .iter()
        .map(|bytes| crate::Record::parse_strict_with_limits(bytes, 0, *limits).map(|(r, _)| r))
        .collect::<crate::package::Result<Vec<_>>>()?;
    let pairs = TextInteraction::parse_records(&parsed, units, bounds)?;
    let mut owner = None;
    let first = parsed
        .iter()
        .position(|r| r.record_type == RecordType::InteractiveInfo);
    // Producers also put TextSpecInfoAtom after the interaction block.
    // Insert in that block, never past an existing terminal record.
    let mut insert = first.map_or_else(
        || {
            parsed
                .iter()
                .rposition(|r| {
                    !matches!(
                        r.record_type,
                        RecordType::TextRulerAtom
                            | RecordType::TextSpecInfoAtom
                            | RecordType::MasterTextPropAtom
                    )
                })
                .map_or(0, |i| i + 1)
        },
        |at| at + 2 * pairs.len(),
    );
    for (i, pair) in pairs.iter().enumerate() {
        let at = first.ok_or(Error::Refused(Refusal::DependencyClosure))? + i * 2;
        if pair.range.begin() > range.begin() {
            insert = insert.min(at);
        }
        if pair.interaction.trigger != crate::InteractionTrigger::Click {
            continue;
        }
        if pair.range == range {
            if owner.replace(at).is_some() {
                return Err(Error::Refused(Refusal::DependencyClosure));
            }
        } else if pair.range.begin() < range.end() && pair.range.end() > range.begin() {
            return Err(Error::Refused(Refusal::DependencyClosure));
        }
    }
    if owner.is_none() && click.is_none() {
        return Ok(None);
    }
    let at = owner.unwrap_or(insert);
    let next = at + if owner.is_some() { 2 } else { 0 };
    let replacement = if let Some(click) = click {
        let interaction = Interaction::parse_bytes(click, &bounds.interaction)?;
        TextInteraction::new(range, interaction)?.to_bytes_for_text(units, bounds)?
    } else {
        Vec::new()
    };
    let incoming = super::ChildRecords {
        payload: &replacement,
        offset: 0,
    }
    .map(|bytes| {
        crate::Record::parse_strict_with_limits(bytes?, 0, *limits).map(|(record, _)| record)
    })
    .collect::<crate::package::Result<Vec<_>>>()?;
    parsed.splice(at..next, incoming);
    TextInteraction::parse_records(&parsed, units, bounds)?;
    let mut data = Vec::new();
    for r in &records[..at] {
        data.extend_from_slice(r);
    }
    data.extend_from_slice(&replacement);
    for r in &records[next..] {
        data.extend_from_slice(r);
    }
    Ok(Some(data))
}
