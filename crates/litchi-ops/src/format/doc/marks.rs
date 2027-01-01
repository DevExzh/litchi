//! DOC marks under the DOCX vocabulary: paragraph
//! `hyperlink[M]` (main-story `HYPERLINK` fields) and `tab[M]` (tab stops),
//! the document's `bookmark[N]`, `field[N]`, `toc[N]` and `section[N]`, and
//! the body's `textbox[N]` and `shape[N]`.
//!
//! Each node is read from the native tables the open parsed: `PlcfFldMom`
//! with the field text, `PlcfBkf`/`PlcfBkl` with `SttbfBkmk`, `PlcfSed` with
//! each `SEPX`, a paragraph's `sprmPChgTabsPapx` stops, `PlcftxbxTxt` and
//! `PlcfSpaMom`.

use std::borrow::Cow;
use std::collections::HashMap;

use litchi_doc::parts::pap::{TabAlignment, TabLeader, TabStop};
use litchi_doc::parts::spa::{
    ShapeAnchor, ShapeHorizontalOrigin, ShapeTextWrap, ShapeVerticalOrigin,
};
use litchi_doc::section::{
    BreakKind, LineNumberRestart, PageOrientation, Section, VerticalJustification,
};
use litchi_doc::{FieldStory, FieldText, body_text::Story};

use crate::format::field_code::instruction::operand;

use super::Doc;
use super::spec;
use crate::error::Result;
use crate::node::Value;
use crate::value::{Color, Length};

/// A main-story `HYPERLINK` field and the native values its node reads.
#[derive(Debug)]
pub(crate) struct Link {
    /// The field, its instruction and its cached result.
    pub(crate) field: FieldText,
    /// The external target (the first argument).
    url: Option<String>,
    /// `\l`: the bookmark the link jumps to.
    anchor: Option<String>,
    /// `\o`: the screen tip.
    tooltip: Option<String>,
    /// `\t`: the target frame.
    frame: Option<String>,
    /// The first run of the cached result, whose formatting the node reads.
    run: Option<litchi_doc::Run>,
}

impl Link {
    /// The link's displayed text: its cached result without field marks.
    pub(crate) fn text(&self) -> Cow<'_, str> {
        result_text(self.field.result.as_deref().unwrap_or_default())
    }
}

/// Displayed text omits field and anchor marks and retains tabs and breaks.
pub(crate) fn visible(text: &str) -> Cow<'_, str> {
    if text
        .chars()
        .any(|c| c.is_control() && !matches!(c, '\t' | '\n'))
    {
        Cow::Owned(text.chars().filter_map(visible_char).collect())
    } else {
        Cow::Borrowed(text)
    }
}

fn visible_char(c: char) -> Option<char> {
    match c {
        '\x0b' | '\x0c' | '\x0e' | '\r' => Some('\n'),
        '\t' | '\n' => Some(c),
        _ if c.is_control() => None,
        _ => Some(c),
    }
}

/// A field result as it displays: without the instructions of nested
/// fields and without field marks or other control characters.
pub(crate) fn result_text(text: &str) -> Cow<'_, str> {
    if !text.contains('\u{13}') {
        return visible(text);
    }
    // One entry per open nested field: `true` while in its instruction.
    let mut stack: Vec<bool> = Vec::new();
    let mut output = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '\u{13}' => stack.push(true),
            '\u{14}' => {
                if let Some(top) = stack.last_mut() {
                    *top = false;
                }
            },
            '\u{15}' => {
                stack.pop();
            },
            _ if stack.iter().any(|instruction| *instruction) => {},
            _ => output.extend(visible_char(character)),
        }
    }
    Cow::Owned(output)
}

/// The instruction's keyword (`HYPERLINK`, `TOC`), upper-cased.
pub(crate) fn keyword(instruction: &str) -> Option<String> {
    instruction
        .split_whitespace()
        .next()
        .map(str::to_ascii_uppercase)
}

/// Every main-story field, in start order.
pub(crate) fn fields(doc: &Doc) -> Result<Vec<FieldText>> {
    let mut fields: Vec<FieldText> = doc
        .reader()?
        .fields()?
        .into_iter()
        .filter(|field| field.field.story == FieldStory::Main)
        .collect();
    if !doc.parsed().deleted_ranges().is_empty() {
        for field in &mut fields {
            super::tracked::project_result(doc, field);
        }
    }
    fields.sort_by_key(|field| field.field.start_cp);
    Ok(fields)
}

/// The fields outside other fields of the main story, the notes and the
/// headers and footers, by the CP of their first character in the document.
pub(crate) fn outer_fields(doc: &Doc) -> Result<HashMap<u32, FieldText>> {
    let reader = doc.reader()?;
    let mut fields = HashMap::new();
    for mut text in reader.fields()? {
        let story = match text.field.story {
            FieldStory::Main => Story::Main,
            FieldStory::Header => Story::Header,
            FieldStory::Footnote => Story::Footnote,
            FieldStory::Endnote => Story::Endnote,
            _ => continue,
        };
        let Some(range) = reader.story_range(story)? else {
            continue;
        };
        if text.field.nesting_depth != 0 {
            continue;
        }
        let origin = range.start();
        text.field.start_cp += origin;
        text.field.end_cp += origin;
        if let Some(separator) = &mut text.field.separator_cp {
            *separator += origin;
        }
        super::tracked::project_result(doc, &mut text);
        fields.insert(text.field.start_cp, text);
    }
    Ok(fields)
}

/// Whether the first page of the first section, and even pages, have their
/// own headers and footers.
pub(crate) fn page_switches(doc: &Doc, index: usize) -> [bool; 2] {
    let reader = doc.parsed();
    let field = litchi_doc::section::LayoutField::FacingPages;
    [
        reader
            .sections()
            .get(index)
            .is_some_and(|section| section.behavior.different_first_page),
        reader.layout_value(field).is_some_and(|value| value != 0),
    ]
}

/// Every main-story `TOC` field, in start order.
pub(super) fn tocs(doc: &Doc) -> Result<Vec<FieldText>> {
    Ok(fields(doc)?
        .into_iter()
        .filter(|field| keyword(&field.instruction).as_deref() == Some("TOC"))
        .collect())
}

/// The `HYPERLINK` fields that start in `paragraph`, in order.
pub(super) fn links(doc: &Doc, paragraph: &litchi_doc::Paragraph) -> Result<Vec<Link>> {
    let Some(range) = paragraph.cp_range() else {
        return Ok(Vec::new());
    };
    let mut links = Vec::new();
    let mut runs = None;
    for field in fields(doc)? {
        let start = field.field.start_cp;
        if start < range.start() || start >= range.end() {
            continue;
        }
        if field.field.field_type != litchi_doc::FieldType::Hyperlink {
            continue;
        }
        // Producers leave stray control characters (an object anchor, a
        // revision mark) in the instruction; the leaf parse reads the
        // instruction without them.
        let link = match field.hyperlink_field() {
            Some(link) => Some(link),
            None => {
                let mut clean = field.clone();
                clean.instruction = visible(&field.instruction).into_owned();
                clean.hyperlink_field()
            },
        };
        let Some(link) = link else {
            continue;
        };
        let owned = |value: Option<&str>| value.map(str::to_owned);
        let (url, anchor, tooltip, frame) = (
            owned(link.external_target()),
            owned(link.bookmark()),
            owned(link.screen_tip()),
            owned(link.target_frame()),
        );
        let run = match field.field.result_range() {
            Some((from, to)) if from < to => {
                if runs.is_none() {
                    runs = Some(paragraph.runs()?);
                }
                runs.as_ref().and_then(|runs| {
                    runs.iter()
                        .find(|run| {
                            run.cp_range()
                                .is_some_and(|span| span.start() >= from && span.start() < to)
                                && run.properties().is_revision_deleted != Some(true)
                                && run.text().is_ok_and(|text| !visible(text).is_empty())
                        })
                        .cloned()
                })
            },
            _ => None,
        };
        links.push(Link {
            field,
            url,
            anchor,
            tooltip,
            frame,
            run,
        });
    }
    Ok(links)
}

/// The value at `index` of the hyperlink table.
pub(super) fn link_value<'a>(doc: &'a Doc, link: &'a Link, index: usize) -> Option<Value<'a>> {
    let text = |value: &'a Option<String>| {
        value
            .as_deref()
            .map(|value| Value::Text(Cow::Borrowed(value)))
    };
    let run = link.run.as_ref();
    match index {
        0 => text(&link.url),
        1 => text(&link.anchor),
        2 => text(&link.tooltip),
        3 => text(&link.frame),
        4 => run.and_then(|run| {
            let name = doc.parsed().font_name(run.font_index()?).ok()??;
            Some(Value::Text(Cow::Borrowed(name)))
        }),
        5 => run
            .and_then(litchi_doc::Run::font_size)
            .map(|size| Value::Length(Length::from_half_points(i32::from(size)))),
        6 => run.and_then(litchi_doc::Run::bold).map(Value::Bool),
        7 => run.and_then(litchi_doc::Run::italic).map(Value::Bool),
        8 => run
            .and_then(litchi_doc::Run::color)
            .map(|(red, green, blue)| Value::Color(Color::rgb(red, green, blue))),
        9 => run.and_then(|run| {
            run.underline()
                .map(|_| Value::Token(spec::underline_name(run.underline_style())))
        }),
        10 => run
            .and_then(litchi_doc::Run::strikethrough)
            .map(Value::Bool),
        11 => run.and_then(|run| super::parts::run_style(doc, run)),
        _ => None,
    }
}

/// The value at `index` of the field table.
pub(super) fn field_value(field: &FieldText, index: usize) -> Option<Value<'_>> {
    match index {
        0 => keyword(&field.instruction)
            .map(|keyword| Value::Text(Cow::Owned(keyword.to_ascii_lowercase()))),
        1 => Some(match visible(&field.instruction) {
            Cow::Borrowed(text) => Value::Text(Cow::Borrowed(text.trim())),
            Cow::Owned(text) => Value::Text(Cow::Owned(text.trim().to_owned())),
        }),
        2 => field.field.end_flags.locked.then_some(Value::Bool(true)),
        3 => Some(Value::Bool(
            field.result.as_deref().is_some_and(|text| !text.is_empty()),
        )),
        4..=6 => operand(
            &visible(&field.instruction),
            ["name", "id", "format"][index - 4],
        )
        .map(|text| Value::Text(Cow::Owned(text))),
        _ => None,
    }
}

/// Whether switch `name` is present in `instruction`, and its quoted
/// argument.
fn switch(instruction: &str, name: char) -> (bool, Option<String>) {
    let mut chars = instruction.char_indices();
    while let Some((at, character)) = chars.next() {
        if character != '\\' {
            continue;
        }
        let Some((_, found)) = chars.next() else {
            break;
        };
        if !found.eq_ignore_ascii_case(&name) {
            continue;
        }
        let rest = instruction[at + 2..].trim_start();
        let value = rest
            .strip_prefix('"')
            .and_then(|quoted| quoted.find('"').map(|end| quoted[..end].to_owned()));
        return (true, value);
    }
    (false, None)
}

/// The value at `index` of the table-of-contents table.
pub(super) fn toc_value(field: &FieldText, index: usize) -> Option<Value<'static>> {
    match index {
        0 => switch(&field.instruction, 'o')
            .1
            .map(|levels| Value::Text(Cow::Owned(levels))),
        1 => Some(Value::Bool(switch(&field.instruction, 'h').0)),
        2 => Some(Value::Bool(!switch(&field.instruction, 'n').0)),
        _ => None,
    }
}

/// Whether the page break character at `at` ends a section.
pub(crate) fn ends_section(doc: &Doc, at: u32) -> Result<bool> {
    let sections = doc.reader()?.sections();
    Ok(sections
        .binary_search_by_key(&(at + 1), |section| section.start_cp)
        .is_ok())
}

/// The manual breaks of a paragraph and their document character positions.
/// The mark that ends a section is none.
pub(super) fn breaks(doc: &Doc, paragraph: &litchi_doc::Paragraph) -> Result<Vec<(char, u32)>> {
    let text = paragraph.text()?;
    let Some(range) = paragraph
        .content_cp_range()
        .filter(|_| text.contains(BREAKS))
    else {
        return Ok(Vec::new());
    };
    let mut at = range.start();
    let mut found = Vec::new();
    for mark in text.chars() {
        if BREAKS.contains(&mark) && !ends_section(doc, at)? {
            found.push((mark, at));
        }
        at += mark.len_utf16() as u32;
    }
    Ok(found)
}

const BREAKS: [char; 3] = ['\u{b}', '\u{c}', '\u{e}'];

pub(super) const fn break_value(mark: char, index: usize) -> Option<Value<'static>> {
    match index {
        0 => Some(Value::Token(match mark {
            '\u{c}' => "page",
            '\u{e}' => "column",
            _ => "textWrapping",
        })),
        _ => None,
    }
}

/// The value at `index` of the bookmark table.
pub(super) fn bookmark_value(bookmark: &litchi_doc::Bookmark, index: usize) -> Option<Value<'_>> {
    match index {
        0 => Some(Value::Text(Cow::Borrowed(bookmark.name.as_str()))),
        _ => None,
    }
}

fn twips_extent(value: impl Into<i64>) -> Option<Value<'static>> {
    i32::try_from(value.into())
        .ok()
        .map(|value| Value::Length(Length::from_twips(value)))
}

/// The value at `index` of the section table.
pub(super) fn section_value(section: &Section, index: usize) -> Option<Value<'static>> {
    let page = &section.page;
    match index {
        0 => Some(Value::Token(match section.break_kind {
            BreakKind::Continuous => "continuous",
            BreakKind::NewColumn => "nextColumn",
            BreakKind::NewPage => "nextPage",
            BreakKind::EvenPage => "evenPage",
            BreakKind::OddPage => "oddPage",
        })),
        1 => twips_extent(page.width_twips),
        2 => twips_extent(page.height_twips),
        3 => Some(Value::Token(match page.orientation {
            PageOrientation::Portrait => "portrait",
            PageOrientation::Landscape => "landscape",
        })),
        4 => twips_extent(page.margins.top.signed_twips()),
        5 => twips_extent(page.margins.bottom.signed_twips()),
        6 => twips_extent(page.margins.left_twips),
        7 => twips_extent(page.margins.right_twips),
        8 => twips_extent(page.header_distance_twips),
        9 => twips_extent(page.footer_distance_twips),
        10 => twips_extent(page.margins.gutter_twips),
        11 => i64::try_from(section.columns.count()).ok().map(Value::Int),
        12 => section
            .columns
            .equal()
            .and_then(|(_, spacing, _)| twips_extent(spacing)),
        13 => section.columns.line_between().then_some(Value::Bool(true)),
        14 => section
            .behavior
            .different_first_page
            .then_some(Value::Bool(true)),
        15 => Some(Value::Text(Cow::Borrowed(super::parts::number_format(
            section.page_numbering.number_format,
        )))),
        16 => section
            .page_numbering
            .restart
            .then(|| Value::Int(i64::from(section.page_numbering.start_at))),
        17 => (section.line_numbering.interval > 0).then_some(Value::Token(
            match section.line_numbering.restart {
                LineNumberRestart::EachPage => "restartPage",
                LineNumberRestart::EachSection => "restartSection",
                LineNumberRestart::Continuous => "continuous",
            },
        )),
        18 => (section.line_numbering.interval > 0)
            .then(|| Value::Int(i64::from(section.line_numbering.interval))),
        19 => (section.line_numbering.interval > 0)
            .then(|| Value::Int(i64::from(section.line_numbering.distance_twips))),
        20 => section
            .behavior
            .right_to_left
            .then_some(Value::Token("rtl")),
        21 => section
            .behavior
            .right_to_left_gutter
            .then_some(Value::Bool(true)),
        22 => Some(Value::Token(match page.vertical_justification {
            VerticalJustification::Top => "top",
            VerticalJustification::Center => "center",
            VerticalJustification::Justified => "both",
            VerticalJustification::Bottom => "bottom",
        })),
        _ => None,
    }
}

/// The `ST_TabJc` spelling of a tab alignment.
pub(super) const fn tab_val(alignment: TabAlignment) -> &'static str {
    match alignment {
        TabAlignment::Left => "left",
        TabAlignment::Center => "center",
        TabAlignment::Right => "right",
        TabAlignment::Decimal => "decimal",
        TabAlignment::Bar => "bar",
        TabAlignment::List => "num",
    }
}

/// The `ST_TabTlc` spelling of a tab leader.
pub(super) const fn tab_leader(leader: TabLeader) -> &'static str {
    match leader {
        TabLeader::None | TabLeader::DefaultLeader => "none",
        TabLeader::Dots => "dot",
        TabLeader::Hyphens => "hyphen",
        TabLeader::Underline => "underscore",
        TabLeader::Heavy => "heavy",
        TabLeader::MiddleDot => "middleDot",
    }
}

/// The value at `index` of the tab table.
pub(super) fn tab_value(stop: &TabStop, index: usize) -> Option<Value<'static>> {
    match index {
        0 => Some(Value::Int(i64::from(stop.position))),
        1 => Some(Value::Token(tab_val(stop.alignment))),
        2 => (!matches!(stop.leader, TabLeader::None | TabLeader::DefaultLeader))
            .then(|| Value::Token(tab_leader(stop.leader))),
        _ => None,
    }
}

/// A text box and the floating anchor that places it.
#[derive(Debug)]
pub(crate) struct TextBox {
    pub(crate) text: String,
    pub(super) header: Option<litchi_core::Position>,
    anchor: Option<ShapeAnchor>,
}

/// The main story's text boxes, each with its anchor.
pub(super) fn text_boxes(doc: &Doc) -> Result<Vec<TextBox>> {
    let reader = doc.reader()?;
    let anchors = reader.shape_positions();
    Ok(reader
        .text_boxes()
        .into_iter()
        .map(|text_box| TextBox {
            anchor: anchors
                .iter()
                .find(|anchor| anchor.spa.shape_id == text_box.shape_id)
                .cloned(),
            text: text_box.text,
            header: None,
        })
        .collect())
}

pub(super) type HeaderBox = (ShapeAnchor, litchi_core::Position, litchi_doc::CpRange);

pub(super) fn header_boxes<'f>(parent: &super::Node<'f>) -> Result<Vec<super::Node<'f>>> {
    use super::node::Item;
    let mut out = Vec::new();
    let reader = parent.doc.parsed();
    let Item::Story { story, .. } = &parent.item else {
        return Ok(out);
    };
    let Some((origin, _)) = reader.fib().get_header_range() else {
        return Ok(out);
    };
    if reader.fib().get_header_textbox_range().is_none() {
        return Ok(out);
    }
    let cache = &parent.doc.0.header_boxes;
    if cache.get().is_none() {
        let _ = cache.set(reader.header_box_anchors()?);
    }
    let bounds = story.paragraphs();
    let (Some(start), Some(end)) = (
        bounds.first().and_then(|p| p.cp_range()),
        bounds.last().and_then(|p| p.cp_range()),
    ) else {
        return Ok(out);
    };
    let boxes = cache.get().expect("header boxes initialized");
    let first = boxes.partition_point(|(a, _, _)| a.cp < start.start().saturating_sub(origin));
    for &(anchor, pos, range) in &boxes[first..] {
        if anchor.cp >= end.end().saturating_sub(origin) {
            break;
        }
        let text = reader.current_text_in_range(range);
        let item = TextBox {
            text: text.strip_suffix('\r').unwrap_or(&text).to_owned(),
            header: Some(pos),
            anchor: Some(anchor),
        };
        out.push(parent.child(
            spec::Kind::TextBox,
            Item::TextBox(std::sync::Arc::new(item)),
            litchi_core::Position::new(out.len()),
        ));
    }
    Ok(out)
}

fn width(anchor: &ShapeAnchor) -> Option<Value<'static>> {
    twips_extent(i64::from(anchor.spa.right) - i64::from(anchor.spa.left))
}

fn height(anchor: &ShapeAnchor) -> Option<Value<'static>> {
    twips_extent(i64::from(anchor.spa.bottom) - i64::from(anchor.spa.top))
}

/// The value at `index` of the text box table.
pub(super) fn text_box_value(text_box: &TextBox, index: usize) -> Option<Value<'static>> {
    let anchor = text_box.anchor.as_ref()?;
    match index {
        0 => width(anchor),
        1 => height(anchor),
        _ => None,
    }
}

/// The value at `index` of the shape table.
pub(super) fn shape_value(anchor: &ShapeAnchor, index: usize) -> Option<Value<'static>> {
    let spa = &anchor.spa;
    match index {
        0 => width(anchor),
        1 => height(anchor),
        2 => twips_extent(spa.left),
        3 => twips_extent(spa.top),
        4 => Some(Value::Token(match spa.wrap {
            ShapeTextWrap::Around | ShapeTextWrap::Square => "square",
            ShapeTextWrap::TopAndBottom => "topAndBottom",
            ShapeTextWrap::None => "none",
            ShapeTextWrap::Tight => "tight",
            ShapeTextWrap::Through => "through",
        })),
        5 => Some(Value::Token(match spa.horizontal_origin {
            ShapeHorizontalOrigin::Margin => "margin",
            ShapeHorizontalOrigin::Page => "page",
            ShapeHorizontalOrigin::Column => "column",
        })),
        6 => Some(Value::Token(match spa.vertical_origin {
            ShapeVerticalOrigin::Margin => "margin",
            ShapeVerticalOrigin::Page => "page",
            ShapeVerticalOrigin::Paragraph => "paragraph",
        })),
        7 => spa.below_text.then_some(Value::Bool(true)),
        _ => None,
    }
}

/// The addressable body paragraph containing the anchor, or the last one
/// before it. Row marks, gaps between blocks and later stories can all
/// follow a paragraph without belonging to one.
pub(super) fn anchor_path(doc: &Doc, cp: u32) -> Option<String> {
    use litchi_core::Position;
    use litchi_doc::StoryBlockKind;

    let blocks = doc.reader().ok()?.body_blocks().ok()?;
    let end = blocks
        .iter()
        .take_while(|block| block.cp_range().start() <= cp)
        .count();
    for position in (0..end).rev() {
        let block = blocks.get(Position::new(position))?;
        let ordinal = block.ordinal();
        match block.kind() {
            StoryBlockKind::Paragraph => return Some(format!("/body/p[{}]", ordinal + 1)),
            StoryBlockKind::Table => {
                let Some(table) = blocks.table(Position::new(ordinal)).ok()? else {
                    continue;
                };
                for (r, row) in table.rows().ok()?.into_iter().enumerate().rev() {
                    for (c, cell) in row.cells().ok()?.into_iter().enumerate().rev() {
                        if cell.cp_range().is_some_and(|range| range.start() <= cp)
                            && let Some(paragraph) = cell.paragraphs().ok()?.iter().rposition(|p| {
                                p.cp_range().is_some_and(|range| range.start() <= cp)
                            })
                        {
                            return Some(format!(
                                "/body/tbl[{}]/tr[{}]/tc[{}]/p[{}]",
                                ordinal + 1,
                                r + 1,
                                c + 1,
                                paragraph + 1
                            ));
                        }
                    }
                }
            },
            _ => {},
        }
    }
    None
}
