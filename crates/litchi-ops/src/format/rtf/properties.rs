//! Values of the RTF property tables.

use super::Rtf;
use litchi_core::Position;
use litchi_rtf::field::Field;
use litchi_rtf::list::{List, ListLevel, ListOverride};
use litchi_rtf::style::Style;
use litchi_rtf::table::{Cell, Row, Table};
use litchi_rtf::text::ParagraphFormat;
use litchi_rtf::{Annotation, HeaderFooter, Note, Picture};
use std::borrow::Cow;

/// The values of an RTF node's `format` member, in its kind's property-table
/// order. Every value borrows the retained native package.
#[derive(Debug, Clone, Copy)]
pub(crate) enum Props<'a> {
    Document(&'a litchi_rtf::metadata::Info<'a>),
    Paragraph {
        doc: &'a Rtf,
        paragraph: litchi_rtf::text::Paragraph<'a>,
    },
    Run {
        doc: &'a Rtf,
        text: &'a str,
        format: litchi_rtf::text::Format<'a>,
    },
    StoryParagraph {
        doc: &'a Rtf,
        text: Option<&'a str>,
        format: ParagraphFormat<'a>,
    },
    Column(&'a Table<'a>, usize),
    Table(&'a Table<'a>),
    Row(&'a Row<'a>),
    Cell {
        doc: &'a Rtf,
        value: &'a Cell<'a>,
        width: Option<i32>,
    },
    Story {
        doc: &'a Rtf,
        value: &'a HeaderFooter<'a>,
    },
    Note {
        doc: &'a Rtf,
        number: usize,
        value: &'a Note<'a>,
    },
    Comment(&'a Annotation<'a>),
    Hyperlink(&'a Rtf, usize),
    Equation(&'a Rtf, usize),
    Permission(Option<&'a str>),
    Revision(&'a Rtf, &'a litchi_rtf::review::TrackedChange),
    FormField(&'a Rtf, usize),
    Ole(&'a Rtf, usize),
    Picture(&'a Picture<'a>),
    Style {
        doc: &'a Rtf,
        style: &'a Style<'a>,
        position: Position,
    },
    AbstractNum(&'a List<'a>),
    Num(&'a ListOverride),
    Level(&'a ListLevel<'a>),
    Section(&'a litchi_rtf::Section<'a>),
    Bookmark(&'a litchi_rtf::Bookmark<'a>),
    Field(&'a Field<'a>),
    Toc(&'a Field<'a>),
    Break(litchi_rtf::edit::BreakKind),
    Tab(litchi_rtf::TabStop),
    ShapeTextBox(&'a litchi_rtf::Shape<'a>),
    LegacyTextBox(&'a litchi_rtf::LegacyTextBox<'a>),
    Shape(&'a litchi_rtf::Shape<'a>),
}

impl<'a> Props<'a> {
    /// The value at `index` of the kind's property table, if the node has it.
    #[allow(
        clippy::too_many_lines,
        reason = "one flat projection per native kind keeps the table order visible"
    )]
    pub(crate) fn get(&self, index: usize) -> Option<crate::node::Value<'a>> {
        use crate::node::Value;
        use crate::value::Length;
        let int = |value: usize| i64::try_from(value).ok().map(Value::Int);
        match *self {
            Self::Permission(id) => id.filter(|_| index == 0).map(Value::from),
            Self::Document(info) => super::document::get(info, index),
            Self::Paragraph { doc, paragraph } => {
                if index == 0 {
                    return Some(Value::Text(
                        paragraph
                            .as_str()
                            .map_or_else(|| Cow::Owned(paragraph.to_text()), Cow::Borrowed),
                    ));
                }
                paragraph_value(doc, paragraph.format(), index)
            },
            Self::Run { doc, text, format } => match index {
                0 => Some(Value::Text(Cow::Borrowed(text))),
                1 => format
                    .font()
                    .map(|font| Value::Text(Cow::Borrowed(font.name()))),
                2 => Some(Value::Length(Length::from_half_points(i32::from(
                    format.size().get(),
                )))),
                3 => Some(Value::Bool(format.bold())),
                4 => Some(Value::Bool(format.italic())),
                5 => paint(format.foreground()?),
                6 => Some(Value::Token(super::underline_name(format.underline()))),
                7 => Some(Value::Bool(format.strike())),
                8 => Some(Value::Bool(format.double_strike())),
                9 => Some(Value::Bool(format.hidden())),
                10 => Some(Value::Bool(format.all_caps())),
                11 => Some(Value::Bool(format.small_caps())),
                12 => Some(Value::Bool(format.outline())),
                13 => format.character_style().and_then(|id| {
                    super::stories::style_name(doc, litchi_rtf::style::Kind::Character, id)
                        .map(|name| Value::Text(Cow::Borrowed(name)))
                }),
                14 => Some(Value::Bool(
                    format.baseline() == litchi_rtf::text::Baseline::Superscript,
                )),
                15 => Some(Value::Bool(
                    format.baseline() == litchi_rtf::text::Baseline::Subscript,
                )),
                16 => Some(script(format)),
                17 => Some(spacing(format)),
                18 => paint(format.highlight()?),
                19 => paint(format.underline_paint()?),
                20 => paint(format.shading_background()?),
                21 => Some(Value::Bool(format.shadow())),
                22 => Some(Value::Bool(format.emboss())),
                23 => Some(Value::Bool(format.imprint())),
                24 => Some(Value::Bool(format.no_proof())),
                25 => Some(Value::Bool(
                    format.direction()? == litchi_rtf::TextDirection::RightToLeft,
                )),
                _ => super::scripts::read(doc, Some(format), None, index),
            },
            Self::StoryParagraph { doc, text, format } => match index {
                0 => Some(Value::Text(Cow::Borrowed(text?))),
                _ => paragraph_value(doc, format, index),
            },
            Self::Column(table, c) => {
                let (row, rows) = table.rows().split_first()?;
                let width = cell_width(row, c)?;
                rows.iter()
                    .all(|r| cell_width(r, c) == Some(width))
                    .then(|| Value::Length(Length::from_twips(width)))
            },
            Self::Table(table) => match index {
                0 => int(table.row_count()),
                1 => int(table.rows().iter().map(Row::cell_count).max().unwrap_or(0)),
                2 | 3 | 4 | 6 => {
                    let read = |row: &Row<'_>| match index {
                        2 => Some(Value::Token(match row.layout().alignment? {
                            litchi_rtf::TableRowAlignment::Left => "left",
                            litchi_rtf::TableRowAlignment::Center => "center",
                            litchi_rtf::TableRowAlignment::Right => "right",
                        })),
                        3 => row
                            .geometry()
                            .indent()
                            .filter(|i| i.unit() == litchi_rtf::TableIndentUnit::Twips)
                            .map(|i| Value::Int(i.value().into())),
                        4 => row
                            .geometry()
                            .preferred_width()
                            .filter(|w| w.unit() == litchi_rtf::TablePreferredWidthUnit::Twips)?
                            .value()
                            .map(|n| Value::Length(Length::from_twips(n.into()))),
                        _ => cell_spacing(row),
                    };
                    let mut rows = table.rows().iter();
                    let first = read(rows.next()?)?;
                    rows.all(|row| read(row).as_ref() == Some(&first))
                        .then_some(first)
                },
                _ => None,
            },
            Self::Row(row) => match index {
                0 => Some(Value::Bool(row.layout().header)),
                1 => Some(Value::Bool(row.layout().keep_together)),
                2 => match row.geometry().height() {
                    litchi_rtf::table::TableRowHeight::Automatic => None,
                    litchi_rtf::table::TableRowHeight::Minimum(twips)
                    | litchi_rtf::table::TableRowHeight::Exact(twips) => {
                        Some(Value::Length(Length::from_twips(i32::from(twips))))
                    },
                },
                4 => cell_spacing(row),
                5 => Some(Value::Token(match row.geometry().height() {
                    litchi_rtf::TableRowHeight::Automatic => "auto",
                    litchi_rtf::TableRowHeight::Exact(_) => "exact",
                    litchi_rtf::TableRowHeight::Minimum(_) => "atLeast",
                })),
                _ => None,
            },
            Self::Cell {
                doc,
                value: cell,
                width,
            } => match index {
                0 => Some(Value::Text(Cow::Borrowed(cell.text()))),
                1 => width.map(|twips| Value::Length(Length::from_twips(twips))),
                2 => cell.layout().vertical_alignment.map(|alignment| {
                    Value::Token(match alignment {
                        litchi_rtf::table::TableCellVerticalAlignment::Top => "top",
                        litchi_rtf::table::TableCellVerticalAlignment::Center => "center",
                        litchi_rtf::table::TableCellVerticalAlignment::Bottom => "bottom",
                    })
                }),
                3 => cell.merge().vertical.map(merge_name),
                4 => cell.merge().horizontal.map(merge_name),
                5 => {
                    let shade = cell.shading();
                    let index = if shade.amount == Some(10_000) {
                        shade.foreground_color?
                    } else {
                        shade.background_color?
                    };
                    paint(doc.0.package.colors().at(usize::from(index))?)
                },
                6 => Some(Value::Bool(cell.layout().no_wrap)),
                7 | 8 => Some(Value::Bool(cell.layout().fit_text)),
                9 => Some(Value::Bool(cell.layout().hide_mark)),
                10 => {
                    use litchi_rtf::TableCellTextFlow as Flow;
                    Some(Value::Token(match cell.layout().text_flow? {
                        Flow::LeftToRightTopToBottom => "lrTb",
                        Flow::RightToLeftTopToBottom => "tbRl",
                        Flow::LeftToRightBottomToTop => "btLr",
                        Flow::LeftToRightTopToBottomVertical => "lrTbV",
                        Flow::TopToBottomRightToLeftVertical => "tbRlV",
                    }))
                },
                11..=14 => {
                    let p = cell.padding();
                    // Word swaps the top and left cell controls (including their
                    // units). The native RTF reader retains their literal names.
                    let side = [p.left, p.bottom, p.top, p.right]
                        .get(index - 11)
                        .copied()?;
                    (side.unit == Some(litchi_rtf::TableDistanceUnit::Twips))
                        .then_some(Value::Int(side.value?.into()))
                },
                _ => None,
            },
            Self::Story { doc, value } => match index {
                1 => Some(Value::Token(super::stories::story_type(value.header_type))),
                8 => {
                    let format = ParagraphFormat::retained(&value.paragraphs.first()?.paragraph);
                    Some(Value::Token(super::alignment_name(format.alignment())))
                },
                _ => look(doc, &value.paragraphs.first()?.formatting, index),
            },
            Self::Note { doc, number, value } => match index {
                1 => int(number),
                _ => look(doc, &value.formatting, index),
            },
            Self::Comment(comment) => match index {
                1 => Some(Value::Text(Cow::Borrowed(comment.author.as_ref()))),
                2 => Some(Value::Text(Cow::Borrowed(comment.initials.as_ref()))),
                3 => comment
                    .date
                    .as_deref()
                    .map(|date| Value::Text(Cow::Borrowed(date))),
                _ => None,
            },
            Self::Hyperlink(file, i) => super::links::get(file, i, index),
            Self::Revision(file, change) => super::revision::get(file.package(), change, index),
            Self::FormField(file, i) => super::forms::value(file, i, index),
            Self::Ole(file, i) => super::ole::value(file, i, index),
            Self::Equation(file, i) => super::equation::get(file.package(), i, index),
            Self::Picture(picture) => match index {
                0 | 1 => picture.display_twips()[index]
                    .map(Length::from_twips)
                    .map(Value::Length),
                3 => picture
                    .alt_text()
                    .filter(|s| !s.is_empty())
                    .map(|s| Value::Text(Cow::Borrowed(s))),
                4 => Some(Value::Text(Cow::Owned(
                    picture
                        .crop_percentages()?
                        .map(|n| (f64::from(n) / 1000.0).to_string())
                        .join(","),
                ))),
                2 => Some(Value::Token(match picture.image_type {
                    litchi_rtf::ImageType::Png => "png",
                    litchi_rtf::ImageType::Jpeg => "jpeg",
                    litchi_rtf::ImageType::Emf => "emf",
                    litchi_rtf::ImageType::Wmf => "wmf",
                    litchi_rtf::ImageType::Pict => "pict",
                    litchi_rtf::ImageType::Dib => "dib",
                    litchi_rtf::ImageType::Unknown => "unknown",
                })),
                _ => None,
            },
            Self::Style {
                doc,
                style,
                position,
            } => {
                use litchi_rtf::style::Property as P;
                let package = &doc.0.package;
                let source = |property| package.style_property_source(position, property);
                let paragraph = |property| source(property)?.paragraph.as_ref();
                let character = |property| Some(package.body().style_format(source(property)?));
                let named = |id: Option<u16>| {
                    id.and_then(|id| super::stories::style_name(doc, style.style_type, id))
                        .map(|name| Value::Text(Cow::Borrowed(name)))
                };
                match index {
                    0 => Some(Value::Text(Cow::Borrowed(style.name.as_ref()))),
                    1 => Some(Value::Token(match style.style_type {
                        litchi_rtf::style::Kind::Paragraph => "paragraph",
                        litchi_rtf::style::Kind::Character => "character",
                        litchi_rtf::style::Kind::Section => "section",
                        litchi_rtf::style::Kind::Table => "table",
                    })),
                    2 => Some(Value::Int(i64::from(style.id))),
                    3 => named(style.based_on),
                    4 => named(style.next_style),
                    5 => Some(Value::Token(super::alignment_name(
                        paragraph(P::Alignment)?.alignment,
                    ))),
                    6 => Some(Value::Length(Length::from_twips(
                        paragraph(P::SpaceBefore)?.spacing.before,
                    ))),
                    7 => Some(Value::Length(Length::from_twips(
                        paragraph(P::SpaceAfter)?.spacing.after,
                    ))),
                    8 => Some(Value::Bool(paragraph(P::KeepTogether)?.keep_together)),
                    9 => Some(Value::Bool(paragraph(P::KeepNext)?.keep_next)),
                    10 => Some(Value::Bool(
                        paragraph(P::PageBreakBefore)?.page_break_before,
                    )),
                    11 => Some(Value::Bool(paragraph(P::WidowControl)?.widow_control)),
                    12 => Some(Value::Int(i64::from(
                        paragraph(P::OutlineLevel)?.outline_level?,
                    ))),
                    13 => Some(Value::Text(Cow::Borrowed(
                        character(P::Font)?.font()?.name(),
                    ))),
                    14 => Some(Value::Length(Length::from_half_points(i32::from(
                        character(P::Size)?.size().get(),
                    )))),
                    15 => Some(Value::Bool(character(P::Bold)?.bold())),
                    16 => Some(Value::Bool(character(P::Italic)?.italic())),
                    17 => Some(Value::Token(super::underline_name(
                        character(P::Underline)?.underline(),
                    ))),
                    18 => Some(Value::Bool(character(P::Strike)?.strike())),
                    19 => Some(Value::Bool(character(P::DoubleStrike)?.double_strike())),
                    20 => Some(Value::Bool(character(P::Caps)?.all_caps())),
                    21 => Some(Value::Bool(character(P::SmallCaps)?.small_caps())),
                    22 => Some(Value::Bool(character(P::Hidden)?.hidden())),
                    23 => Some(script(character(P::Baseline)?)),
                    24 => Some(spacing(character(P::Expansion)?)),
                    25 => paint(character(P::Color)?.foreground()?),
                    26..=41 => super::scripts::read(doc, None, Some(position), index),
                    50 if style.is_character_style() => {
                        paint(character(P::RunFill)?.shading_background()?)
                    },
                    61 => Some(Value::Bool(character(P::Outline)?.outline())),
                    62 => paint(character(P::Highlight)?.highlight()?),
                    63 => paint(character(P::UnderlineColor)?.underline_paint()?),
                    64 => Some(Value::Bool(character(P::Shadow)?.shadow())),
                    65 => Some(Value::Bool(character(P::Emboss)?.emboss())),
                    66 => Some(Value::Bool(character(P::Imprint)?.imprint())),
                    67 => Some(Value::Bool(character(P::NoProof)?.no_proof())),
                    68 => Some(Value::Bool(
                        character(P::RunDirection)?.direction()?
                            == litchi_rtf::TextDirection::RightToLeft,
                    )),
                    _ => {
                        let (key, i) = match index {
                            42 => (P::LeftIndent, 4),
                            43 => (P::RightIndent, 5),
                            44 => (P::FirstLineIndent, 6),
                            45 => (P::FirstLineIndent, 15),
                            46 => (P::AutoBefore, 16),
                            47 => (P::AutoAfter, 17),
                            48 => (P::Contextual, 18),
                            49..=50 => (P::Shading, index - 30),
                            51..=56 => (P::Borders, index - 30),
                            57 => (P::Tabs, 27),
                            58 => (P::Direction, 28),
                            59..=60 => (P::LineSpacing, index - 30),
                            71 => (P::ListOverride, 11),
                            72 => (P::ListLevel, 12),
                            _ => return None,
                        };
                        paragraph_value(doc, ParagraphFormat::retained(paragraph(key)?), i)
                    },
                }
            },
            Self::AbstractNum(list) => match index {
                0 => Some(Value::Int(i64::from(list.id))),
                1 => {
                    (!list.name.is_empty()).then(|| Value::Text(Cow::Borrowed(list.name.as_ref())))
                },
                2 => int(list.levels.len()),
                _ => None,
            },
            Self::Num(list) => match index {
                0 => Some(Value::Int(i64::from(list.index))),
                1 => Some(Value::Int(i64::from(list.list_id))),
                2 => Some(Value::Int(i64::from(list.levels.first()?.start_at?))),
                _ => None,
            },
            Self::Level(level) => match index {
                0 => Some(Value::Int(i64::from(level.level))),
                1 => Some(Value::Token(number_format(level.level_type))),
                2 => Some(Value::Text(super::level_text(&level.number_text))),
                3 => Some(Value::Int(i64::from(level.start_at))),
                4 => Some(Value::Int(i64::from(level.left_indent?))),
                _ => None,
            },
            Self::Section(section) => super::parts::section_value(&section.properties, index),
            Self::Bookmark(bookmark) => match index {
                0 | 1 => Some(Value::Text(Cow::Borrowed(bookmark.name.as_ref()))),
                _ => None,
            },
            Self::Field(field) => super::parts::field_value(field, index),
            Self::Toc(field) => super::parts::toc_value(field, index),
            Self::Break(kind) => (index == 0).then(|| Value::Token(super::breaks::name(kind))),
            Self::Tab(stop) => super::parts::tab_value(stop, index),
            Self::ShapeTextBox(shape) => match index {
                0 => twips_length(shape.geometry.width),
                1 => twips_length(shape.geometry.height),
                _ => None,
            },
            Self::LegacyTextBox(text_box) => match index {
                0 => text_box.width.and_then(twips_length),
                1 => text_box.height.and_then(twips_length),
                _ => None,
            },
            Self::Shape(shape) => super::parts::shape_value(shape, index),
        }
    }
}

/// A paragraph's value at `index` of the property table, except its text.
fn paragraph_value<'a>(
    doc: &'a Rtf,
    format: ParagraphFormat<'a>,
    index: usize,
) -> Option<crate::node::Value<'a>> {
    use crate::node::Value;
    use crate::value::Length;
    let layout = format.layout();
    match index {
        1 => Some(Value::Token(super::alignment_name(format.alignment()))),
        2 => Some(Value::Length(Length::from_twips(layout.space_before()))),
        3 => Some(Value::Length(Length::from_twips(layout.space_after()))),
        4 => Some(Value::Length(Length::from_twips(layout.left_indent()))),
        5 => Some(Value::Length(Length::from_twips(layout.right_indent()))),
        6 => Some(Value::Length(Length::from_twips(
            layout.first_line_indent(),
        ))),
        7 => Some(Value::Bool(layout.keep_with_next())),
        8 => Some(Value::Bool(layout.keep_together())),
        9 => Some(Value::Bool(layout.page_break_before())),
        10 => format
            .style()
            .and_then(|id| super::paragraph::style(doc, id))
            .map(Value::Text),
        11 => format.list_override().map(|id| Value::Int(i64::from(id))),
        12 => format
            .list_level()
            .or_else(|| format.list_override().filter(|&id| id > 0).map(|_| 0))
            .map(|level| Value::Int(i64::from(level))),
        13 => format
            .outline_level()
            .map(|level| Value::Int(i64::from(level))),
        14 => Some(Value::Bool(format.widow_control())),
        15 => layout
            .first_line_indent()
            .checked_neg()
            .filter(|n| *n > 0)
            .map(|n| Value::Length(Length::from_twips(n))),
        16 => Some(Value::Bool(layout.automatic_before())),
        17 => Some(Value::Bool(layout.automatic_after())),
        18 => Some(Value::Bool(layout.contextual_spacing())),
        19..=30 => super::paragraph::get(doc, format, index),
        31 => Some(Value::Token(doc.list_level(format)?.0)),
        32 => Some(Value::Int(i64::from(doc.list_level(format)?.1))),
        33 => Some(Value::Text(Cow::Borrowed(number_format(
            doc.numbering(format)?.0,
        )))),
        _ => None,
    }
}

/// The character format at `index` of a header, footer or note, whose tables
/// hold these properties at the same places.
pub(crate) fn look<'a>(
    doc: &'a Rtf,
    raw: &'a litchi_rtf::Formatting,
    index: usize,
) -> Option<crate::node::Value<'a>> {
    use crate::node::Value;
    let format = doc.0.package.body().retained_format(raw);
    match index {
        2 => format
            .font()
            .map(|font| Value::Text(Cow::Borrowed(font.name()))),
        3 => Some(Value::Length(crate::value::Length::from_half_points(
            i32::from(format.size().get()),
        ))),
        4 => Some(Value::Bool(format.bold())),
        5 => Some(Value::Bool(format.italic())),
        6 => paint(format.foreground()?),
        7 => Some(Value::Token(super::underline_name(format.underline()))),
        10..=15 => {
            let offset = if index == 10 { 0 } else { index - 8 };
            super::scripts::read(doc, Some(format), None, super::scripts::START + offset)
        },
        _ => None,
    }
}

pub(super) fn cell_width(row: &Row<'_>, index: usize) -> Option<i32> {
    let cell = row.cells().get(index)?;
    if let Some(width) = cell.preferred_width()
        && width.unit() == litchi_rtf::TablePreferredWidthUnit::Twips
    {
        return width.value().map(i32::from);
    }
    let previous = match index.checked_sub(1) {
        Some(previous) => row.cells().get(previous)?.right_boundary()?,
        None => row.geometry().left_edge_twips().unwrap_or(0),
    };
    cell.right_boundary()?
        .checked_sub(previous)
        .filter(|width| *width > 0)
}

fn cell_spacing(row: &Row<'_>) -> Option<crate::node::Value<'static>> {
    let d = row.spacing();
    (d.top.unit == Some(litchi_rtf::TableDistanceUnit::Twips)
        && d.top == d.bottom
        && d.top == d.left
        && d.top == d.right)
        .then_some(crate::node::Value::Int(d.top.value?.into()))
}

pub(super) fn paint(value: litchi_rtf::color::Value) -> Option<crate::node::Value<'static>> {
    use crate::value::Color;
    Some(crate::node::Value::Color(match value {
        litchi_rtf::color::Value::Automatic => Color::AUTO,
        litchi_rtf::color::Value::Rgb(color) => {
            Color::rgb(color.red(), color.green(), color.blue())
        },
        _ => return None,
    }))
}

fn script(format: litchi_rtf::text::Format<'_>) -> crate::node::Value<'static> {
    use litchi_rtf::text::Baseline;
    crate::node::Value::Token(match format.baseline() {
        Baseline::Superscript => "superscript",
        Baseline::Subscript => "subscript",
        _ => "baseline",
    })
}

// RTF 1.9.1 Character Formatting Properties. expnd is in quarter points
// and expndtw is in twentieths of a point.
fn spacing(format: litchi_rtf::text::Format<'_>) -> crate::node::Value<'static> {
    use litchi_rtf::text::Expansion;
    crate::node::Value::Length(crate::value::Length::from_twips(match format.expansion() {
        Expansion::None => 0,
        Expansion::Twips(n) => i32::from(n),
        Expansion::QuarterPoints(n) => 5 * i32::from(n),
    }))
}

/// A nonnegative twips extent as a length. Negative values read as absent.
fn twips_length(twips: i32) -> Option<crate::node::Value<'static>> {
    (twips >= 0).then(|| crate::node::Value::Length(crate::value::Length::from_twips(twips)))
}

const fn merge_name(role: litchi_rtf::table::TableCellMergeRole) -> crate::node::Value<'static> {
    crate::node::Value::Token(match role {
        litchi_rtf::table::TableCellMergeRole::First => "restart",
        litchi_rtf::table::TableCellMergeRole::Continuation => "continue",
    })
}

pub(crate) const fn number_format(kind: litchi_rtf::list::ListLevelType) -> &'static str {
    use litchi_rtf::list::ListLevelType as T;
    match kind {
        T::Decimal => "decimal",
        T::UpperRoman => "upperRoman",
        T::LowerRoman => "lowerRoman",
        T::UpperLetter => "upperLetter",
        T::LowerLetter => "lowerLetter",
        T::Ordinal => "ordinal",
        T::CardinalText => "cardinalText",
        T::OrdinalText => "ordinalText",
        T::Bullet => "bullet",
        T::None => "none",
        T::Other(_) => "other",
    }
}
