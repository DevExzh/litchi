//! Typed property values of ODT nodes, read from the leaf on demand.

use std::borrow::Cow;
use std::fmt::Write as _;

use litchi_core::Metadata;
use litchi_odt::body::{
    Attribute, Kind as LeafKind, Node as LeafNode, ParagraphProperties, Style, TextProperties,
};

use super::node::{Node, Target};
use super::spec::Kind;
use super::write::story::Shared;
use crate::error::Result;
use crate::node::Value;
use crate::value::text::StackStr;
use crate::value::{Color, Length, LengthContext};
use litchi_odf_common::value::{ColorOrTransparent, TextAlign};

type CommentEnd = Option<(usize, Option<usize>)>;

/// Where a node's `format` values come from.
#[derive(Debug)]
pub(crate) enum Props<'a> {
    Comment(LeafNode<'a>, &'a Node<'a>, Option<CommentEnd>),
    Body(Kind, LeafNodeRef<'a>),
    Table(&'a super::Odt, LeafNode<'a>),
    Drawing(LeafNode<'a>, Box<litchi_odt::body::FrameStyle<'a>>),
    Style(StyleRef<'a>),
    Metadata(Box<Metadata>),
    Document(Box<Metadata>, &'a super::Odt),
    Settings(&'a super::Odt, usize),
    /// A part.
    Part(PartRef<'a>),
    Revision(&'a litchi_odt::parser::TrackChange),
    Empty,
}

/// A part node's handle and part, with a `Debug` that omits content.
#[derive(Clone, Copy)]
pub(crate) struct PartRef<'a> {
    odt: &'a super::Odt,
    kind: Kind,
    part: super::node::Part,
}

impl std::fmt::Debug for PartRef<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("PartRef")
            .field("kind", &self.kind)
            .finish_non_exhaustive()
    }
}

/// Per-node state shared by successive format reads. An absent
/// style is a lookup result too. Keep the two groups independent so short
/// predicates and partial iteration only decode what they reach.
pub(crate) struct LeafNodeRef<'a> {
    node: LeafNode<'a>,
    style: Option<Option<Style<'a>>>,
    /// Iterator calls use separate property groups. Cache the label here
    /// so text and map traversal share a single lookup, including misses.
    numbering: Option<Option<(litchi_odt::body::Numbering, Option<u32>, char)>>,
    /// The styles of a note's or hyperlink's text.
    shared: Option<Shared<'a>>,
}

type CellText = (litchi_odt::body::TextPropertyUpdate, Option<TextAlign>);

/// Borrow the resolved style groups while testing one candidate, skipping
/// absent properties in a step, or serializing a map.
#[derive(Default)]
pub(crate) struct Groups<'a> {
    cell: Option<Option<Box<CellText>>>,
    paragraph: Option<&'a ParagraphProperties<'static>>,
    pub(super) text: Option<&'a TextProperties<'static>>,
}

impl<'a> LeafNodeRef<'a> {
    fn new(node: LeafNode<'a>) -> Self {
        Self {
            node,
            style: None,
            numbering: None,
            shared: None,
        }
    }

    fn shared(&mut self) -> &Shared<'a> {
        self.shared.get_or_insert_with(|| {
            if self.node.kind() == LeafKind::Hyperlink {
                super::write::link::shared(self.node)
            } else {
                Shared::of(&mut self.node.text_nodes())
            }
        })
    }

    fn effective(&mut self) -> Option<Style<'a>> {
        *self.style.get_or_insert_with(|| {
            #[cfg(test)]
            LOOKUPS.set(LOOKUPS.get() + 1);
            self.node.formatting_style(&self.node.style_name()?)
        })
    }

    fn common_name(&mut self) -> Option<Cow<'a, str>> {
        let name = self.node.style_name();
        let style = *self.style.get_or_insert_with(|| {
            #[cfg(test)]
            LOOKUPS.set(LOOKUPS.get() + 1);
            self.node.formatting_style(name.as_deref()?)
        });
        match style {
            Some(style) if style.part() == litchi_odt::body::StylePart::Automatic => {
                style.parent_name()
            },
            _ => name,
        }
    }
}

#[cfg(test)]
thread_local! {
    static LABEL_LOOKUPS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static LOOKUPS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    static STYLE_READS: std::cell::Cell<(usize, usize)> = const { std::cell::Cell::new((0, 0)) };
}

fn read_paragraph<'a>(style: Style<'a>) -> &'a ParagraphProperties<'static> {
    #[cfg(test)]
    STYLE_READS.with(|counts| {
        let (paragraphs, text) = counts.get();
        counts.set((paragraphs + 1, text));
    });
    style.resolved_properties().0
}

fn read_text<'a>(style: Style<'a>) -> &'a TextProperties<'static> {
    #[cfg(test)]
    STYLE_READS.with(|counts| {
        let (paragraphs, text) = counts.get();
        counts.set((paragraphs, text + 1));
    });
    style.resolved_properties().1
}

impl std::fmt::Debug for LeafNodeRef<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("LeafNode")
    }
}

/// A style with a `Debug` that omits authored content.
#[derive(Clone, Copy)]
pub(crate) struct StyleRef<'a>(pub(crate) Style<'a>);

impl std::fmt::Debug for StyleRef<'_> {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str("Style")
    }
}

impl<'a> Props<'a> {
    pub(super) fn of(node: &'a Node<'a>) -> Result<Self> {
        Ok(match node.target {
            Target::Body(..) => match node.leaf() {
                Some(leaf)
                    if matches!(node.kind, Kind::Picture | Kind::TextBox)
                        && !node.query_result
                        && leaf.parent().is_some_and(|f| f.kind() == LeafKind::Frame) =>
                {
                    Self::Drawing(
                        leaf,
                        Box::new(leaf.parent().map(LeafNode::frame_style).unwrap_or_default()),
                    )
                },
                Some(leaf) if node.kind == Kind::Comment => Self::Comment(leaf, node, None),
                Some(leaf) if node.kind == Kind::Table => Self::Table(node.odt, leaf),
                Some(leaf) => Self::Body(node.kind, LeafNodeRef::new(leaf)),
                None => Self::Empty,
            },
            Target::Revision(change) => Self::Revision(change),
            Target::Style(style) => Self::Style(StyleRef(style)),
            Target::Part(part) => {
                if let super::node::Part::Object(i) = part
                    && node.kind == Kind::Chart
                {
                    node.odt.parts()?.objects.load(node.odt, i)?;
                }
                Self::Part(PartRef {
                    odt: node.odt,
                    kind: node.kind,
                    part,
                })
            },
            Target::Synthetic if node.kind == Kind::Document => {
                // Damaged optional metadata must not make the root unreadable.
                let meta = match node.odt.metadata() {
                    Ok(meta) => meta.unwrap_or_default(),
                    Err(error) if error.code() == crate::Code::CorruptFile => Metadata::default(),
                    Err(error) => return Err(error),
                };
                Self::Document(Box::new(meta), node.odt)
            },
            Target::Synthetic if node.kind == Kind::Metadata => {
                Self::Metadata(Box::new(node.odt.metadata()?.unwrap_or_default()))
            },
            Target::Synthetic => Self::Empty,
        })
    }

    /// Styled leaves start with the hidden text and the common style.
    /// The outer option identifies those tables. The inner option gives
    /// the style value, which can be absent even on a styled leaf.
    pub(crate) fn leading_style(&mut self) -> Option<Option<Value<'a>>> {
        match self {
            Self::Body(Kind::Paragraph | Kind::Heading | Kind::Run, leaf) => {
                Some(text(leaf.common_name()))
            },
            _ => None,
        }
    }

    /// Skip contiguous blocks of absent properties. The leading style
    /// lookup has already cached the style, including a missing one.
    pub(crate) fn next_styled_property(&mut self, index: usize) -> usize {
        // The formatting of notes starts at 3 and that of hyperlinks at 6.
        if matches!(index, 3 | 6) {
            let first = match self {
                Self::Body(Kind::Footnote | Kind::Endnote, _) => 3,
                Self::Body(Kind::Hyperlink, _) => 6,
                _ => return index,
            };
            return match self {
                Self::Body(_, leaf) if first == index => {
                    if leaf.shared().is_empty() {
                        super::spec::NOTE_PROPS.len()
                    } else {
                        index
                    }
                },
                _ => index,
            };
        }
        if let Self::Body(Kind::Run, leaf) = self {
            return match index {
                2 if leaf.effective().is_none() => super::spec::RUN_PROPS.len(),
                14 if !leaf.effective().is_some_and(Style::has_extended_text) => {
                    super::spec::RUN_PROPS.len()
                },
                _ => index,
            };
        }
        if index == 14 {
            return index;
        }
        let Self::Body(Kind::Paragraph | Kind::Heading, leaf) = self else {
            return index;
        };
        if index < 42
            && let Some(style) = leaf.effective()
        {
            let (paragraph, text, layout) = style.formatting_groups();
            if index == 2 && paragraph {
                return 2;
            }
            if index <= 12 && text {
                return 12;
            }
            if index <= 12 && paragraph {
                return 24;
            }
            if index == 26 && layout {
                return 26;
            }
        }
        if index <= 42 && leaf.node.is_numbered() {
            42
        } else if index <= 47
            && let Some(first) = leaf.effective().and_then(|style| {
                let paragraph = style.resolved_properties().0;
                // pageBreakBefore already reports a leading page break.
                if paragraph.column_break(false) == Some(true) {
                    Some(47)
                } else {
                    paragraph.column_break(true).map(|_| 48)
                }
            })
        {
            first
        } else if leaf.effective().is_some_and(Style::has_extended_text) {
            super::spec::PARAGRAPH_CHARACTER
        } else {
            super::spec::PARAGRAPH_PROPS.len()
        }
    }

    /// The value at `index` of the kind's property table.
    pub(crate) fn get(&mut self, index: usize, groups: &mut Groups<'a>) -> Option<Value<'a>> {
        match self {
            Self::Body(kind @ (Kind::Paragraph | Kind::Heading | Kind::Run), leaf) => {
                styled_value(*kind, leaf, index, groups)
            },
            Self::Drawing(child, style) => {
                let i = if child.kind() == LeafKind::TextBox {
                    index + 1
                } else {
                    index
                };
                match i {
                    0 => text(child.attribute(Attribute::Href)),
                    14 => child.text().ok().map(Value::Text),
                    _ => super::write::drawing::value(*child, style, i),
                }
            },
            Self::Comment(leaf, _, _) if index >= 3 && leaf.body().has_rebound_prefixes() => None,
            Self::Comment(_, node, _) if index == 11 => {
                let mut path = node.path().to_string();
                path.truncate(path.rfind('/').unwrap_or(0));
                Some(Value::Text(Cow::Owned(path)))
            },
            Self::Comment(leaf, _, end) if (8..=10).contains(&index) => {
                let end = *end.get_or_insert_with(|| leaf.comment_range_end());
                match index {
                    8 => Some(Value::Bool(end.is_some())),
                    9 => {
                        let (n, p) = end?;
                        (p != Some(0)).then(|| count(n))
                    },
                    _ => end?.1.filter(|&i| i != 0).map(count),
                }
            },
            Self::Comment(leaf, _, _) => super::write::comment::value(*leaf, index),
            Self::Table(odt, leaf) if index == 7 => super::parts::column_widths(odt, *leaf),
            Self::Table(_, leaf) => body_value(Kind::Table, *leaf, index),
            Self::Body(Kind::Cell, leaf) if (20..=28).contains(&index) => {
                let (t, a) = groups
                    .cell
                    .get_or_insert_with(|| leaf.node.cell_text_format().map(Box::new))
                    .as_deref()?;
                match index {
                    20 => align(*a),
                    21 => t.bold.map(Value::Bool),
                    22 => t.italic.map(Value::Bool),
                    23 => t.underline.map(Value::Bool),
                    24 => t.strike.map(Value::Bool),
                    25 => typed_length(t.size, font_size),
                    26 => rgb(t.color),
                    27 => t.font.clone().map(|v| Value::Text(v.into())),
                    _ => rgb(t.highlight),
                }
            },
            Self::Body(Kind::Hyperlink, leaf) if index >= 6 => {
                super::write::link::formatting(leaf.shared(), index)
            },
            Self::Body(Kind::Footnote | Kind::Endnote, leaf) if index >= 3 => {
                super::write::story::note_value(leaf.shared(), index)
            },
            Self::Body(kind, leaf) => body_value(*kind, leaf.node, index),
            Self::Style(style) => style_value(style.0, index),
            Self::Document(metadata, odt) => {
                use super::document::INDICES;
                if let Some(&field) = INDICES.get(index) {
                    metadata_value(metadata, field)
                } else {
                    setting(odt, index - INDICES.len())
                }
            },
            Self::Settings(odt, start) => setting(odt, *start + index),
            Self::Metadata(metadata) => metadata_value(metadata, index),
            Self::Revision(c) => super::revision::property(c, index).map(Value::from),
            Self::Part(part) => super::parts::value(part.odt, part.kind, part.part, index),
            Self::Empty => None,
        }
    }
}

fn setting(odt: &super::Odt, index: usize) -> Option<Value<'static>> {
    if let Some(slot) = index.checked_sub(super::document::PAGE_KEYS.len()) {
        odt.default_values().ok()??.visible.get(slot)?.clone()
    } else {
        odt.page().ok()??.values.get(index)?.clone()
    }
}

fn text<'a>(value: Option<Cow<'a, str>>) -> Option<Value<'a>> {
    value.map(Value::Text)
}

/// An ODF length (`0.5cm`, `12pt`) as a unified length.
pub(crate) fn length(raw: Option<&str>) -> Option<Value<'static>> {
    Length::parse(raw?).ok().map(Value::Length)
}

fn font_size(raw: Option<&str>) -> Option<Value<'static>> {
    let raw = raw?;
    Length::parse_in(raw, LengthContext::FontSize)
        .or_else(|_| Length::parse(raw))
        .ok()
        .map(Value::Length)
}

/// An ODF `#rrggbb` colour.
pub(crate) fn color(raw: Option<&str>) -> Option<Value<'static>> {
    let hex = raw?.strip_prefix('#')?;
    if hex.len() != 6 {
        return None;
    }
    let channel = |offset: usize| u8::from_str_radix(hex.get(offset..offset + 2)?, 16).ok();
    Some(Value::Color(Color::rgb(
        channel(0)?,
        channel(2)?,
        channel(4)?,
    )))
}

pub(super) fn align(raw: Option<TextAlign>) -> Option<Value<'static>> {
    Some(Value::Token(match raw? {
        TextAlign::Left => "left",
        TextAlign::Right => "right",
        TextAlign::Center => "center",
        TextAlign::Justify => "justify",
        _ => return None,
    }))
}

// Preserve the leaf's canonical decimal spelling and the unified
// parser's rounding rules. Only unusually long decimals need a String.
fn typed_length(
    value: Option<impl std::fmt::Display>,
    parse: fn(Option<&str>) -> Option<Value<'static>>,
) -> Option<Value<'static>> {
    let value = value?;
    let mut buffer = StackStr::<48>::new();
    if write!(&mut buffer, "{value}").is_ok() {
        parse(Some(buffer.as_str()))
    } else {
        parse(Some(&value.to_string()))
    }
}

/// A typed ODF colour; `transparent` has no unified colour.
fn rgb(value: Option<impl Into<ColorOrTransparent>>) -> Option<Value<'static>> {
    match value?.into() {
        ColorOrTransparent::Rgb(color) => Some(Value::Color(Color::rgb(
            color.red(),
            color.green(),
            color.blue(),
        ))),
        ColorOrTransparent::Transparent => None,
    }
}

fn int(raw: Option<Cow<'_, str>>) -> Option<Value<'static>> {
    raw?.parse::<i64>().ok().map(Value::Int)
}

fn count(value: usize) -> Value<'static> {
    Value::Int(i64::try_from(value).unwrap_or(i64::MAX))
}

/// Character properties at `index` of the shared character block.
pub(super) fn character<'a>(properties: &TextProperties<'a>, index: usize) -> Option<Value<'a>> {
    match index {
        0 => properties.bold().map(Value::Bool),
        1 => properties.italic().map(Value::Bool),
        2 => properties.underline().map(Value::Bool),
        3 => properties.strike().map(Value::Bool),
        4 => typed_length(properties.size(), font_size),
        5 => rgb(properties.color()),
        6 => properties
            .font()
            .map(|font| Value::Text(Cow::Owned(font.to_owned()))),
        7 => rgb(properties.highlight()),
        _ => None,
    }
}

fn vertical(properties: &TextProperties<'_>) -> Option<Value<'static>> {
    Some(Value::Token(if properties.superscript()? {
        "superscript"
    } else if properties.subscript()? {
        "subscript"
    } else {
        "baseline"
    }))
}

// The character properties have the same order in all three tables.
fn styled_value<'a>(
    kind: Kind,
    leaf: &mut LeafNodeRef<'a>,
    index: usize,
    groups: &mut Groups<'a>,
) -> Option<Value<'a>> {
    let slot = match (kind, index) {
        (_, 0) => return leaf.node.text().ok().map(Value::Text),
        (_, 1) => return text(leaf.common_name()),
        (Kind::Heading, i) if i == super::spec::PARAGRAPH_PROPS.len() => {
            return int(leaf.node.attribute(Attribute::OutlineLevel));
        },
        (Kind::Paragraph | Kind::Heading, 42..=46) => {
            return super::write::lists::value(
                (*leaf.numbering.get_or_insert_with(|| {
                    #[cfg(test)]
                    LABEL_LOOKUPS.set(LABEL_LOOKUPS.get() + 1);
                    leaf.node.list_binding()
                }))?,
                index,
            );
        },
        (Kind::Run, 2..) => index - 2,
        (Kind::Paragraph | Kind::Heading, i) if i >= super::spec::PARAGRAPH_CHARACTER => {
            i + 12 - (super::spec::PARAGRAPH_CHARACTER)
        },
        (Kind::Paragraph | Kind::Heading, 12..=23) => index - 12,
        (Kind::Paragraph | Kind::Heading, 27) => {
            return super::write::tabs::value(leaf.effective()?.inherited_tab_stops()?);
        },
        (Kind::Paragraph | Kind::Heading, 2..=11 | 24..=41 | 47 | 48) => {
            let style = leaf.effective()?;
            let paragraph = groups
                .paragraph
                .get_or_insert_with(|| read_paragraph(style));
            if index == 10
                && paragraph.page_break_before() != paragraph.explicit_page_break_before()
                && leaf.node.body().has_rebound_prefixes()
            {
                return paragraph.explicit_page_break_before().map(Value::Bool);
            }
            let value = paragraph_value(paragraph, index)?;
            if matches!(index, 47 | 48) && leaf.node.body().has_rebound_prefixes() {
                return None;
            }
            return Some(value);
        },
        _ => return None,
    };
    let style = leaf.effective()?;
    let properties = groups.text.get_or_insert_with(|| read_text(style));
    script_value(properties, slot)
}

/// Character properties at `slot` of a run's value order, the script and
/// effect properties included.
pub(super) fn script_value(
    properties: &TextProperties<'static>,
    slot: usize,
) -> Option<Value<'static>> {
    match slot {
        8 => properties.superscript().map(Value::Bool),
        9 => properties.subscript().map(Value::Bool),
        10 => properties.caps().map(Value::Bool),
        11 => properties.small_caps().map(Value::Bool),
        12 => character(properties, 6),
        13 | 14 => {
            properties.script_fonts()[slot - 13].map(|s| Value::Text(Cow::Owned(s.to_owned())))
        },
        15 => properties.complex_bold().map(Value::Bool),
        16 => properties.complex_italic().map(Value::Bool),
        17 => typed_length(properties.complex_size(), font_size),
        18..=20 => properties
            .language(slot - 18)
            .map(|s| Value::Text(Cow::Owned(s))),
        21 => typed_length(properties.letter_spacing(), length),
        22 => properties.effects().double_strike.map(Value::Bool),
        23 => properties.effects().hidden.map(Value::Bool),
        24 => properties.effects().outline.map(Value::Bool),
        25 => properties.effects().shadow.map(Value::Bool),
        26 => properties.effects().emboss.map(Value::Bool),
        27 => properties.effects().imprint.map(Value::Bool),
        28 => vertical(properties),
        29 => rgb(properties.effects().underline_color),
        30 => {
            use litchi_odt::body::Emphasis;
            Some(Value::Token(match properties.effects().emphasis? {
                Emphasis::None => "none",
                Emphasis::Dot => "dot",
                Emphasis::Accent => "comma",
                Emphasis::Circle => "circle",
                Emphasis::UnderDot => "underDot",
                _ => return None,
            }))
        },
        31 | 32 => rgb(properties.highlight()),
        _ => character(properties, slot),
    }
}

/// The compound query already knows the kind and property indexes. Keep
/// its leaf and requested groups together, without building a Format.
#[derive(Default)]
pub(crate) struct StyledProperties<'a>(Option<(LeafNodeRef<'a>, Groups<'a>)>);

impl<'a> StyledProperties<'a> {
    pub(super) fn conflicting(&self, index: usize) -> bool {
        (28..=39).contains(&index)
            && self
                .0
                .as_ref()
                .and_then(|(_, g)| g.paragraph)
                .is_some_and(|p| super::write::edges::conflicting(p, index))
    }

    pub(super) fn get(&mut self, node: &Node<'a>, index: usize) -> Option<Value<'a>> {
        let (leaf, groups) = match &mut self.0 {
            Some(pair) => pair,
            slot => slot.insert((LeafNodeRef::new(node.leaf()?), Groups::default())),
        };
        styled_value(node.kind, leaf, index, groups)
    }
}

fn table_value(leaf: LeafNode<'_>, kind: Kind, index: usize) -> Option<Value<'_>> {
    use litchi_odt::body::TableProperty as P;
    let key = super::spec::table_key(kind, index)?;
    let value = match key {
        P::Width => leaf
            .table_property(P::RelativeWidth)
            .or_else(|| leaf.table_property(key)),
        P::Indent
            if matches!(
                leaf.table_property(P::Align).as_deref(),
                Some("center" | "right")
            ) =>
        {
            None
        },
        P::Height if leaf.table_property(P::ExactHeight).is_some() => None,
        _ => leaf.table_property(key),
    }?;
    match key {
        P::Fill => rgb(value.parse::<ColorOrTransparent>().ok()),
        P::Header => Some(Value::Bool(value == "true")),
        P::KeepTogether => Some(Value::Bool(value == "always")),
        _ if matches!(
            super::spec::SPEC.elements[kind as usize].props[index].ty,
            crate::value::ValueType::Length(_)
        ) =>
        {
            length(Some(&value))
        },
        _ => Some(Value::Text(value)),
    }
}

fn body_value<'a>(kind: Kind, leaf: LeafNode<'a>, index: usize) -> Option<Value<'a>> {
    match kind {
        Kind::Hyperlink => match index {
            0 => leaf.text().ok().map(Value::Text),
            1 => text(leaf.attribute(Attribute::Href)),
            2 => text(leaf.attribute(Attribute::Title)),
            3 => text(leaf.attribute(Attribute::TargetFrame)),
            _ => super::write::link::value(leaf, index),
        },
        Kind::List => match index {
            0 => text(leaf.style_name()),
            _ => None,
        },
        Kind::ListItem => leaf.text().ok().map(Value::Text),
        Kind::TextBox if index == 13 => leaf.text().ok().map(Value::Text),
        Kind::TextBox => None,
        Kind::Table => match index {
            0 => text(leaf.attribute(Attribute::Name)),
            1 => Some(count(
                leaf.children()
                    .filter(|child| child.kind() == LeafKind::Row)
                    .count(),
            )),
            2 => Some(count(super::write::table_columns(leaf))),
            3 => text(leaf.style_name()),
            _ => table_value(leaf, kind, index),
        },
        Kind::Row => match index {
            0 => Some(count(leaf.children().count())),
            _ => table_value(leaf, kind, index),
        },
        Kind::Cell => match index {
            0 => leaf.text().ok().map(Value::Text),
            1 => int(leaf.attribute(Attribute::ColumnsSpanned)),
            2 => int(leaf.attribute(Attribute::RowsSpanned)),
            3 => Some(Value::Bool(leaf.kind() == LeafKind::CoveredCell)),
            4 => text(leaf.attribute(Attribute::ValueType)),
            29 => {
                let value = leaf.cell_value()?;
                if let Ok(n) = value.parse::<f64>() {
                    Value::number(n)
                } else {
                    text(Some(value))
                }
            },
            30 => text(leaf.cell_formula()),
            _ => table_value(leaf, kind, index),
        },
        Kind::Section => match index {
            0 => text(leaf.attribute(Attribute::Name)),
            1 => leaf
                .attribute(Attribute::Protected)
                .map(|value| Value::Bool(value == "true")),
            2 => leaf
                .attribute(Attribute::Display)
                .map(|value| Value::Bool(value == "none")),
            _ => None,
        },
        Kind::Frame => match index {
            0 => text(leaf.attribute(Attribute::Name)),
            1 => length(leaf.attribute(Attribute::Width).as_deref()),
            2 => length(leaf.attribute(Attribute::Height).as_deref()),
            3 => length(leaf.attribute(Attribute::X).as_deref()),
            4 => length(leaf.attribute(Attribute::Y).as_deref()),
            5 => leaf.attribute(Attribute::AnchorType).and_then(|anchor| {
                Some(Value::Token(match &*anchor {
                    "paragraph" => "paragraph",
                    "char" => "char",
                    "as-char" => "as-char",
                    "page" => "page",
                    "frame" => "frame",
                    _ => return None,
                }))
            }),
            _ => None,
        },
        Kind::Picture => match index {
            0 => text(leaf.attribute(Attribute::Href)),
            _ => None,
        },
        Kind::Footnote | Kind::Endnote => match index {
            0 => leaf.text().ok().map(Value::Text),
            1 => text(leaf.citation()),
            2 => Some(Value::Token(if leaf.kind() == LeafKind::Endnote {
                "endnote"
            } else {
                "footnote"
            })),
            _ => None,
        },

        Kind::Bookmark => match index {
            0 => text(leaf.attribute(Attribute::Name)),
            _ => None,
        },
        _ => None,
    }
}

pub(super) fn paragraph_value<'a>(
    paragraph: &ParagraphProperties<'a>,
    index: usize,
) -> Option<Value<'a>> {
    match index {
        2 => align(paragraph.align()),
        3 => typed_length(paragraph.space_before(), length),
        4 => typed_length(paragraph.space_after(), length),
        5 => typed_length(paragraph.indent(), length),
        6 => typed_length(paragraph.right_indent(), length),
        7 => typed_length(paragraph.first_line_indent(), length),
        8 => paragraph
            .line_height()
            .map(|value| Value::Text(Cow::Owned(value.to_string()))),
        9 => paragraph.keep_next().map(Value::Bool),
        10 => paragraph.page_break_before().map(Value::Bool),
        47 | 48 => paragraph
            .column_break(index == 48)
            .map(|column| Value::Token(if column { "column" } else { "page" })),
        11 | 40 | 41 => rgb(paragraph.shading()),
        24 => paragraph.keep_lines().map(Value::Bool),
        25 => paragraph.widow_control().map(Value::Bool),
        26 => paragraph.contextual_spacing().map(Value::Bool),
        28..=39 => super::write::edges::value(paragraph, index),
        _ => None,
    }
}

#[inline(never)]
pub(super) fn style_value(style: Style<'_>, index: usize) -> Option<Value<'_>> {
    match index {
        0 | 1 => text(style.display_name()),
        2 => text(style.family()),
        3 | 6 => text(style.parent_name()),
        4 => text(style.name()),
        5 => Some(Value::Token(match style.family()?.as_ref() {
            "text" => "character",
            "paragraph" => "paragraph",
            _ => return None,
        })),
        7 => text(style.next_name()),
        8 => Some(Value::Text(Cow::Owned(format!(
            "/styles/{}",
            super::node::style_step(style.parent_style()?)?
        )))),
        34 => super::write::tabs::value(style.tab_stops()?),
        33..=46 => paragraph_value(&style.paragraph_properties(), index - 7),
        9..=15 => paragraph_value(
            &style.paragraph_properties(),
            [2, 3, 4, 8, 9, 11, 24][index - 9],
        ),
        16..=26 | 30 => {
            let properties = style.text_properties();
            match index {
                18 => Some(Value::Token(if properties.underline()? {
                    "single"
                } else {
                    "none"
                })),
                24 => properties.caps().map(Value::Bool),
                25 => properties.small_caps().map(Value::Bool),
                26 => character(&properties, 6),
                30 => vertical(&properties),
                _ => character(&properties, index - 16),
            }
        },
        27..=28 => text(style.script_fonts()[index - 27].take()),
        29 => typed_length(style.letter_spacing(), length),
        31 => match style.default_outline_level()? {
            0 => Some(Value::Int(9)),
            n @ 1..=9 => Some(Value::Int(i64::from(n - 1))),
            _ => None,
        },
        32 => style
            .right_to_left()
            .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
        _ => None,
    }
}

fn metadata_value(metadata: &Metadata, index: usize) -> Option<Value<'static>> {
    let owned = |value: &Option<String>| value.clone().map(|value| Value::Text(Cow::Owned(value)));
    match index {
        0 => owned(&metadata.title),
        1 => owned(&metadata.subject),
        2 => owned(&metadata.description),
        3 => owned(&metadata.author),
        4 => owned(&metadata.last_modified_by),
        5 => owned(&metadata.language),
        6 => Value::owned_list(&metadata.keywords),
        7 => metadata
            .created
            .map(|at| Value::Text(Cow::Owned(at.to_string()))),
        8 => metadata
            .modified
            .map(|at| Value::Text(Cow::Owned(at.to_string()))),
        9 => owned(&metadata.application),
        10 => owned(&metadata.revision),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::{LOOKUPS, STYLE_READS};

    const COUNT: usize = 128;

    #[test]
    fn list_label_is_resolved_once_per_paragraph_in_text_and_json() {
        use crate::{Key, NewNode};
        use litchi_core::FileFormat;
        let file = crate::create(FileFormat::Odt)
            .unwrap()
            .add(
                "/numbering",
                NewNode::wire("abstractNum").prop(Key::wire("type"), "single"),
            )
            .unwrap()
            .file
            .add(
                "/body",
                NewNode::wire("paragraph")
                    .prop(Key::wire("numId"), "1")
                    .prop(Key::wire("text"), "item"),
            )
            .unwrap()
            .file;
        let p = file.get("/body/p[1]").unwrap();
        super::LABEL_LOOKUPS.set(0);
        assert!(p.view().format().unwrap().any(|f| f.key() == "numId"));
        assert_eq!(super::LABEL_LOOKUPS.get(), 1);
        super::LABEL_LOOKUPS.set(0);
        serde_json::to_writer(std::io::sink(), &p.view()).unwrap();
        assert_eq!(super::LABEL_LOOKUPS.get(), 1);
    }

    fn styled_document(parent: &str) -> crate::File {
        let body = r#"<text:p text:style-name="P">ordinary</text:p>"#.repeat(COUNT);
        let xml = format!(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:mimetype="application/vnd.oasis.opendocument.text"><office:automatic-styles><style:style style:name="P" style:family="paragraph" {parent}><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-weight="bold" fo:font-style="italic"/></style:style></office:automatic-styles><office:body><office:text>{body}</office:text></office:body></office:document>"#
        );
        crate::open_bytes(xml.into_bytes()).unwrap()
    }

    #[test]
    fn filtered_paragraphs_decode_only_the_requested_property_group() {
        let file = styled_document(r#"style:parent-style-name="Body""#);
        for (selector, expected) in [
            ("p[text=ordinary]", (0, 0)),
            ("p[style=Body]", (0, 0)),
            ("p[align=center]", (COUNT, 0)),
            ("p[bold=true]", (0, COUNT)),
        ] {
            STYLE_READS.set((0, 0));
            let mut matched = 0;
            for node in file.query(selector).unwrap() {
                let node = node.unwrap();
                // The first visible entry is the common style name.
                assert_eq!(node.view().format().unwrap().next().unwrap().key(), "style");
                matched += 1;
            }
            assert_eq!(matched, COUNT, "{selector}");
            assert_eq!(STYLE_READS.get(), expected, "{selector}");
        }

        STYLE_READS.set((0, 0));
        for node in file.query("p").unwrap() {
            serde_json::to_writer(std::io::sink(), &node.unwrap().view()).unwrap();
        }
        assert_eq!(STYLE_READS.get(), (COUNT, COUNT));
    }

    #[test]
    fn compound_predicates_share_one_lookup_and_decode_each_group_on_demand() {
        let file = styled_document(r#"style:parent-style-name="Body""#);
        for (selector, matches, groups) in [
            ("p[align=center][bold=true]", COUNT, (COUNT, COUNT)),
            ("p[bold=true][italic=true]", COUNT, (0, COUNT)),
            (
                "p[bold=true][align=center][italic=true]",
                COUNT,
                (COUNT, COUNT),
            ),
            ("p[style=Body][align=center]", COUNT, (COUNT, 0)),
            ("p[align=left][bold=true]", 0, (COUNT, 0)),
        ] {
            LOOKUPS.set(0);
            STYLE_READS.set((0, 0));
            let mut count = 0;
            for node in file.query(selector).unwrap() {
                node.unwrap();
                count += 1;
            }
            assert_eq!(count, matches, "{selector}");
            assert_eq!(LOOKUPS.get(), COUNT, "{selector}");
            assert_eq!(STYLE_READS.get(), groups, "{selector}");
        }
    }

    #[test]
    fn continuing_format_iteration_reuses_the_lookup_and_starts_lazily() {
        let file = styled_document(r#"style:parent-style-name="Body""#);
        let node = file.query("p").unwrap().next().unwrap().unwrap();
        LOOKUPS.set(0);
        STYLE_READS.set((0, 0));
        let mut format = node.view().format().unwrap();
        assert_eq!(LOOKUPS.get(), 0);
        assert_eq!(format.next().unwrap().key(), "style");
        assert_eq!(STYLE_READS.get(), (0, 0));
        assert_eq!(format.next().unwrap().key(), "align");
        assert_eq!(STYLE_READS.get(), (1, 0));
        assert_eq!(format.next().unwrap().key(), "bold");
        assert_eq!(format.next().unwrap().key(), "italic");
        assert!(format.next().is_none());
        assert!(format.next().is_none());
        assert_eq!(LOOKUPS.get(), 1);
    }

    #[test]
    fn absent_common_style_continues_to_the_first_local_group() {
        let file = styled_document("");
        let node = file.query("p").unwrap().next().unwrap().unwrap();
        LOOKUPS.set(0);
        STYLE_READS.set((0, 0));
        let mut format = node.view().format().unwrap();
        assert_eq!(format.next().unwrap().key(), "align");
        assert_eq!(STYLE_READS.get(), (1, 0));
        assert_eq!(format.next().unwrap().key(), "bold");
        assert_eq!(LOOKUPS.get(), 1);
    }

    #[test]
    fn long_decimal_lengths_use_the_same_rounding_as_the_owned_lexical_form() {
        for raw in [
            "0.005pt",
            "-2cm",
            "90%",
            "0.000000000000000000000000000000000000000000000000001in",
        ] {
            let length = raw
                .parse::<litchi_odf_common::value::LengthOrPercent>()
                .unwrap();
            for parse in [super::length, super::font_size] {
                assert_eq!(
                    super::typed_length(Some(length), parse),
                    parse(Some(&length.to_string()))
                );
            }
        }
    }
}
