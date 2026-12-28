//! The DOC stylesheet and list tables under the DOCX vocabulary:
//! `/styles`, `/styles/<id or name>`, `/numbering`,
//! `/numbering/abstractNum[N]`, `/numbering/num[N]` and
//! `/numbering/abstractNum[N]/level[L]`, plus the paragraph and run keys
//! that name a style or a list.
//!
//! Every value is read from the native `STSH`, `PlfLst` and `PlfLfo`
//! structures the open already parsed. A style's properties are its own
//! `UPX` differences, never the inherited chain, as DOCX reads a style's own
//! `w:pPr` and `w:rPr`.

use std::borrow::Cow;
use std::collections::HashSet;

use litchi_doc::parts::chp::{
    CharacterProperties, HighlightColor, UnderlineStyle, VerticalPosition,
};
use litchi_doc::parts::numbering::{
    ListAlignment, ListFollowCharacter, ListLevel, ListStructure, NumberFormat,
};
use litchi_doc::parts::pap::{Justification, ParagraphProperties};
use litchi_doc::parts::styles::{StyleDefinition, StyleKind, StyleSheet};

use super::Doc;
use super::spec;
use crate::node::Value;
use crate::value::{Color, Length};

/// The invariant style identifier Word stores for a user-defined style.
const USER_STYLE: u16 = 0x0FFE;

/// The default character style's fixed index (`Default Paragraph Font`).
pub(super) const DEFAULT_CHARACTER_STYLE: u16 = 10;

/// The DOCX-style identifier of every style slot, by `istd`; empty for an
/// empty slot.
///
/// DOC stores no style identifier, only names, so the identifier follows the
/// rule Word applies when it saves a DOC as DOCX: the name with its spaces
/// and punctuation removed, each word of a built-in style's name
/// capitalized (`heading 1` → `Heading1`). An identifier another style
/// already took gets the style's index appended, so every identifier is
/// unique.
pub(super) fn style_ids(sheet: Option<&StyleSheet>) -> Box<[Box<str>]> {
    let Some(sheet) = sheet else {
        return Box::default();
    };
    let mut seen = HashSet::new();
    sheet
        .styles()
        .iter()
        .enumerate()
        .map(|(index, slot)| {
            let Some(style) = slot else {
                return Box::<str>::default();
            };
            let mut id = base_id(style);
            if id.is_empty() || !seen.insert(id.clone()) {
                id = format!("{id}{index}");
                // An index suffix can collide only with a name that already
                // ends in digits; a second suffix is still unique.
                while !seen.insert(id.clone()) {
                    id.push('_');
                }
            }
            id.into_boxed_str()
        })
        .collect()
}

pub(super) fn base_id(style: &StyleDefinition) -> String {
    let user = style.invariant_id == USER_STYLE;
    // DOC has no field for an id. A replayed built-in style is a user style
    // that keeps the built-in id as an alias.
    let identified = style.alias_is_identifier();
    if !user || identified {
        let id = derived_id(&style.name, true);
        if !user || style.aliases.contains(&id) {
            return id;
        }
    }
    derived_id(&style.name, false)
}

// The words of a name joined, each with a capital in a built-in style.
fn derived_id(name: &str, capitals: bool) -> String {
    let mut id = String::with_capacity(name.len());
    for word in name.split_whitespace() {
        let mut capital = capitals;
        for character in word.chars().filter(|c| c.is_alphanumeric()) {
            if std::mem::take(&mut capital) {
                id.extend(character.to_uppercase());
            } else {
                id.push(character);
            }
        }
    }
    id
}

/// The index of the style a path step names, each comparison exact.
///
/// An identifier match wins: the slot whose [`style_ids`] identifier equals
/// `name`. Otherwise the first style, by index, whose primary name or one of
/// whose alternate names equals `name`. A stylesheet whose names repeat or
/// are empty therefore still resolves every name to one style.
pub(super) fn find_style(doc: &Doc, name: &str) -> Option<u16> {
    find_in(doc.parsed().stylesheet()?, doc.style_ids(), name)
}

/// As [`find_style`], in a stylesheet with staged changes.
pub(super) fn find_in(sheet: &StyleSheet, ids: &[Box<str>], name: &str) -> Option<u16> {
    let by_id = ids
        .iter()
        .position(|id| !id.is_empty() && id.as_ref() == name);
    let index = by_id.or_else(|| {
        sheet.styles().iter().position(|slot| {
            slot.as_ref().is_some_and(|style| {
                style.name == name || style.aliases.iter().any(|alias| alias == name)
            })
        })
    })?;
    u16::try_from(index).ok()
}

/// The parsed direct properties of one style, built on its first `format`
/// read.
#[derive(Debug)]
pub(crate) struct StyleView {
    flags: std::sync::OnceLock<litchi_doc::parts::pap::ParagraphFlags>,
    pagination: [bool; 3],
    underline: bool,
    position: bool,
    color: bool,
    paragraph: Option<ParagraphProperties>,
    character: Option<CharacterProperties>,
}

impl StyleView {
    pub(super) fn of(sheet: &StyleSheet, style: &StyleDefinition) -> Self {
        let paragraph = style
            .paragraph_sprms()
            .and_then(|group| ParagraphProperties::from_sprm(group).ok());
        let (character, underline, color, position) =
            match sheet.character_settings_with_position(style.index) {
                Some((p, u, c, v)) => (Some(p), u, c, v),
                None => (None, false, false, false),
            };
        Self {
            flags: std::sync::OnceLock::new(),
            pagination: style.pagination_settings(),
            underline,
            position,
            color,
            paragraph,
            character,
        }
    }
}

/// The parsed level paragraph and number properties.
#[derive(Debug)]
pub(crate) struct LevelView {
    paragraph: Option<ParagraphProperties>,
    character: Option<CharacterProperties>,
}

impl LevelView {
    pub(super) fn of(doc: &Doc, definition: usize, level: u8) -> Self {
        let metadata = doc
            .parsed()
            .list_tables()
            .and_then(|tables| tables.metadata().level(definition, level));
        Self {
            paragraph: metadata
                .and_then(|level| ParagraphProperties::from_sprm(&level.paragraph_properties).ok()),
            character: metadata
                .and_then(|level| CharacterProperties::from_sprm(&level.number_properties).ok()),
        }
    }
}

const fn index(table: &[crate::node::spec::PropSpec], name: &str) -> usize {
    let mut at = 0;
    while at < table.len() {
        if same(table[at].name, name) {
            return at;
        }
        at += 1;
    }
    panic!("unknown DOC property");
}

const fn same(left: &str, right: &str) -> bool {
    let (left, right) = (left.as_bytes(), right.as_bytes());
    if left.len() != right.len() {
        return false;
    }
    let mut at = 0;
    while at < left.len() {
        if left[at] != right[at] {
            return false;
        }
        at += 1;
    }
    true
}

macro_rules! keys {
    ($table:expr; $($constant:ident = $name:literal),* $(,)?) => {
        $(const $constant: usize = index($table, $name);)*
    };
}

keys! { spec::STYLE_PROPS;
    S_ID = "id", S_NAME = "name", S_TYPE = "type", S_DEFAULT = "default",
    S_BASED_ON = "basedOn", S_NEXT = "next", S_LINKED = "linked",
    S_AUTO_REDEFINE = "autoRedefine", S_HIDDEN = "hidden", S_QUICK = "qFormat",
    S_PRIORITY = "uiPriority", S_SEMI_HIDDEN = "semiHidden",
    S_UNHIDE = "unhideWhenUsed", S_LOCKED = "locked", S_CUSTOM = "customStyle",
    S_ASCII="font.ascii",S_ANSI="font.hAnsi",S_LATIN="font.latin",S_FONT = "font", S_FONT_EA = "font.ea", S_FONT_CS = "font.cs", S_SIZE = "size",
    S_SIZE_CS = "size.cs", S_BOLD = "bold", S_BOLD_CS = "bold.cs", S_ITALIC = "italic",
    S_ITALIC_CS = "italic.cs", S_COLOR = "color", S_UNDERLINE = "underline",
    S_STRIKE = "strike", S_DSTRIKE = "dstrike", S_CAPS = "caps",
    S_SMALL_CAPS = "smallCaps", S_VANISH = "vanish", S_HIGHLIGHT = "highlight",
    S_SUPERSCRIPT = "superscript", S_SUBSCRIPT = "subscript",
    S_CHAR_SPACING = "charSpacing", S_LANG = "lang.latin", S_LANG_CS = "lang.cs", S_ALIGN = "align", S_SPACE_BEFORE = "spaceBefore",
    S_SPACE_AFTER = "spaceAfter", S_FIRST_LINE = "firstLineIndent",
    S_LEFT = "leftIndent", S_RIGHT = "rightIndent", S_OUTLINE = "outlineLvl",
    S_KEEP_NEXT = "keepNext", S_KEEP_LINES = "keepLines",
    S_PAGE_BREAK = "pageBreakBefore", S_WIDOW = "widowControl",
    S_VERTICAL = "vertAlign", S_SHADING = "shading", S_LINE = "lineSpacing",
    S_GRID = "snapToGrid", S_BIDI = "bidi", S_DIRECTION = "direction",
    S_LINE_RULE = "lineRule", S_BASE_PATH = "basedOn.path",
}

keys! { spec::LEVEL_PROPS;
    L_ILVL = "ilvl", L_START = "start", L_FORMAT = "format", L_TEXT = "lvlText",
    L_JUSTIFICATION = "justification", L_SUFFIX = "suff", L_RESTART = "lvlRestart",
    L_LEGAL = "isLgl", L_INDENT = "indent", L_HANGING = "hanging", L_FONT = "font",
    L_SIZE = "size", L_COLOR = "color", L_BOLD = "bold", L_ITALIC = "italic",
}

/// The `ST_StyleType` spelling of a style kind.
const fn style_type(kind: StyleKind) -> &'static str {
    match kind {
        StyleKind::Paragraph => "paragraph",
        StyleKind::Character => "character",
        StyleKind::Table => "table",
        StyleKind::Numbering => "numbering",
    }
}

/// Whether `index` is the fixed default style of its kind (MS-DOC 2.9.274:
/// 0 Normal, 10 Default Paragraph Font, 11 Normal Table, 12 No List).
const fn is_default(style: &StyleDefinition) -> bool {
    matches!(
        (style.index, style.kind),
        (0, StyleKind::Paragraph)
            | (10, StyleKind::Character)
            | (11, StyleKind::Table)
            | (12, StyleKind::Numbering)
    )
}

fn font<'a>(doc: &'a Doc, ftc: Option<u16>) -> Option<Value<'a>> {
    let name = doc.parsed().font_name(ftc?).ok()??;
    Some(Value::Text(Cow::Borrowed(name)))
}

fn half_points<'a>(size: Option<u16>) -> Option<Value<'a>> {
    size.map(|size| Value::Length(Length::from_half_points(i32::from(size))))
}

fn twips<'a>(value: Option<i32>) -> Option<Value<'a>> {
    value.map(|value| Value::Length(Length::from_twips(value)))
}

/// The value of character key `index` of a style or level table.
fn character_value<'a>(
    doc: &'a Doc,
    character: &CharacterProperties,
    key: CharacterKey,
) -> Option<Value<'a>> {
    match key {
        CharacterKey::Font => font(doc, character.font_index),
        CharacterKey::FontEastAsia => font(doc, character.font_index_fe),
        CharacterKey::FontComplexScript => font(doc, character.font_index_bidi),
        CharacterKey::Size => half_points(character.font_size),
        CharacterKey::SizeComplexScript => half_points(character.font_size_bidi),
        CharacterKey::Bold => character.is_bold.map(Value::Bool),
        CharacterKey::BoldComplexScript => character.is_bold_bidi.map(Value::Bool),
        CharacterKey::Italic => character.is_italic.map(Value::Bool),
        CharacterKey::ItalicComplexScript => character.is_italic_bidi.map(Value::Bool),
        CharacterKey::Color => character
            .color
            .map(|(red, green, blue)| Value::Color(Color::rgb(red, green, blue))),
        CharacterKey::Underline => (character.underline != UnderlineStyle::None)
            .then(|| Value::Token(spec::underline_name(character.underline))),
        CharacterKey::Strike => character.is_strikethrough.map(Value::Bool),
        CharacterKey::DoubleStrike => character.is_double_strikethrough.map(Value::Bool),
        CharacterKey::Caps => character.is_all_caps.map(Value::Bool),
        CharacterKey::SmallCaps => character.is_small_caps.map(Value::Bool),
        CharacterKey::Vanish => character.is_vanish.or(character.is_hidden).map(Value::Bool),
        CharacterKey::Highlight => character
            .highlight
            .map(|color| Value::Token(highlight(color))),
        CharacterKey::Superscript => (character.vertical_position == VerticalPosition::Superscript)
            .then_some(Value::Bool(true)),
        CharacterKey::Subscript => (character.vertical_position == VerticalPosition::Subscript)
            .then_some(Value::Bool(true)),
        CharacterKey::Spacing => twips(character.char_spacing.map(i32::from)),
    }
}

#[derive(Clone, Copy)]
enum CharacterKey {
    Font,
    FontEastAsia,
    FontComplexScript,
    Size,
    SizeComplexScript,
    Bold,
    BoldComplexScript,
    Italic,
    ItalicComplexScript,
    Color,
    Underline,
    Strike,
    DoubleStrike,
    Caps,
    SmallCaps,
    Vanish,
    Highlight,
    Superscript,
    Subscript,
    Spacing,
}

/// The `ST_HighlightColor` spelling of a highlight.
pub(super) const fn highlight(color: HighlightColor) -> &'static str {
    use HighlightColor as H;
    match color {
        H::None => "none",
        H::Black => "black",
        H::Blue => "blue",
        H::Cyan => "cyan",
        H::Green => "green",
        H::Magenta => "magenta",
        H::Red => "red",
        H::Yellow => "yellow",
        H::White => "white",
        H::DarkBlue => "darkBlue",
        H::DarkCyan => "darkCyan",
        H::DarkGreen => "darkGreen",
        H::DarkMagenta => "darkMagenta",
        H::DarkRed => "darkRed",
        H::DarkYellow => "darkYellow",
        H::DarkGray => "darkGray",
        H::LightGray => "lightGray",
    }
}

/// A style's `id`, the cached identifier of `istd`.
fn style_id(doc: &Doc, istd: u16) -> Option<Value<'_>> {
    doc.style_id(istd)
        .filter(|id| !id.is_empty())
        .map(|id| Value::Text(Cow::Borrowed(id)))
}

pub(super) struct Defaults {
    view: StyleView,
    conflicts: Vec<&'static str>,
}

impl Doc {
    fn document_defaults(&self) -> Option<&Defaults> {
        let sheet = self.parsed().stylesheet()?;
        let style = sheet.get(sheet.default_paragraph_style())?;
        Some(self.0.defaults.get_or_init(|| {
            Box::new(Defaults {
                view: StyleView::of(sheet, style),
                conflicts: sheet.conflicting_defaults(),
            })
        }))
    }
}

/// Font defaults come from STSHI, independently of the faces in Normal.
pub(super) fn default_value(doc: &Doc, i: usize) -> Option<Value<'_>> {
    let sheet = doc.parsed().stylesheet()?;
    if i < 4 {
        return font(doc, sheet.default_fonts()[i])
            .filter(|v| !matches!(v, Value::Text(s) if s.trim().is_empty()));
    }
    let index = sheet.default_paragraph_style();
    let style = sheet.get(index)?;
    let defaults = doc.document_defaults()?;
    let name = spec::DOCUMENT_PROPS
        .get(if i < 13 { 25 + i } else { 46 + i })?
        .name;
    if defaults.conflicts.contains(&name) {
        return None;
    }
    let view = &defaults.view;
    let key = match i {
        4..=7 => [S_SIZE, S_COLOR, S_BOLD, S_ITALIC][i - 4],
        8 => {
            let flag = litchi_doc::parts::pap::ParagraphFlag::RightToLeft;
            return view
                .flags
                .get_or_init(|| {
                    litchi_doc::parts::pap::ParagraphFlags::from_sprm(
                        style.paragraph_sprms().unwrap_or_default(),
                    )
                })
                .get(flag, view.paragraph.as_ref()?)
                .map(Value::Bool);
        },
        9..=11 => [S_ALIGN, S_SPACE_BEFORE, S_SPACE_AFTER][i - 9],
        12 => return paragraph_layout(view.paragraph.as_ref()?, 23),
        13..=16 => S_WIDOW + [10, 11, 6, 8][i - 13],
        _ => return None,
    };
    style_value(doc, index, view, key)
}

/// The value at `index` of the style table for style `istd`.
pub(super) fn style_value<'a>(
    doc: &'a Doc,
    istd: u16,
    view: &StyleView,
    index: usize,
) -> Option<Value<'a>> {
    let sheet = doc.parsed().stylesheet()?;
    let style = sheet.get(istd)?;
    let character = |key| {
        view.character
            .as_ref()
            .and_then(|character| character_value(doc, character, key))
    };
    let paragraph = view.paragraph.as_ref();
    let post = style.post_2000.as_ref();
    match index {
        S_ID => style_id(doc, istd),
        S_NAME => Some(Value::Text(Cow::Borrowed(style.name.as_str()))),
        S_TYPE => Some(Value::Token(style_type(style.kind))),
        S_DEFAULT => is_default(style).then_some(Value::Bool(true)),
        S_BASED_ON => style.base_style.and_then(|base| style_id(doc, base)),
        S_NEXT => (style.kind == StyleKind::Paragraph && sheet.get(style.next_style).is_some())
            .then(|| style_id(doc, style.next_style))
            .flatten(),
        S_LINKED => post
            .and_then(|post| post.linked_style)
            .and_then(|linked| style_id(doc, linked)),
        S_AUTO_REDEFINE => style.flags.auto_redefine.then_some(Value::Bool(true)),
        S_HIDDEN => style.flags.hidden.then_some(Value::Bool(true)),
        S_QUICK => style.flags.quick_format.then_some(Value::Bool(true)),
        S_PRIORITY => post.map(|post| Value::Int(i64::from(post.priority))),
        S_SEMI_HIDDEN => style.flags.semi_hidden.then_some(Value::Bool(true)),
        S_UNHIDE => style.flags.unhide_when_used.then_some(Value::Bool(true)),
        S_LOCKED => style.flags.locked.then_some(Value::Bool(true)),
        S_CUSTOM => (style.invariant_id == USER_STYLE).then_some(Value::Bool(true)),
        S_FONT | S_ASCII => character(CharacterKey::Font),
        S_ANSI => font(doc, view.character.as_ref()?.font_index_other),
        S_LATIN => font(
            doc,
            litchi_doc::body_text::ScriptFont::Latin.index(view.character.as_ref()?),
        ),
        S_FONT_EA => character(CharacterKey::FontEastAsia),
        S_FONT_CS => character(CharacterKey::FontComplexScript),
        S_SIZE => character(CharacterKey::Size),
        S_SIZE_CS => character(CharacterKey::SizeComplexScript),
        S_BOLD => character(CharacterKey::Bold),
        S_BOLD_CS => character(CharacterKey::BoldComplexScript),
        S_ITALIC => character(CharacterKey::Italic),
        S_ITALIC_CS => character(CharacterKey::ItalicComplexScript),
        S_COLOR if view.color && view.character.as_ref()?.color.is_none() => {
            Some(Value::Color(Color::AUTO))
        },
        S_COLOR => character(CharacterKey::Color),
        S_UNDERLINE
            if view.underline && view.character.as_ref()?.underline == UnderlineStyle::None =>
        {
            Some(Value::Token("none"))
        },
        S_UNDERLINE => character(CharacterKey::Underline),
        S_STRIKE => character(CharacterKey::Strike),
        S_DSTRIKE => character(CharacterKey::DoubleStrike),
        S_CAPS => character(CharacterKey::Caps),
        S_SMALL_CAPS => character(CharacterKey::SmallCaps),
        S_VANISH => character(CharacterKey::Vanish),
        S_HIGHLIGHT => character(CharacterKey::Highlight),
        S_SUPERSCRIPT => character(CharacterKey::Superscript),
        S_SUBSCRIPT => character(CharacterKey::Subscript),
        S_CHAR_SPACING => character(CharacterKey::Spacing),
        S_VERTICAL => view
            .position
            .then_some(vertical(view.character.as_ref()?.vertical_position)),
        S_SHADING => {
            let shade = if style.kind == StyleKind::Paragraph {
                paragraph?.shading?
            } else {
                view.character.as_ref()?.shading?.shading()?
            };
            super::node::shading_value(shade)
        },
        S_LINE => paragraph_layout(paragraph.filter(|p| p.line_spacing != Some(0))?, 23),
        S_GRID => paragraph?.use_page_setup_settings.map(Value::Bool),
        S_BIDI | S_DIRECTION => {
            let flags = view.flags.get_or_init(|| {
                litchi_doc::parts::pap::ParagraphFlags::from_sprm(
                    style.paragraph_sprms().unwrap_or_default(),
                )
            });
            let rtl = flags.get(
                litchi_doc::parts::pap::ParagraphFlag::RightToLeft,
                paragraph?,
            )?;
            Some(if index == S_BIDI {
                Value::Bool(rtl)
            } else {
                Value::Token(if rtl { "rtl" } else { "ltr" })
            })
        },
        S_LANG..=S_LANG_CS => {
            let p = view.character.as_ref()?;
            let lid = [p.language_id, p.language_id_fe, p.language_id_bidi][index - S_LANG]?;
            Some(Value::Text(
                litchi_core::language::language_tag(lid)?.into(),
            ))
        },
        S_ALIGN => paragraph
            .filter(|paragraph| {
                paragraph.logical_justification
                    || paragraph.physical_justification.is_some()
                    || paragraph.justification != Justification::Left
            })
            .map(|paragraph| Value::Token(spec::alignment_name(paragraph.justification))),
        S_SPACE_BEFORE => paragraph
            .and_then(|paragraph| paragraph.space_before)
            .and_then(|value| twips(Some(i32::from(value)))),
        S_SPACE_AFTER => paragraph
            .and_then(|paragraph| paragraph.space_after)
            .and_then(|value| twips(Some(i32::from(value)))),
        S_FIRST_LINE => twips(paragraph.and_then(|paragraph| paragraph.indent_first_line)),
        S_LEFT => twips(paragraph.and_then(|paragraph| paragraph.indent_left)),
        S_RIGHT => twips(paragraph.and_then(|paragraph| paragraph.indent_right)),
        S_OUTLINE => paragraph
            .and_then(|paragraph| paragraph.outline_level)
            .filter(|level| *level < 9)
            .map(|level| Value::Int(i64::from(level))),
        S_KEEP_NEXT => paragraph
            .filter(|p| p.keep_with_next || view.pagination[0])
            .map(|p| Value::Bool(p.keep_with_next)),
        S_KEEP_LINES => paragraph
            .filter(|p| p.keep_on_page || view.pagination[1])
            .map(|p| Value::Bool(p.keep_on_page)),
        S_PAGE_BREAK => paragraph
            .filter(|p| p.page_break_before || view.pagination[2])
            .map(|p| Value::Bool(p.page_break_before)),
        S_LINE_RULE => paragraph
            .filter(|p| p.line_spacing.is_some())
            .map(|p| Value::Token(line_rule(p))),
        S_BASE_PATH => Some(Value::Text(Cow::Owned(format!(
            "/styles/{}",
            doc.style_id(style.base_style?)?
        )))),
        S_WIDOW.. => view
            .flags
            .get_or_init(|| {
                style
                    .paragraph_sprms()
                    .map(litchi_doc::parts::pap::ParagraphFlags::from_sprm)
                    .unwrap_or_default()
            })
            .get(*spec::FLAGS.get(index - S_WIDOW)?, paragraph?)
            .map(Value::Bool),
    }
}

/// The `ST_NumberFormat` spelling of a DOC number format (`MSONFC`).
pub(crate) const fn number_format(format: NumberFormat) -> &'static str {
    use NumberFormat as F;
    match format {
        F::Arabic => "decimal",
        F::UpperRoman => "upperRoman",
        F::LowerRoman => "lowerRoman",
        F::UpperLetter => "upperLetter",
        F::LowerLetter => "lowerLetter",
        F::Ordinal => "ordinal",
        F::CardinalText => "cardinalText",
        F::OrdinalText => "ordinalText",
        F::Hex => "hex",
        F::Chicago => "chicago",
        F::IdeographDigital => "ideographDigital",
        F::JapaneseCounting => "japaneseCounting",
        F::Aiueo => "aiueo",
        F::Iroha => "iroha",
        F::DecimalFullWidth => "decimalFullWidth",
        F::DecimalHalfWidth => "decimalHalfWidth",
        F::JapaneseLegal => "japaneseLegal",
        F::JapaneseDigitalTenThousand => "japaneseDigitalTenThousand",
        F::DecimalEnclosedCircle => "decimalEnclosedCircle",
        F::DecimalFullWidth2 => "decimalFullWidth2",
        F::AiueoFullWidth => "aiueoFullWidth",
        F::IrohaFullWidth => "irohaFullWidth",
        F::DecimalZero => "decimalZero",
        F::Bullet => "bullet",
        F::Ganada => "ganada",
        F::Chosung => "chosung",
        F::DecimalEnclosedFullstop => "decimalEnclosedFullstop",
        F::DecimalEnclosedParen => "decimalEnclosedParen",
        F::DecimalEnclosedCircleChinese => "decimalEnclosedCircleChinese",
        F::IdeographEnclosedCircle => "ideographEnclosedCircle",
        F::IdeographTraditional => "ideographTraditional",
        F::IdeographZodiac => "ideographZodiac",
        F::IdeographZodiacTraditional => "ideographZodiacTraditional",
        F::TaiwaneseCounting => "taiwaneseCounting",
        F::IdeographLegalTraditional => "ideographLegalTraditional",
        F::TaiwaneseCountingThousand => "taiwaneseCountingThousand",
        F::TaiwaneseDigital => "taiwaneseDigital",
        F::ChineseCounting => "chineseCounting",
        F::ChineseLegalSimplified => "chineseLegalSimplified",
        F::ChineseCountingThousand => "chineseCountingThousand",
        F::DecimalChinese => "decimal",
        F::KoreanDigital => "koreanDigital",
        F::KoreanCounting => "koreanCounting",
        F::KoreanLegal => "koreanLegal",
        F::KoreanDigital2 => "koreanDigital2",
        F::Hebrew1 => "hebrew1",
        F::ArabicAlpha => "arabicAlpha",
        F::Hebrew2 => "hebrew2",
        F::ArabicAbjad => "arabicAbjad",
        F::HindiVowels => "hindiVowels",
        F::HindiConsonants => "hindiConsonants",
        F::HindiNumbers => "hindiNumbers",
        F::HindiCounting => "hindiCounting",
        F::ThaiLetters => "thaiLetters",
        F::ThaiNumbers => "thaiNumbers",
        F::ThaiCounting => "thaiCounting",
        F::VietnameseCounting => "vietnameseCounting",
        F::NumberInDash => "numberInDash",
        F::RussianLower => "russianLower",
        F::RussianUpper => "russianUpper",
        F::None => "none",
    }
}

/// The list definitions of the document.
pub(super) fn structures(doc: &Doc) -> &[ListStructure] {
    doc.reader()
        .ok()
        .and_then(|reader| reader.list_tables())
        .map_or(&[], |tables| tables.structures())
}

/// The number of list instances of the document.
pub(super) fn num_count(doc: &Doc) -> usize {
    doc.reader()
        .ok()
        .and_then(|reader| reader.list_tables())
        .map_or(0, |tables| tables.overrides().len())
}

/// The value at `index` of the definition table for definition `at`.
pub(super) fn abstract_num_value(doc: &Doc, at: usize, index: usize) -> Option<Value<'_>> {
    let reader = doc.parsed();
    let tables = reader.list_tables()?;
    let structure = tables.structures().get(at)?;
    match index {
        0 => i64::try_from(at).ok().map(Value::Int),
        1 => {
            let hybrid = tables
                .metadata()
                .definition(at)
                .is_some_and(|definition| definition.hybrid);
            Some(Value::Token(if hybrid {
                "hybridMultilevel"
            } else if structure.is_simple {
                "singleLevel"
            } else {
                "multilevel"
            }))
        },
        2 => reader
            .list_name_for_definition_index(at)
            .filter(|name| !name.is_empty())
            .map(|name| Value::Text(Cow::Borrowed(name))),
        _ => None,
    }
}

/// The value at `index` of the instance table for instance `at`.
pub(super) fn num_value(doc: &Doc, at: usize, index: usize) -> Option<Value<'_>> {
    let tables = doc.parsed().list_tables()?;
    let instance = tables.overrides().get(at)?;
    match index {
        0 => i64::try_from(at + 1).ok().map(Value::Int),
        1 => tables
            .structures()
            .iter()
            .position(|structure| structure.list_id == instance.list_id)
            .and_then(|position| i64::try_from(position).ok())
            .map(Value::Int),
        level @ 2..=10 => {
            let level = u8::try_from(level - 2).ok()?;
            instance
                .level_override(level)
                .and_then(|lfolvl| lfolvl.start_at)
                .map(|start| Value::Int(i64::from(start)))
        },
        _ => None,
    }
}

/// The value at `index` of the level table for `level` of definition
/// `definition`.
pub(super) fn level_value<'a>(
    doc: &'a Doc,
    definition: usize,
    level: &'a ListLevel,
    view: &LevelView,
    index: usize,
) -> Option<Value<'a>> {
    let metadata = doc
        .parsed()
        .list_tables()
        .and_then(|tables| tables.metadata().level(definition, level.level));
    let character = |key| {
        view.character
            .as_ref()
            .and_then(|character| character_value(doc, character, key))
    };
    let paragraph = view.paragraph.as_ref();
    match index {
        L_ILVL => Some(Value::Int(i64::from(level.level))),
        L_START => Some(Value::Int(i64::from(level.start_at))),
        L_FORMAT => Some(Value::Text(Cow::Borrowed(number_format(
            level.number_format,
        )))),
        L_TEXT => Some(Value::Text(Cow::Borrowed(level.number_text.as_str()))),
        L_JUSTIFICATION => Some(Value::Token(match level.alignment {
            ListAlignment::Left => "left",
            ListAlignment::Center => "center",
            ListAlignment::Right => "right",
        })),
        L_SUFFIX => metadata.map(|metadata| {
            Value::Token(match metadata.follow_character {
                ListFollowCharacter::Tab => "tab",
                ListFollowCharacter::Space => "space",
                ListFollowCharacter::Nothing => "nothing",
            })
        }),
        L_RESTART => metadata
            .and_then(|metadata| metadata.restart_limit)
            .map(|limit| Value::Int(i64::from(limit))),
        L_LEGAL => metadata
            .filter(|metadata| metadata.legal_numbering)
            .map(|_| Value::Bool(true)),
        L_INDENT => paragraph
            .and_then(|paragraph| paragraph.indent_left)
            .map(|value| Value::Int(i64::from(value))),
        L_HANGING => paragraph
            .and_then(|paragraph| paragraph.indent_first_line)
            .filter(|value| *value < 0)
            .map(|value| Value::Int(-i64::from(value))),
        L_FONT => character(CharacterKey::Font),
        L_SIZE => character(CharacterKey::Size),
        L_COLOR => character(CharacterKey::Color),
        L_BOLD => character(CharacterKey::Bold),
        L_ITALIC => character(CharacterKey::Italic),
        _ => None,
    }
}

/// A paragraph's `style`, `styleId` or `styleName`, or its list `numFmt`,
/// `listStyle`, `start` or `numLevel`. The `Normal` style (`istd` 0) is
/// reported as no style, as a DOCX paragraph without `w:pStyle` is.
pub(super) fn paragraph_value<'a>(
    doc: &'a Doc,
    paragraph: &litchi_doc::Paragraph,
    key: ParagraphKey,
) -> Option<Value<'a>> {
    let reader = doc.parsed();
    match key {
        ParagraphKey::StyleId => {
            let istd = paragraph
                .properties()
                .style_index
                .filter(|istd| *istd != 0)?;
            style_id(doc, istd)
        },
        ParagraphKey::StyleName => {
            let istd = paragraph
                .properties()
                .style_index
                .filter(|istd| *istd != 0)?;
            let style = reader.stylesheet()?.get(istd)?;
            Some(Value::Text(Cow::Borrowed(style.name.as_str())))
        },
        ParagraphKey::NumberFormat
        | ParagraphKey::ListStyle
        | ParagraphKey::Start
        | ParagraphKey::Level => {
            let binding = reader.paragraph_list_binding(paragraph)?;
            let level = binding.effective_level();
            match key {
                ParagraphKey::NumberFormat => Some(Value::Text(Cow::Borrowed(number_format(
                    level.number_format,
                )))),
                ParagraphKey::ListStyle => Some(Value::Token(if level.is_bullet() {
                    "bullet"
                } else {
                    "ordered"
                })),
                ParagraphKey::Start => Some(Value::Int(i64::from(binding.effective_start_at()))),
                _ => Some(Value::Int(i64::from(binding.level))),
            }
        },
    }
}

/// The paragraph keys [`paragraph_value`] answers.
#[derive(Clone, Copy)]
pub(super) enum ParagraphKey {
    StyleId,
    StyleName,
    NumberFormat,
    ListStyle,
    Start,
    Level,
}

/// A run's `rStyle`: its character style, unless that is the default
/// character style.
pub(super) fn run_style<'a>(doc: &'a Doc, run: &litchi_doc::Run) -> Option<Value<'a>> {
    let istd = run
        .properties()
        .style_index
        .filter(|istd| *istd != DEFAULT_CHARACTER_STYLE)?;
    style_id(doc, istd)
}

pub(super) fn width_value(width: litchi_doc::parts::tap::TableWidth) -> Value<'static> {
    use litchi_doc::parts::tap::WidthType;
    Value::Text(Cow::Owned(match width.width_type {
        WidthType::Auto => "auto".into(),
        WidthType::Twips => format!("{}dxa", width.value),
        WidthType::Percentage => format!("{}%", f64::from(width.value) / 50.0),
    }))
}

pub(super) fn vertical(position: VerticalPosition) -> Value<'static> {
    Value::Token(match position {
        VerticalPosition::Superscript => "superscript",
        VerticalPosition::Subscript => "subscript",
        VerticalPosition::Normal => "baseline",
    })
}

fn line_rule(p: &ParagraphProperties) -> &'static str {
    use litchi_doc::parts::pap::LineSpacingType;
    match p.line_spacing_type {
        LineSpacingType::AtLeast => "atLeast",
        LineSpacingType::Exactly => "exact",
        _ => "auto",
    }
}

pub(super) fn paragraph_layout(p: &ParagraphProperties, index: usize) -> Option<Value<'static>> {
    let rule = line_rule(p);
    match index {
        23 => {
            let line = f64::from(p.line_spacing?).abs();
            let text = if rule == "auto" {
                let spacing = format!("{:.4}", line / 240.0);
                format!("{}x", spacing.trim_end_matches('0').trim_end_matches('.'))
            } else {
                format!("{}pt", line / 20.0)
            };
            Some(Value::Text(Cow::Owned(text)))
        },
        24 => p.line_spacing.map(|_| Value::Text(Cow::Borrowed(rule))),
        32 => p
            .shading?
            .foreground_color
            .map(|(r, g, b)| Value::Color(Color::rgb(r, g, b))),
        33 => Some(Value::Int(i64::from(p.shading?.pattern as u8))),
        31 if p.shading? == Default::default() => Some(Value::Color(Color::AUTO)),
        31 => p
            .shading?
            .background_color
            .map(|(r, g, b)| Value::Color(Color::rgb(r, g, b))),
        25..=30 => {
            let border = match index {
                25 => p.borders.top,
                26 => p.borders.left,
                27 => p.borders.bottom,
                28 => p.borders.right,
                29 => p.borders.between,
                _ => p.borders.bar,
            }?;
            border_value(border)
        },
        _ => None,
    }
}

pub(super) fn border_value(border: litchi_doc::parts::pap::Border) -> Option<Value<'static>> {
    let style = super::edit::decoration::style_name(border.style)?;
    let color = border
        .color
        .map(|(r, g, b)| format!("{r:02X}{g:02X}{b:02X}"))
        .unwrap_or_default();
    Some(Value::Text(Cow::Owned(format!(
        "{style};{};{color};{}",
        border.width, border.spacing
    ))))
}
