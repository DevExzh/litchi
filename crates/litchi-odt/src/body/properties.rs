//! Local formatting read from automatic styles, and the typed edits that
//! derive new automatic styles.

use std::borrow::Cow;

use litchi_core::{Error, Result};
use litchi_odf_common::value::{
    ColorOrTransparent, Length, LengthOrPercent, LineHeight, LineStyle, RGBColor, TabStopType,
    TextAlign, VerticalAlign, parse_color,
};

use super::xml::{self, Ns, Prefixes};

mod effective;
mod effects;
pub use effects::{Emphasis, TextEffects};
pub(super) mod scripts;
pub(super) use effective::Resolved;
pub use scripts::ScriptUpdate;

type Slots<'a> = [Option<Field<'a>>; 12];

// A direct read borrows the XML. A cached declaration outlives the view
// and shares its allocation with every style that inherits the value.
#[derive(Clone, Debug, Eq)]
enum Field<'a> {
    Local(&'a str),
    Shared(std::sync::Arc<str>),
}

impl std::ops::Deref for Field<'_> {
    type Target = str;
    fn deref(&self) -> &str {
        match self {
            Self::Local(value) => value,
            Self::Shared(value) => value,
        }
    }
}

impl PartialEq for Field<'_> {
    fn eq(&self, other: &Self) -> bool {
        **self == **other
    }
}

fn local(raw: &str) -> Field<'_> {
    match xml::unescape(raw) {
        Cow::Borrowed(value) => Field::Local(value),
        Cow::Owned(value) => Field::Shared(value.into()),
    }
}

fn shared(raw: &str) -> Field<'static> {
    Field::Shared(xml::unescape(raw).as_ref().into())
}

fn bold(weight: &str) -> bool {
    weight == "bold" || weight.parse::<u16>().is_ok_and(|weight| weight >= 600)
}

fn italic(style: &str) -> bool {
    matches!(style, "italic" | "oblique")
}

fn family(font: &str) -> String {
    if font.contains(' ') {
        format!("'{font}'")
    } else {
        font.to_owned()
    }
}

/// Character properties a style sets (`style:text-properties`), as written.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct TextProperties<'a> {
    fields: Cow<'a, Slots<'a>>,
    extra: Cow<'a, [(usize, Field<'a>)]>,
    effects: TextEffects,
}

impl<'a> TextProperties<'a> {
    pub(crate) fn read(tag: &'a str, prefixes: &Prefixes) -> Self {
        let mut values = Self::default();
        values.overlay(tag, prefixes, local);
        values
    }

    fn overlay<'t>(&mut self, tag: &'t str, prefixes: &Prefixes, store: fn(&'t str) -> Field<'a>) {
        let fields = self.fields.to_mut();
        let mut local_font = false;
        let mut seen = 0;
        let mut size = None;
        let mut color = None;
        for (name, raw) in xml::attributes(tag) {
            let Some((ns, local)) = prefixes.resolve(name.as_bytes()) else {
                continue;
            };
            let slot = match (ns, local) {
                (Ns::Fo, b"font-weight") => 0,
                (Ns::Fo, b"font-style") => 1,
                (Ns::Style, b"text-underline-style") => 2,
                (Ns::Style, b"text-line-through-style") => 3,
                (Ns::Fo, b"font-size") => {
                    size = Some(raw);
                    continue;
                },
                (Ns::Fo, b"color") => {
                    color = Some(raw);
                    continue;
                },
                (Ns::Style, b"font-name") => 6,
                (Ns::Fo, b"font-family") => 7,
                (Ns::Fo, b"background-color") => 8,
                (Ns::Style, b"text-position") => 9,
                (Ns::Fo, b"text-transform") => 10,
                (Ns::Fo, b"font-variant") => 11,
                // A relative size and an automatic color displace absolute values.
                (Ns::Style, b"font-size-rel") => {
                    Self::extra_field(&mut self.extra, ns, local, raw, store, &mut seen);
                    fields[4] = None;
                    continue;
                },
                (Ns::Style, b"use-window-font-color")
                    if matches!(&*xml::unescape(raw), "true" | "1") =>
                {
                    Self::extra_field(&mut self.extra, ns, local, raw, store, &mut seen);
                    fields[5] = None;
                    continue;
                },
                _ if self.effects.read(ns, local, raw) => continue,
                _ => {
                    Self::extra_field(&mut self.extra, ns, local, raw, store, &mut seen);
                    continue;
                },
            };
            if !local_font && matches!(slot, 6 | 7) {
                fields[6] = None;
                fields[7] = None;
                local_font = true;
            }
            fields[slot] = Some(store(raw));
        }
        // Alternate declarations mask inherited values. Explicit values
        // on the same tag take precedence independent of attribute order.
        for (slot, explicit) in [(13, size), (14, color)] {
            if explicit.is_some() && seen & (1 << slot) == 0 {
                self.extra.to_mut().retain(|(i, _)| *i != slot);
            }
        }
        if let Some(raw) = size {
            fields[4] = Some(store(raw));
        }
        if let Some(raw) = color {
            fields[5] = Some(store(raw));
        }
    }

    /// Whether the weight is bold (`fo:font-weight` `bold` or 600 and up).
    #[must_use]
    pub fn bold(&self) -> Option<bool> {
        self.fields[0].as_deref().map(bold)
    }

    /// Whether the posture is italic or oblique.
    #[must_use]
    pub fn italic(&self) -> Option<bool> {
        self.fields[1].as_deref().map(italic)
    }

    /// Whether text is underlined (`style:text-underline-style` other than
    /// `none`).
    #[must_use]
    pub fn underline(&self) -> Option<bool> {
        self.fields[2].as_deref().map(|style| style != "none")
    }

    /// `style:text-underline-style`; `None` when absent or not an ODF line
    /// style.
    #[must_use]
    pub fn underline_style(&self) -> Option<LineStyle> {
        self.fields[2].as_deref().and_then(LineStyle::parse)
    }

    /// Whether text is struck through.
    #[must_use]
    pub fn strike(&self) -> Option<bool> {
        self.fields[3].as_deref().map(|style| style != "none")
    }

    /// `fo:font-size` (`12pt`, `120%`); `None` when absent or malformed.
    #[must_use]
    pub fn size(&self) -> Option<LengthOrPercent> {
        self.fields[4].as_deref().and_then(|size| size.parse().ok())
    }

    /// `fo:color`; `None` when absent or not `#rrggbb`.
    #[must_use]
    pub fn color(&self) -> Option<RGBColor> {
        self.fields[5]
            .as_deref()
            .and_then(|color| parse_color(color).ok())
    }

    /// The font: `style:font-name`, else `fo:font-family` without quotes.
    #[must_use]
    pub fn font(&self) -> Option<&str> {
        self.fields[6].as_deref().or_else(|| {
            self.fields[7]
                .as_deref()
                .map(|family| family.trim_matches(|c| c == '\'' || c == '"'))
        })
    }

    /// `fo:background-color` (`#rrggbb` or `transparent`); `None` when
    /// absent or malformed.
    #[must_use]
    pub fn highlight(&self) -> Option<ColorOrTransparent> {
        self.fields[8]
            .as_deref()
            .and_then(|color| color.parse().ok())
    }

    /// Whether the text is raised (`style:text-position` `super` or a
    /// positive offset).
    #[must_use]
    pub fn superscript(&self) -> Option<bool> {
        self.fields[9].as_deref().map(|position| {
            let offset = position.split_whitespace().next().unwrap_or("0%");
            offset == "super"
                || offset
                    .trim_end_matches('%')
                    .parse::<f64>()
                    .is_ok_and(|v| v > 0.0)
        })
    }

    /// Whether the text is lowered (`style:text-position` `sub` or a negative
    /// offset).
    #[must_use]
    pub fn subscript(&self) -> Option<bool> {
        self.fields[9].as_deref().map(|position| {
            let offset = position.split_whitespace().next().unwrap_or("0%");
            offset == "sub"
                || offset
                    .trim_end_matches('%')
                    .parse::<f64>()
                    .is_ok_and(|v| v < 0.0)
        })
    }

    /// Whether letters are capitalized (`fo:text-transform` `uppercase`).
    #[must_use]
    pub fn caps(&self) -> Option<bool> {
        self.fields[10].as_deref().map(|value| value == "uppercase")
    }

    /// Whether letters are small capitals (`fo:font-variant`).
    #[must_use]
    pub fn small_caps(&self) -> Option<bool> {
        self.fields[11]
            .as_deref()
            .map(|value| value == "small-caps")
    }
}

/// Paragraph properties a style sets (`style:paragraph-properties`).
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParagraphProperties<'a> {
    fields: Cow<'a, Slots<'a>>,
    keep_lines: Option<bool>,
    widows: Option<bool>,
    orphans: Option<bool>,
}

impl<'a> ParagraphProperties<'a> {
    pub(crate) fn read(tag: &'a str, prefixes: &Prefixes) -> Self {
        let mut values = Self::default();
        values.overlay(tag, prefixes, local);
        values
    }

    fn overlay<'t>(&mut self, tag: &'t str, prefixes: &Prefixes, store: fn(&'t str) -> Field<'a>) {
        let fields = self.fields.to_mut();
        let mut sides = 0u8;
        let mut margin = None;
        let mut height = None;
        for (name, raw) in xml::attributes(tag) {
            let Some((ns, local)) = prefixes.resolve(name.as_bytes()) else {
                continue;
            };
            let slot = match (ns, local) {
                (Ns::Fo, b"text-align") => 0,
                (Ns::Fo, b"margin-top") => 1,
                (Ns::Fo, b"margin-bottom") => 2,
                (Ns::Fo, b"margin-left") => 3,
                (Ns::Fo, b"margin-right") => 4,
                (Ns::Fo, b"text-indent") => 5,
                (Ns::Fo, b"line-height") => {
                    height = Some(raw);
                    continue;
                },
                (Ns::Fo, b"keep-with-next") => 7,
                (Ns::Fo, b"break-before") => 8,
                (Ns::Fo, b"background-color") => 9,
                (Ns::Fo, b"margin") => {
                    margin = Some(store(raw));
                    continue;
                },
                (Ns::Style, b"line-height-at-least" | b"line-spacing") => {
                    fields[6] = None;
                    continue;
                },
                (Ns::Fo, b"keep-together") => {
                    self.keep_lines = match xml::unescape(raw).as_ref() {
                        "always" => Some(true),
                        "auto" => Some(false),
                        _ => None,
                    };
                    continue;
                },
                (Ns::Fo, b"widows" | b"orphans") => {
                    let control = xml::unescape(raw).parse::<u32>().ok().map(|n| n >= 2);
                    if local == b"widows" {
                        self.widows = control;
                    } else {
                        self.orphans = control;
                    }
                    continue;
                },
                _ => continue,
            };
            if (1..=4).contains(&slot) {
                sides |= 1 << slot;
            }
            fields[slot] = Some(store(raw));
        }
        if let Some(raw) = height {
            fields[6] = Some(store(raw));
        }
        if let Some(value) = margin {
            for (side, slot) in fields[1..=4].iter_mut().enumerate() {
                if sides & (2 << side) == 0 {
                    *slot = Some(value.clone());
                }
            }
        }
    }

    /// The alignment, normalized to [`TextAlign::Left`], [`TextAlign::Right`],
    /// [`TextAlign::Center`] or [`TextAlign::Justify`] (`start` reads as left
    /// and `end` as right); `None` when absent or out of vocabulary.
    #[must_use]
    pub fn align(&self) -> Option<TextAlign> {
        self.fields[0]
            .as_deref()
            .and_then(TextAlign::parse)
            .map(|align| match align {
                TextAlign::Start => TextAlign::Left,
                TextAlign::End => TextAlign::Right,
                other => other,
            })
    }

    /// `fo:margin-top`; `None` when absent or malformed.
    #[must_use]
    pub fn space_before(&self) -> Option<LengthOrPercent> {
        parse_value(self.fields[1].as_deref())
    }

    /// `fo:margin-bottom`; `None` when absent or malformed.
    #[must_use]
    pub fn space_after(&self) -> Option<LengthOrPercent> {
        parse_value(self.fields[2].as_deref())
    }

    /// `fo:margin-left`; `None` when absent or malformed.
    #[must_use]
    pub fn indent(&self) -> Option<LengthOrPercent> {
        parse_value(self.fields[3].as_deref())
    }

    /// `fo:margin-right`; `None` when absent or malformed.
    #[must_use]
    pub fn right_indent(&self) -> Option<LengthOrPercent> {
        parse_value(self.fields[4].as_deref())
    }

    /// `fo:text-indent`; `None` when absent or malformed.
    #[must_use]
    pub fn first_line_indent(&self) -> Option<LengthOrPercent> {
        parse_value(self.fields[5].as_deref())
    }

    /// `fo:line-height` (`normal`, `115%`, `0.5cm`); `None` when absent or
    /// malformed.
    #[must_use]
    pub fn line_height(&self) -> Option<LineHeight> {
        parse_value(self.fields[6].as_deref())
    }

    /// Whether the paragraph keeps with the next (`fo:keep-with-next`
    /// `always`).
    #[must_use]
    pub fn keep_next(&self) -> Option<bool> {
        self.fields[7].as_deref().map(|value| value == "always")
    }

    /// Whether the lines stay together across page breaks (`fo:keep-together`).
    #[must_use]
    pub const fn keep_lines(&self) -> Option<bool> {
        self.keep_lines
    }

    /// Whether both `fo:widows` and `fo:orphans` require at least two lines.
    /// Absent or conflicting settings have no single boolean value.
    #[must_use]
    pub fn widow_control(&self) -> Option<bool> {
        self.widows.filter(|&widows| self.orphans == Some(widows))
    }

    /// Whether a page break precedes the paragraph (`fo:break-before`
    /// `page`).
    #[must_use]
    pub fn page_break_before(&self) -> Option<bool> {
        self.fields[8].as_deref().map(|value| value == "page")
    }

    /// `fo:background-color`; `None` when absent or malformed.
    #[must_use]
    pub fn shading(&self) -> Option<ColorOrTransparent> {
        parse_value(self.fields[9].as_deref())
    }
}

/// Parse an attribute value, reading a malformed one as absent.
fn parse_value<T: std::str::FromStr>(raw: Option<&str>) -> Option<T> {
    raw.and_then(|value| value.parse().ok())
}

/// Cell properties a style sets (`style:table-cell-properties`).
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct CellProperties<'a> {
    background: Option<Cow<'a, str>>,
    vertical_align: Option<Cow<'a, str>>,
}

impl<'a> CellProperties<'a> {
    pub(crate) fn read(tag: &'a str, prefixes: &Prefixes) -> Self {
        let mut properties = Self::default();
        for (name, value) in xml::attributes(tag) {
            match prefixes.resolve(name.as_bytes()) {
                Some((Ns::Fo, b"background-color")) => {
                    properties.background = Some(xml::unescape(value));
                },
                Some((Ns::Style, b"vertical-align")) => {
                    properties.vertical_align = Some(xml::unescape(value));
                },
                _ => {},
            }
        }
        properties
    }

    /// `fo:background-color`; `None` when absent or malformed.
    #[must_use]
    pub fn shading(&self) -> Option<ColorOrTransparent> {
        parse_value(self.background.as_deref())
    }

    /// `style:vertical-align`; `None` when absent or out of vocabulary.
    #[must_use]
    pub fn vertical_align(&self) -> Option<VerticalAlign> {
        self.vertical_align
            .as_deref()
            .and_then(VerticalAlign::parse)
    }
}

/// Character properties to set on a run, paragraph or heading. Each field
/// left `None` keeps what the node's style had.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct TextPropertyUpdate {
    /// Bold (`fo:font-weight`, with its Asian and complex twins).
    pub bold: Option<bool>,
    /// Italic (`fo:font-style`, with its twins).
    pub italic: Option<bool>,
    /// Single underline, or none.
    pub underline: Option<bool>,
    /// Single strike-through, or none.
    pub strike: Option<bool>,
    /// The font size.
    pub size: Option<Length>,
    /// The colour.
    pub color: Option<RGBColor>,
    /// The font family name.
    pub font: Option<String>,
    /// The highlight.
    pub highlight: Option<ColorOrTransparent>,
    /// Superscript (`true`), or normal position (`false`).
    pub superscript: Option<bool>,
    /// Subscript (`true`), or normal position (`false`).
    pub subscript: Option<bool>,
    /// All capitals, or none.
    pub caps: Option<bool>,
    /// Small capitals, or normal.
    pub small_caps: Option<bool>,
    /// Script overrides and letter spacing.
    pub scripts: Option<Box<ScriptUpdate>>,
    /// Character decorations.
    pub effects: TextEffects,
}

// The same token assignments are emitted for automatic and named styles.
#[inline(never)]
fn push_token(out: &mut Vec<(Ns, &'static str, String)>, ns: Ns, local: &'static str, token: &str) {
    out.push((ns, local, token.to_owned()));
}

impl TextPropertyUpdate {
    /// An edit that changes nothing.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Whether the edit sets nothing.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    /// Merge `later` over this edit: its set fields win.
    pub fn merge(&mut self, later: &Self) {
        macro_rules! take {
            ($($field:ident),*) => {$(
                if later.$field.is_some() {
                    self.$field.clone_from(&later.$field);
                }
            )*};
        }
        if later.effects.double_strike == Some(true) {
            self.strike = None;
        }
        self.effects.merge(later.effects);
        if self.scripts.is_some() || later.scripts.is_some() {
            self.scripts.get_or_insert_with(Box::default).merge(later);
        }
        take!(
            bold,
            italic,
            underline,
            strike,
            size,
            color,
            font,
            highlight,
            superscript,
            subscript,
            caps,
            small_caps
        );
    }

    pub(crate) fn validate(&self) -> Result<()> {
        if let Some(scripts) = &self.scripts {
            scripts.validate()?;
        }
        if let Some(size) = self.size {
            check_length(size, "font size", false)?;
        }
        if let Some(font) = &self.font {
            if font.is_empty() || font.len() > 256 {
                return Err(Error::InvalidFormat(
                    "ODT font names hold 1 to 256 bytes".to_string(),
                ));
            }
            xml::check_text(font, "font name")?;
        }
        Ok(())
    }

    /// The `(namespace, local, value)` attributes this edit writes.
    pub(crate) fn attributes(&self) -> Vec<(Ns, &'static str, String)> {
        let mut out = Vec::new();
        let scripts = self.scripts.as_deref();
        if let Some(bold) = self.bold {
            let value = if bold { "bold" } else { "normal" };
            push_token(&mut out, Ns::Fo, "font-weight", value);
            push_token(&mut out, Ns::Style, "font-weight-asian", value);
        }
        if let Some(bold) = scripts.and_then(|s| s.bold).or(self.bold) {
            push_token(
                &mut out,
                Ns::Style,
                "font-weight-complex",
                if bold { "bold" } else { "normal" },
            );
        }
        if let Some(italic) = self.italic {
            let value = if italic { "italic" } else { "normal" };
            push_token(&mut out, Ns::Fo, "font-style", value);
            push_token(&mut out, Ns::Style, "font-style-asian", value);
        }
        if let Some(italic) = scripts.and_then(|s| s.italic).or(self.italic) {
            push_token(
                &mut out,
                Ns::Style,
                "font-style-complex",
                if italic { "italic" } else { "normal" },
            );
        }
        if let Some(underline) = self
            .underline
            .or(self.effects.underline_color.map(|_| true))
        {
            if underline {
                push_token(&mut out, Ns::Style, "text-underline-style", "solid");
                push_token(&mut out, Ns::Style, "text-underline-width", "auto");
                if self.effects.underline_color.is_none() {
                    push_token(&mut out, Ns::Style, "text-underline-color", "font-color");
                }
            } else {
                push_token(&mut out, Ns::Style, "text-underline-style", "none");
            }
        }
        if let Some(strike) = self.strike.or(self.effects.double_strike) {
            let value = if strike { "solid" } else { "none" };
            push_token(&mut out, Ns::Style, "text-line-through-style", value);
        }
        if let Some(size) = self.size {
            out.push((Ns::Fo, "font-size", size.to_string()));
            out.push((Ns::Style, "font-size-asian", size.to_string()));
        }
        if let Some(size) = scripts.and_then(|s| s.size).or(self.size) {
            out.push((Ns::Style, "font-size-complex", size.to_string()));
        }
        if let Some(color) = self.color {
            out.push((Ns::Fo, "color", color.to_hex_string()));
        }
        if let Some(font) = &self.font {
            out.push((Ns::Fo, "font-family", family(font)));
        }
        if let Some(scripts) = scripts {
            scripts.attributes(&mut out);
        }
        self.effects.attributes(&mut out);
        if let Some(highlight) = self.highlight {
            out.push((Ns::Fo, "background-color", highlight.to_string()));
        }
        match (self.superscript, self.subscript) {
            (Some(true), _) => push_token(&mut out, Ns::Style, "text-position", "super 58%"),
            (_, Some(true)) => push_token(&mut out, Ns::Style, "text-position", "sub 58%"),
            (Some(false), _) | (_, Some(false)) => {
                push_token(&mut out, Ns::Style, "text-position", "0% 100%");
            },
            (None, None) => {},
        }
        if let Some(caps) = self.caps {
            let value = if caps { "uppercase" } else { "none" };
            push_token(&mut out, Ns::Fo, "text-transform", value);
        }
        if let Some(small_caps) = self.small_caps {
            let value = if small_caps { "small-caps" } else { "normal" };
            push_token(&mut out, Ns::Fo, "font-variant", value);
        }
        out
    }
}

/// Paragraph properties to set on a paragraph or heading.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct ParagraphPropertyUpdate {
    /// The alignment; [`TextAlign::Left`] and [`TextAlign::Right`] are
    /// written as `start` and `end`.
    pub align: Option<TextAlign>,
    /// Space above (not negative).
    pub space_before: Option<Length>,
    /// Space below (not negative).
    pub space_after: Option<Length>,
    /// Left indent (may be negative).
    pub indent: Option<Length>,
    /// Right indent (may be negative).
    pub right_indent: Option<Length>,
    /// First-line indent (may be negative).
    pub first_line_indent: Option<Length>,
    /// Line height: a positive percentage (`115%`) or a length; `normal`
    /// is not written by this edit.
    pub line_height: Option<LineHeight>,
    /// Keep with the next paragraph.
    pub keep_next: Option<bool>,
    /// Keep the lines of this paragraph together across page breaks.
    pub keep_lines: Option<bool>,
    /// Require two lines on either side of a break, or zero to disable the constraint.
    pub widow_control: Option<bool>,
    /// Start on a new page.
    pub page_break_before: Option<bool>,
    /// Background colour, or transparent.
    pub shading: Option<ColorOrTransparent>,
    /// The paragraph's tab stops (`style:tab-stops`), replacing the ones
    /// its automatic style declares; an empty list declares none.
    pub tab_stops: Option<Vec<TabStopSpec>>,
}

/// One tab stop a [`ParagraphPropertyUpdate`] declares (`style:tab-stop`).
#[derive(Clone, Debug, PartialEq)]
#[non_exhaustive]
pub struct TabStopSpec {
    /// `style:position`, measured from the paragraph's start indent.
    pub position: Length,
    /// `style:type`; absent means left.
    pub kind: Option<TabStopType>,
    /// `style:leader-style`.
    pub leader_style: Option<LineStyle>,
    /// `style:leader-text`: one leader character.
    pub leader_text: Option<char>,
    /// `style:char`: the alignment character of a `char` stop.
    pub character: Option<char>,
}

impl TabStopSpec {
    /// A left tab stop at `position`.
    #[must_use]
    pub const fn new(position: Length) -> Self {
        Self {
            position,
            kind: None,
            leader_style: None,
            leader_text: None,
            character: None,
        }
    }

    fn validate(&self) -> Result<()> {
        check_length(self.position, "tab stop position", false)?;
        for (value, field) in [
            (self.leader_text, "leader text"),
            (self.character, "alignment character"),
        ] {
            if value.is_some_and(char::is_control) {
                return Err(Error::InvalidFormat(format!(
                    "ODT tab stop {field} is a control character"
                )));
            }
        }
        if self.kind == Some(TabStopType::Char) && self.character.is_none() {
            return Err(Error::InvalidFormat(
                "an ODT char tab stop needs its alignment character".to_owned(),
            ));
        }
        Ok(())
    }

    fn push_xml(&self, out: &mut String, prefixes: &Prefixes) {
        out.push('<');
        prefixes.push_name(out, Ns::Style, "tab-stop");
        for (local, value) in [
            ("position", Some(self.position.to_string())),
            ("type", self.kind.map(|kind| kind.as_str().to_owned())),
            ("char", self.character.map(String::from)),
            (
                "leader-style",
                self.leader_style.map(|style| style.as_str().to_owned()),
            ),
            ("leader-text", self.leader_text.map(String::from)),
        ] {
            if let Some(value) = value {
                out.push(' ');
                prefixes.push_name(out, Ns::Style, local);
                out.push_str("=\"");
                xml::escape_into(out, &value);
                out.push('"');
            }
        }
        out.push_str("/>");
    }
}

impl ParagraphPropertyUpdate {
    /// An edit that changes nothing.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Whether the edit sets nothing.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    /// Merge `later` over this edit: its set fields win.
    pub fn merge(&mut self, later: &Self) {
        macro_rules! take {
            ($($field:ident),*) => {$(
                if later.$field.is_some() {
                    self.$field.clone_from(&later.$field);
                }
            )*};
        }
        take!(
            align,
            space_before,
            space_after,
            indent,
            right_indent,
            first_line_indent,
            line_height,
            keep_next,
            keep_lines,
            widow_control,
            page_break_before,
            shading,
            tab_stops
        );
    }

    pub(crate) fn validate(&self) -> Result<()> {
        for (value, field, signed) in [
            (self.space_before, "space before", false),
            (self.space_after, "space after", false),
            (self.indent, "indent", true),
            (self.right_indent, "right indent", true),
            (self.first_line_indent, "first-line indent", true),
        ] {
            if let Some(value) = value {
                check_length(value, field, signed)?;
            }
        }
        match self.line_height {
            Some(LineHeight::Length(height)) => check_length(height, "line height", false)?,
            Some(LineHeight::Percent(percent)) if percent.value() <= 0.0 => {
                return Err(Error::InvalidFormat(
                    "ODT line height percentage is not positive".to_owned(),
                ));
            },
            Some(LineHeight::Normal) => {
                return Err(Error::InvalidFormat(
                    "ODT line height is not a percentage or a length".to_owned(),
                ));
            },
            Some(LineHeight::Percent(_)) | None => {},
        }
        if let Some(stops) = &self.tab_stops {
            if stops.len() > 256 {
                return Err(Error::InvalidFormat(
                    "an ODT paragraph declares at most 256 tab stops".to_owned(),
                ));
            }
            for stop in stops {
                stop.validate()?;
            }
        }
        Ok(())
    }

    /// The `style:tab-stops` element the edit declares, if it sets tab
    /// stops.
    pub(crate) fn tab_stops_xml(&self, prefixes: &Prefixes) -> Option<String> {
        let stops = self.tab_stops.as_ref()?;
        let mut out = String::from("<");
        prefixes.push_name(&mut out, Ns::Style, "tab-stops");
        if stops.is_empty() {
            out.push_str("/>");
            return Some(out);
        }
        out.push('>');
        for stop in stops {
            stop.push_xml(&mut out, prefixes);
        }
        out.push_str("</");
        prefixes.push_name(&mut out, Ns::Style, "tab-stops");
        out.push('>');
        Some(out)
    }

    pub(crate) fn attributes(&self) -> Vec<(Ns, &'static str, String)> {
        let mut out = Vec::new();
        if let Some(align) = self.align {
            let value = match align {
                TextAlign::Left => TextAlign::Start,
                TextAlign::Right => TextAlign::End,
                other => other,
            };
            push_token(&mut out, Ns::Fo, "text-align", value.as_str());
        }
        for (value, local) in [
            (self.space_before, "margin-top"),
            (self.space_after, "margin-bottom"),
            (self.indent, "margin-left"),
            (self.right_indent, "margin-right"),
            (self.first_line_indent, "text-indent"),
        ] {
            if let Some(value) = value {
                out.push((Ns::Fo, local, value.to_string()));
            }
        }
        if let Some(height) = self.line_height {
            out.push((Ns::Fo, "line-height", height.to_string()));
        }
        for (keep, local) in [
            (self.keep_next, "keep-with-next"),
            (self.keep_lines, "keep-together"),
        ] {
            if let Some(keep) = keep {
                let value = if keep { "always" } else { "auto" };
                push_token(&mut out, Ns::Fo, local, value);
            }
        }
        if let Some(control) = self.widow_control {
            let count = if control { "2" } else { "0" };
            push_token(&mut out, Ns::Fo, "widows", count);
            push_token(&mut out, Ns::Fo, "orphans", count);
        }
        if let Some(page) = self.page_break_before {
            let value = if page { "page" } else { "auto" };
            push_token(&mut out, Ns::Fo, "break-before", value);
        }
        if let Some(color) = self.shading {
            out.push((Ns::Fo, "background-color", color.to_string()));
        }
        out
    }
}

/// A length an ODT edit may write: a unit ODF admits and a finite value
/// below one million, not negative unless `signed`.
pub(crate) fn check_length(value: Length, field: &str, signed: bool) -> Result<()> {
    use litchi_odf_common::value::LengthUnit;

    let unit = matches!(
        value.unit(),
        LengthUnit::Point
            | LengthUnit::Pica
            | LengthUnit::Centimeter
            | LengthUnit::Millimeter
            | LengthUnit::Inch
            | LengthUnit::Pixel
    );
    let number = value.value();
    if unit && number.is_finite() && (signed || number >= 0.0) && number.abs() < 1.0e6 {
        Ok(())
    } else {
        Err(Error::InvalidFormat(format!(
            "ODT {field} is not an ODF length"
        )))
    }
}

/// An ODF length as text: a decimal number and one of the units ODF admits.
pub(crate) fn check_length_text(value: &str, field: &str, signed: bool) -> Result<()> {
    let unit_start = value
        .find(|c: char| c.is_ascii_alphabetic())
        .unwrap_or(value.len());
    let (number, unit) = value.split_at(unit_start);
    let ok = matches!(unit, "pt" | "pc" | "cm" | "mm" | "in" | "px")
        && number.parse::<f64>().is_ok_and(|number| {
            number.is_finite() && (signed || number >= 0.0) && number.abs() < 1.0e6
        })
        && !number.starts_with('+');
    if ok {
        Ok(())
    } else {
        Err(Error::InvalidFormat(format!(
            "ODT {field} is not an ODF length"
        )))
    }
}
