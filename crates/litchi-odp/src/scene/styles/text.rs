//! Character and paragraph formatting on presentation text.

use litchi_core::{Error, Result};
use litchi_odf_common::value::{
    Length, LengthOrPercent, LengthUnit, RGBColor, TextAlign, parse_color,
};
use std::sync::Arc;

litchi_odf_common::odf_keyword_enum! {
    /// The line-through types of a presentation's text.
    pub enum Strike("strikethrough") {
        None => "none",
        Single => "single",
        Double => "double",
    }
}

litchi_odf_common::odf_keyword_enum! {
    /// ODF paragraph and character attributes of a presentation text style.
    pub enum TextAttribute("text style attribute") {
        WritingMode => "style:writing-mode",
        LineHeight => "fo:line-height",
        Before => "fo:margin-top",
        After => "fo:margin-bottom",
        Left => "fo:margin-left",
        Right => "fo:margin-right",
        Indent => "fo:text-indent",
        Highlight => "fo:background-color",
        Transform => "fo:text-transform",
        Variant => "fo:font-variant",
        Position => "style:text-position",
        Spacing => "fo:letter-spacing",
        Kerning => "style:letter-kerning",
        Language => "fo:language",
        Country => "fo:country",
        Script => "fo:script",
        LanguageTag => "style:rfc-language-tag",
        Asian => "style:font-family-asian",
        AsianName => "style:font-name-asian",
        Complex => "style:font-family-complex",
        ComplexName => "style:font-name-complex",
        AsianWeight => "style:font-weight-asian",
        ComplexWeight => "style:font-weight-complex",
        AsianStyle => "style:font-style-asian",
        ComplexStyle => "style:font-style-complex",
        AsianSize => "style:font-size-asian",
        ComplexSize => "style:font-size-complex",
        UnderlineType => "style:text-underline-type",
    }
}

impl TextAttribute {
    /// Whether the attribute belongs on paragraph properties.
    #[must_use]
    pub fn paragraph(self) -> bool {
        matches!(
            self,
            Self::WritingMode
                | Self::LineHeight
                | Self::Before
                | Self::After
                | Self::Left
                | Self::Right
                | Self::Indent
        )
    }

    pub(super) fn qualified(self, style: &str, fo: &str) -> String {
        let (ns, name) = self
            .as_str()
            .split_once(':')
            .expect("qualified ODF attribute");
        let prefix = if ns == "fo" { fo } else { style };
        format!("{prefix}:{name}")
    }

    // Multiple ODF attributes can jointly determine a single character property.
    fn property(self) -> Self {
        use TextAttribute::*;
        match self {
            AsianName => Asian,
            ComplexName => Complex,
            LanguageTag | Country | Script => Language,
            Variant => Transform,
            _ => self,
        }
    }

    fn overridden_reference(self) -> Option<Self> {
        match self {
            Self::Asian => Some(Self::AsianName),
            Self::Complex => Some(Self::ComplexName),
            Self::Language => Some(Self::LanguageTag),
            // Impress maps both attributes to one setting. A competing
            // reset can win on import regardless of XML attribute order.
            Self::Transform => Some(Self::Variant),
            Self::Variant => Some(Self::Transform),
            _ => None,
        }
    }

    /// Whether this spelling can be authored through [`TextPropertyUpdate::attributes`].
    #[must_use]
    pub fn accepts(self, value: &str) -> bool {
        use TextAttribute::*;
        use litchi_odf_common::value::{self, Percent};
        match self {
            WritingMode => matches!(value, "lr-tb" | "rl-tb"),
            LineHeight => match value.parse::<value::LineHeight>() {
                Ok(value::LineHeight::Normal) => true,
                Ok(value::LineHeight::Length(n)) => n.value() > 0.,
                Ok(value::LineHeight::Percent(n)) => n.value() > 0.,
                _ => false,
            },
            Before | After => value::parse_length(value).is_ok_and(|n| n.value() >= 0.),
            Left | Right | Indent | Spacing => value::parse_length(value).is_ok(),
            Highlight => parse_color(value).is_ok(),
            Transform => matches!(value, "uppercase" | "none"),
            Variant => matches!(value, "small-caps" | "normal"),
            Position => {
                matches!(value, "super 58%" | "sub 58%" | "0% 100%")
                    || value
                        .parse::<Percent>()
                        .is_ok_and(|offset| offset.value().abs() <= 100.)
            },
            Kerning => matches!(value, "true" | "false"),
            Language => {
                (2..=3).contains(&value.len()) && value.bytes().all(|b| b.is_ascii_alphabetic())
            },
            Script => value.len() == 4 && value.bytes().all(|b| b.is_ascii_alphabetic()),
            Country => {
                value == "none"
                    || value.len() == 2 && value.bytes().all(|b| b.is_ascii_alphabetic())
            },
            Asian | Complex => valid_font(value),
            UnderlineType | AsianName | ComplexName | LanguageTag | AsianWeight | ComplexWeight
            | AsianStyle | ComplexStyle | AsianSize | ComplexSize => false,
        }
    }
}

fn valid_font(font: &str) -> bool {
    !font.is_empty()
        && font.len() <= 256
        && !font
            .chars()
            .any(|c| c.is_control() || matches!(c, '\'' | '"'))
}

/// Character properties an automatic style sets locally
/// (`style:text-properties`), as written.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
///
/// Values are shared (`Arc<str>`), so resolving a style chain
/// ([`super::AutomaticStyles::resolve`]) copies no text.
pub struct TextProperties {
    pub(super) attributes: Vec<(TextAttribute, Arc<str>)>,
    pub(crate) font_weight: Option<Arc<str>>,
    pub(crate) font_style: Option<Arc<str>>,
    pub(crate) underline: Option<Arc<str>>,
    pub(super) strike: Option<Strike>,
    // Only resolved paragraphs carry alignment here. It is not a text attribute.
    pub(super) align: Option<TextAlign>,
    pub(crate) font_size: Option<Arc<str>>,
    pub(crate) color: Option<Arc<str>>,
    pub(crate) font_name: Option<Arc<str>>,
    pub(crate) font_family: Option<Arc<str>>,
}

impl TextProperties {
    /// A character or paragraph attribute in its original ODF spelling.
    #[must_use]
    pub fn attribute(&self, key: TextAttribute) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(k, _)| *k == key)
            .map(|(_, v)| v.as_ref())
    }

    // The same single attribute is safe. A language, script, country or
    // tag can mask another part of the inherited language even when equal.
    pub(super) fn conflicts(&self, key: TextAttribute, value: &str) -> bool {
        self.attributes.iter().any(|(other, inner)| {
            other.property() == key.property()
                && (key.property() == TextAttribute::Language
                    || *other != key
                    || inner.as_ref() != value)
        })
    }

    /// Whether this style sets the attribute or a reference that takes precedence.
    #[must_use]
    pub fn specifies(&self, key: TextAttribute) -> bool {
        self.attribute(key).is_some()
            || key == TextAttribute::Language && self.attribute(TextAttribute::Script).is_some()
            || key
                .overridden_reference()
                .and_then(|k| self.attribute(k))
                .is_some()
    }

    /// Whether the weight is bold (`fo:font-weight` `bold` or 600 and up).
    #[must_use]
    pub fn bold(&self) -> Option<bool> {
        self.font_weight.as_deref().map(|weight| match weight {
            "bold" => true,
            "normal" => false,
            numeric => numeric.parse::<u16>().is_ok_and(|weight| weight >= 600),
        })
    }

    /// Whether the posture is italic or oblique (`fo:font-style`).
    #[must_use]
    pub fn italic(&self) -> Option<bool> {
        self.font_style
            .as_deref()
            .map(|style| matches!(style, "italic" | "oblique"))
    }

    /// Whether text is underlined (`style:text-underline-style` other than
    /// `none`).
    #[must_use]
    pub fn underline(&self) -> Option<bool> {
        self.underline.as_deref().map(|style| style != "none")
    }

    /// The strikethrough type.
    #[must_use]
    pub fn strike(&self) -> Option<Strike> {
        self.strike
    }

    /// The alignment of a resolved paragraph.
    #[must_use]
    pub fn align(&self) -> Option<TextAlign> {
        self.align
    }

    /// `fo:font-size`: a length (`18pt`) or a percentage; `None` when
    /// absent or malformed.
    #[must_use]
    pub fn size(&self) -> Option<LengthOrPercent> {
        self.font_size.as_deref().and_then(|size| size.parse().ok())
    }

    /// `fo:color`; `None` when absent or not `#rrggbb`.
    #[must_use]
    pub fn color(&self) -> Option<RGBColor> {
        self.color
            .as_deref()
            .and_then(|color| parse_color(color).ok())
    }

    /// The font: `fo:font-family` without its quotes, else the
    /// `style:font-name` font-face reference.
    #[must_use]
    pub fn font(&self) -> Option<&str> {
        self.font_family
            .as_deref()
            .map(|family| family.trim_matches(|character| character == '\'' || character == '"'))
            .or(self.font_name.as_deref())
    }

    /// Fill each property this style leaves unset from `parent`, the style
    /// it inherits from. The font is one property: a `style:font-name` or a
    /// `fo:font-family` here hides both of the parent's.
    pub fn inherit(&mut self, parent: &Self) {
        let fill = |field: &mut Option<Arc<str>>, value: &Option<Arc<str>>| {
            if field.is_none() {
                field.clone_from(value);
            }
        };
        // The family and face (or language and RFC tag) on a single
        // style coexist. Only attributes on the child mask the parent.
        let local = self.attributes.len();
        for (key, value) in &parent.attributes {
            use TextAttribute::*;
            if !self.attributes[..local].iter().any(|&(child, _)| {
                child == *key
                    || child.overridden_reference() == Some(*key)
                    || key.overridden_reference() == Some(child)
                    || matches!(
                        (child, *key),
                        (Language | LanguageTag, Script) | (Script | Country, LanguageTag)
                    )
            }) {
                self.attributes.push((*key, Arc::clone(value)));
            }
        }
        fill(&mut self.font_weight, &parent.font_weight);
        fill(&mut self.font_style, &parent.font_style);
        fill(&mut self.underline, &parent.underline);
        self.strike = self.strike.or(parent.strike);
        self.align = self.align.or(parent.align);
        fill(&mut self.font_size, &parent.font_size);
        fill(&mut self.color, &parent.color);
        if self.font_name.is_none() && self.font_family.is_none() {
            self.font_name.clone_from(&parent.font_name);
            self.font_family.clone_from(&parent.font_family);
        }
    }

    /// Whether every script affected by the edit agrees, including any
    /// font-face reference that would override a family in Impress.
    #[must_use]
    pub fn scripts_agree(&self, edit: &TextPropertyUpdate) -> bool {
        self.check_scripts(edit, true)
    }

    /// Whether a run sets any conflicting script attribute of its own.
    #[must_use]
    pub fn overrides_scripts(&self, edit: &TextPropertyUpdate) -> bool {
        !self.check_scripts(edit, true)
    }

    fn check_scripts(&self, edit: &TextPropertyUpdate, inherit_missing: bool) -> bool {
        use TextAttribute::*;
        let face = |family: Option<&str>, name: Option<&str>, want: &str| {
            (inherit_missing || family.is_some() || name.is_some())
                && family.is_none_or(|s| s.trim_matches(['\'', '"']) == want)
                && name.is_none_or(|s| s == want)
        };
        let pair = |keys: [TextAttribute; 2], want: &str| {
            keys.into_iter()
                .all(|k| self.attribute(k).map_or(inherit_missing, |s| s == want))
        };
        edit.font
            .as_deref()
            .is_none_or(|want| face(self.font_family.as_deref(), self.font_name.as_deref(), want))
            && edit.attributes.iter().all(|(key, value)| match key {
                Asian | Complex => face(
                    self.attribute(*key),
                    key.overridden_reference().and_then(|k| self.attribute(k)),
                    value,
                ),
                _ => true,
            })
            && edit.bold.is_none_or(|b| {
                pair(
                    [AsianWeight, ComplexWeight],
                    if b { "bold" } else { "normal" },
                )
            })
            && edit.underline.is_none_or(|on| {
                self.attribute(UnderlineType)
                    .is_none_or(|kind| on == (kind != "none"))
            })
            && edit.italic.is_none_or(|b| {
                pair(
                    [AsianStyle, ComplexStyle],
                    if b { "italic" } else { "normal" },
                )
            })
            && edit.size.is_none_or(|size| {
                [AsianSize, ComplexSize].into_iter().all(|k| {
                    // An absent script size has no competing value once
                    // the parent chain has been resolved.
                    self.attribute(k).is_none_or(|s| {
                        s.parse::<LengthOrPercent>().ok() == Some(LengthOrPercent::Length(size))
                    })
                })
            })
    }

    /// Whether every property `edit` sets already has that value here.
    pub(crate) fn satisfies(&self, edit: &TextPropertyUpdate) -> bool {
        // Unlike a resolved run, this local style can still inherit conflicting script values.
        (edit.size.is_none()
            || [TextAttribute::AsianSize, TextAttribute::ComplexSize]
                .iter()
                .all(|k| self.attribute(*k).is_some()))
            && self.check_scripts(edit, false)
            && edit.attributes.iter().all(|(key, value)| {
                if matches!(key, TextAttribute::Asian | TextAttribute::Complex) {
                    return true;
                }
                self.attribute(*key) == Some(value.as_str())
                    && (*key != TextAttribute::Language
                        || self.attribute(TextAttribute::Script).is_none()
                        || edit
                            .attributes
                            .iter()
                            .any(|(k, _)| *k == TextAttribute::Script))
                    && key
                        .overridden_reference()
                        .and_then(|k| self.attribute(k))
                        .is_none()
            })
            && edit.strike.is_none_or(|v| self.strike == Some(v))
            && edit.bold.is_none_or(|bold| self.bold() == Some(bold))
            && edit
                .italic
                .is_none_or(|italic| self.italic() == Some(italic))
            && edit
                .underline
                .is_none_or(|underline| self.underline() == Some(underline))
            && edit
                .size
                .is_none_or(|size| self.size() == Some(LengthOrPercent::Length(size)))
            && edit.color.is_none_or(|color| self.color() == Some(color))
    }
}

/// Character properties to set on a run or paragraph. Each field left
/// `None` keeps what the node's style had.
#[derive(Debug, Clone, Default, PartialEq)]
#[non_exhaustive]
pub struct TextPropertyUpdate {
    /// Bold (`fo:font-weight`, with its Asian and complex twins).
    pub bold: Option<bool>,
    /// Italic (`fo:font-style`, with its twins).
    pub italic: Option<bool>,
    /// Single underline, or none.
    pub underline: Option<bool>,
    /// The strikethrough type.
    pub strike: Option<Strike>,
    /// Paragraph alignment, for paragraph targets.
    pub align: Option<TextAlign>,
    /// The font size, a positive point length up to `4000pt`.
    pub size: Option<Length>,
    /// The colour.
    pub color: Option<RGBColor>,
    /// The font family name.
    pub font: Option<String>,
    /// Additional ODF attributes. Paragraph attributes require a paragraph target.
    /// Use the dedicated `align`, `strike` and `font` fields for those properties.
    /// Font-face references and language tags
    /// are read-only here, use the family or language and country instead.
    pub attributes: Vec<(TextAttribute, String)>,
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
        for (key, value) in &later.attributes {
            self.attributes.retain(|(k, _)| k != key);
            self.attributes.push((*key, value.clone()));
        }
        self.strike = later.strike.or(self.strike);
        self.align = later.align.or(self.align);
        if later.bold.is_some() {
            self.bold = later.bold;
        }
        if later.italic.is_some() {
            self.italic = later.italic;
        }
        if later.underline.is_some() {
            self.underline = later.underline;
        }
        if later.size.is_some() {
            self.size = later.size;
        }
        if later.color.is_some() {
            self.color = later.color;
        }
        if later.font.is_some() {
            self.font.clone_from(&later.font);
        }
    }

    pub(crate) fn validate(&self) -> Result<()> {
        if let Some(size) = self.size {
            let valid = size.unit() == LengthUnit::Point
                && size.value().is_finite()
                && size.value() > 0.0
                && size.value() <= 4000.0;
            if !valid {
                return Err(Error::InvalidFormat(format!(
                    "ODP font sizes are positive point lengths such as `18pt`, not `{size}`"
                )));
            }
        }
        if self.font.as_deref().is_some_and(|font| !valid_font(font)) {
            return Err(Error::InvalidFormat(
                "ODP font names hold 1 to 256 bytes without quotes or control characters"
                    .to_string(),
            ));
        }
        for (i, (key, value)) in self.attributes.iter().enumerate() {
            if !key.accepts(value) || self.attributes[..i].iter().any(|(k, _)| k == key) {
                return Err(Error::InvalidFormat(format!(
                    "invalid or duplicate ODP property {key}"
                )));
            }
        }
        Ok(())
    }

    /// Changes grouped by property element. A missing value removes the attribute.
    pub(in crate::scene) fn changes(&self, style: &str, fo: &str) -> StyleChanges {
        use TextAttribute::*;
        use litchi_odf_common::drawing::style::set_script_property;
        let mut out = Vec::new();
        if let Some(bold) = self.bold {
            let value = if bold { "bold" } else { "normal" };
            set_script_property(&mut out, style, fo, "font-weight", value);
        }
        if let Some(italic) = self.italic {
            let value = if italic { "italic" } else { "normal" };
            set_script_property(&mut out, style, fo, "font-style", value);
        }
        let mut set = |key: &str, value| super::push_property(&mut out, style, key, Some(value));
        if let Some(strike) = self.strike {
            set(
                "text-line-through-style",
                if strike == Strike::None {
                    "none"
                } else {
                    "solid"
                },
            );
            set("text-line-through-type", strike.as_str());
        }
        if let Some(underline) = self.underline {
            // PowerPoint keeps a separate type and honours an explicit
            // "none" even when the underline style is solid.
            set(
                "text-underline-type",
                if underline { "single" } else { "none" },
            );
            set(
                "text-underline-style",
                if underline { "solid" } else { "none" },
            );
            if underline {
                set("text-underline-width", "auto");
                set("text-underline-color", "font-color");
            }
        }
        if let Some(size) = self.size {
            set_script_property(&mut out, style, fo, "font-size", &size.to_string());
        }
        if let Some(color) = self.color {
            out.push((format!("{fo}:color"), Some(color.to_hex_string())));
        }
        if let Some(font) = &self.font {
            let quoted = if font.contains(' ') {
                format!("'{font}'")
            } else {
                font.clone()
            };
            out.push((format!("{fo}:font-family"), Some(quoted)));
            // A font-face reference would win over the family.
            super::push_property(&mut out, style, "font-name", None);
        }
        let mut paragraph = Vec::new();
        if let Some(align) = self.align {
            super::push_property(&mut paragraph, fo, "text-align", Some(align.as_str()));
        }
        for (key, value) in &self.attributes {
            let changes = if key.paragraph() {
                &mut paragraph
            } else {
                &mut out
            };
            let value = match key {
                Asian | Complex if value.contains(' ') => format!("'{value}'"),
                _ => value.clone(),
            };
            changes.push((key.qualified(style, fo), Some(value)));
            match key {
                Language if !self.attributes.iter().any(|(k, _)| *k == Script) => {
                    changes.push((Script.qualified(style, fo), None));
                },
                Indent => super::push_property(changes, style, "auto-text-indent", Some("false")),
                WritingMode => {
                    super::push_property(changes, style, "writing-mode-automatic", Some("false"))
                },
                LineHeight => {
                    super::push_property(changes, style, "line-height-at-least", None);
                    super::push_property(changes, style, "line-spacing", None);
                },
                _ => {},
            }
            if let Some(remove) = key.overridden_reference() {
                changes.push((remove.qualified(style, fo), None));
            }
        }
        StyleChanges {
            paragraph,
            properties: out,
        }
    }
}

pub(in crate::scene) struct StyleChanges {
    pub paragraph: Vec<(String, Option<String>)>,
    pub properties: Vec<(String, Option<String>)>,
}
