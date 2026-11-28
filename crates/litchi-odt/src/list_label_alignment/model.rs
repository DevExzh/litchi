//! Typed ODF list-level label-alignment models.

use super::{FO_S, MAX_LEVEL, MAX_VALUE, STYLE_S, TEXT_S, bad};
use litchi_core::{Result, xml::escape_xml};
use std::{fmt, hash::Hash};

/// What separates a list label from the following text.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FollowedBy {
    ListTab,
    Space,
    Nothing,
}

impl FollowedBy {
    pub(super) fn parse(value: &str) -> Result<Self> {
        match value {
            "listtab" => Ok(Self::ListTab),
            "space" => Ok(Self::Space),
            "nothing" => Ok(Self::Nothing),
            _ => Err(bad("invalid text:label-followed-by")),
        }
    }

    fn xml(self) -> &'static str {
        match self {
            Self::ListTab => "listtab",
            Self::Space => "space",
            Self::Nothing => "nothing",
        }
    }
}

/// Unit of a list-label geometry length.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub enum LengthUnit {
    Cm,
    Mm,
    In,
    Pt,
    Pc,
    Px,
}

impl LengthUnit {
    const fn suffix(self) -> &'static str {
        match self {
            Self::Cm => "cm",
            Self::Mm => "mm",
            Self::In => "in",
            Self::Pt => "pt",
            Self::Pc => "pc",
            Self::Px => "px",
        }
    }
}

/// A validated ODF length value.
#[derive(Debug, Clone, Copy, PartialOrd)]
pub struct Length {
    value: f64,
    unit: LengthUnit,
}

impl PartialEq for Length {
    fn eq(&self, other: &Self) -> bool {
        self.value.to_bits() == other.value.to_bits() && self.unit == other.unit
    }
}
impl Eq for Length {}
impl Hash for Length {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.value.to_bits().hash(state);
        self.unit.hash(state);
    }
}

impl Length {
    pub fn new(value: impl Into<String>) -> Result<Self> {
        let value = value.into();
        if value.len() > MAX_VALUE {
            return Err(bad("invalid ODF list label length"));
        }
        let (value, unit) = parse_length(&value)?;
        Ok(Self { value, unit })
    }

    pub fn value(self) -> f64 {
        self.value
    }

    pub fn unit(self) -> LengthUnit {
        self.unit
    }

    pub fn as_str(&self) -> String {
        self.to_string()
    }
}

impl fmt::Display for Length {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(formatter, "{}{}", self.value, self.unit.suffix())
    }
}

fn parse_length(value: &str) -> Result<(f64, LengthUnit)> {
    let (suffix, unit) = [
        ("cm", LengthUnit::Cm),
        ("mm", LengthUnit::Mm),
        ("in", LengthUnit::In),
        ("pt", LengthUnit::Pt),
        ("pc", LengthUnit::Pc),
        ("px", LengthUnit::Px),
    ]
    .into_iter()
    .find(|(suffix, _)| value.ends_with(suffix))
    .ok_or_else(|| bad("invalid ODF list label length"))?;
    let number = value
        .strip_suffix(suffix)
        .ok_or_else(|| bad("invalid ODF list label length"))?
        .parse::<f64>()
        .map_err(|_| bad("invalid ODF list label length"))?;
    if !number.is_finite() {
        return Err(bad("invalid ODF list label length"));
    }
    Ok((number, unit))
}

/// Label alignment properties attached to one list level.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Alignment {
    pub label_followed_by: FollowedBy,
    pub list_tab_stop_position: Option<Length>,
    pub text_indent: Option<Length>,
    pub margin_left: Option<Length>,
}

impl Alignment {
    pub fn new(label_followed_by: FollowedBy) -> Self {
        Self {
            label_followed_by,
            list_tab_stop_position: None,
            text_indent: None,
            margin_left: None,
        }
    }

    pub fn validate(&self) -> Result<()> {
        for value in [
            &self.list_tab_stop_position,
            &self.text_indent,
            &self.margin_left,
        ]
        .into_iter()
        .flatten()
        {
            if Length::new(value.as_str()).is_err() {
                return Err(bad("invalid ODF list label length"));
            }
        }
        Ok(())
    }

    pub fn to_xml_fragment(&self) -> Result<String> {
        self.validate()?;
        let mut xml = format!(
            r#"<style:list-level-label-alignment xmlns:style="{STYLE_S}" xmlns:text="{TEXT_S}" xmlns:fo="{FO_S}" text:label-followed-by="{}""#,
            self.label_followed_by.xml()
        );
        if let Some(value) = &self.list_tab_stop_position {
            xml.push_str(&format!(
                r#" text:list-tab-stop-position="{}""#,
                escape_xml(&value.as_str())
            ));
        }
        if let Some(value) = &self.text_indent {
            xml.push_str(&format!(
                r#" fo:text-indent="{}""#,
                escape_xml(&value.as_str())
            ));
        }
        if let Some(value) = &self.margin_left {
            xml.push_str(&format!(
                r#" fo:margin-left="{}""#,
                escape_xml(&value.as_str())
            ));
        }
        xml.push_str("/>");
        Ok(xml)
    }
}

/// ODF list-style family containing a list-level alignment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    List,
    Outline,
}

/// Alignment properties for one named style and level.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Style {
    pub list_style_kind: Kind,
    pub list_style_name: String,
    pub level: u16,
    pub alignment: Alignment,
}

impl Style {
    pub fn new(name: impl Into<String>, level: u16, alignment: Alignment) -> Result<Self> {
        Self::new_in(Kind::List, name, level, alignment)
    }

    pub fn new_in(
        list_style_kind: Kind,
        name: impl Into<String>,
        level: u16,
        alignment: Alignment,
    ) -> Result<Self> {
        let style = Self {
            list_style_kind,
            list_style_name: name.into(),
            level,
            alignment,
        };
        style.validate()?;
        Ok(style)
    }

    pub fn validate(&self) -> Result<()> {
        if self.list_style_name.is_empty()
            || self.list_style_name.len() > MAX_VALUE
            || self.list_style_name.chars().any(char::is_control)
        {
            return Err(bad("invalid list style name"));
        }
        if !(1..=MAX_LEVEL).contains(&self.level) {
            return Err(bad("list level outside supported range"));
        }
        self.alignment.validate()
    }
}

/// All parsed list-level alignments from one ODF XML part.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Styles {
    pub levels: Vec<Style>,
}

impl Styles {
    pub fn get(&self, name: &str, level: u16) -> Option<&Style> {
        self.get_in(Kind::List, name, level)
    }

    pub fn get_in(&self, kind: Kind, name: &str, level: u16) -> Option<&Style> {
        self.levels.iter().find(|style| {
            style.list_style_kind == kind && style.list_style_name == name && style.level == level
        })
    }
}
