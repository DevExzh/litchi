//! RTF stylesheet support.
//!
//! This module provides support for RTF stylesheets and style definitions.

use super::types::{Formatting, Paragraph};

use std::borrow::Cow;
use std::collections::HashSet;

pub(crate) const MAX_STYLES: usize = 65_536;
pub(crate) const MAX_STYLE_NAME_BYTES: usize = 65_536;

/// Style type
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum StyleType {
    /// Paragraph style
    #[default]
    Paragraph,
    /// Character style
    Character,
    /// Section style
    Section,
    /// Table style
    Table,
}

/// Inert conditional-formatting scope and banding metadata of a table style
/// definition (`\tsN`).
///
/// RTF 1.9.1 table-style definitions may declare which table regions the
/// conditional formatting targets (`\tscfirstrow`, `\tsclastrow`,
/// `\tscfirstcol`, `\tsclastcol`), odd/even banding scopes
/// (`\tscbandhorzodd`, `\tscbandhorzeven`, `\tscbandvertodd`,
/// `\tscbandverteven`), and band sizes (`\tscbandshN`, `\tscbandsvN`); the
/// `\tsrowd` marker closes the row-defaults portion of the definition.
///
/// The flags are passive metadata only: no conditional formatting is ever
/// evaluated or applied.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct TableStyleConditionalFormatting {
    /// Whether the definition carries the `\tsrowd` row-defaults marker.
    pub row_defaults_marker: bool,
    /// Conditional formatting targets the first row (`\tscfirstrow`).
    pub first_row: bool,
    /// Conditional formatting targets the last row (`\tsclastrow`).
    pub last_row: bool,
    /// Conditional formatting targets the first column (`\tscfirstcol`).
    pub first_column: bool,
    /// Conditional formatting targets the last column (`\tsclastcol`).
    pub last_column: bool,
    /// Odd horizontal banding scope (`\tscbandhorzodd`).
    pub band_horizontal_odd: bool,
    /// Even horizontal banding scope (`\tscbandhorzeven`).
    pub band_horizontal_even: bool,
    /// Odd vertical banding scope (`\tscbandvertodd`).
    pub band_vertical_odd: bool,
    /// Even vertical banding scope (`\tscbandverteven`).
    pub band_vertical_even: bool,
    /// Horizontal band size in rows (`\tscbandshN`).
    pub horizontal_band_size: Option<u16>,
    /// Vertical band size in columns (`\tscbandsvN`).
    pub vertical_band_size: Option<u16>,
}

impl TableStyleConditionalFormatting {
    /// Regions identify separate definitions of the same table style. Row
    /// defaults and band sizes are properties of a definition, not identity.
    pub(crate) fn scope(self) -> [bool; 8] {
        [
            self.first_row,
            self.last_row,
            self.first_column,
            self.last_column,
            self.band_horizontal_odd,
            self.band_horizontal_even,
            self.band_vertical_odd,
            self.band_vertical_even,
        ]
    }

    /// Whether no conditional-formatting metadata is present.
    #[inline]
    #[must_use]
    pub const fn is_empty(&self) -> bool {
        !self.row_defaults_marker
            && !self.first_row
            && !self.last_row
            && !self.first_column
            && !self.last_column
            && !self.band_horizontal_odd
            && !self.band_horizontal_even
            && !self.band_vertical_odd
            && !self.band_vertical_even
            && self.horizontal_band_size.is_none()
            && self.vertical_band_size.is_none()
    }
}

/// A stylesheet property that can be inherited independently through `\sbasedon`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum StyleProperty {
    /// Paragraph alignment.
    Alignment,
    /// Space above the paragraph.
    SpaceBefore,
    /// Space below the paragraph.
    SpaceAfter,
    /// Keep this paragraph on one page.
    KeepTogether,
    /// Keep this paragraph with its successor.
    KeepNext,
    /// Start a new page before the paragraph.
    PageBreakBefore,
    /// Widow and orphan control.
    WidowControl,
    /// Outline level.
    OutlineLevel,
    /// Font selection.
    Font,
    /// Font size.
    Size,
    /// Bold.
    Bold,
    /// Italic.
    Italic,
    /// Underline style.
    Underline,
    /// Single strikethrough.
    Strike,
    /// Double strikethrough.
    DoubleStrike,
    /// All capitals.
    Caps,
    /// Small capitals.
    SmallCaps,
    /// Hidden text.
    Hidden,
    /// Script placement.
    Baseline,
    /// Character spacing.
    Expansion,
    /// Foreground color.
    Color,
    /// Physical left indentation.
    LeftIndent,
    /// Physical right indentation.
    RightIndent,
    /// First line indentation.
    FirstLineIndent,
    /// Signed line height.
    LineSpacing,
    /// Whether the line height represents multiples.
    LineMultiple,
    /// Paragraph text direction.
    Direction,
    /// Paragraph shading.
    Shading,
    /// Paragraph borders.
    Borders,
    /// Custom tab stops.
    Tabs,
    /// Automatic spacing before the paragraph.
    AutoBefore,
    /// Automatic spacing after the paragraph.
    AutoAfter,
    /// Low ANSI font.
    AsciiFont,
    /// High ANSI font.
    HighAnsiFont,
    /// Double-byte font.
    EastAsianFont,
    /// Complex-script font.
    ComplexFont,
    /// Complex-script font size.
    ComplexSize,
    /// Kerning threshold.
    Kerning,
    /// Primary language.
    Language,
    /// East Asian language.
    EastAsianLanguage,
    /// Complex-script language.
    ComplexLanguage,
    /// Primary language retained with proofing disabled.
    ProofLanguage,
    /// East Asian language retained with proofing disabled.
    EastAsianProofLanguage,
    /// Complex-script bold.
    ComplexBold,
    /// Complex-script italic.
    ComplexItalic,
    /// Disable proofing.
    NoProof,
    /// List override index.
    ListOverride,
    /// List level.
    ListLevel,
    /// Contextual paragraph spacing.
    Contextual,
    /// Text outline.
    Outline,
    /// Text highlight.
    Highlight,
    /// Underline colour.
    UnderlineColor,
    /// Run background.
    RunFill,
    /// Text shadow.
    Shadow,
    /// Embossed text.
    Emboss,
    /// Engraved text.
    Imprint,
    /// Character direction.
    RunDirection,
}

// Keep source provenance separate from the public raw style values. An
// explicit reset such as `\b0` has the same raw value as an omitted control.
#[derive(Debug, Default, Clone)]
pub(crate) struct StyleDeclarations {
    pub(crate) mask: u64,
    /// A complete paragraph definition carries its own defaults.
    pub(crate) complete: bool,
    /// First declaration that cannot accompany a paragraph style reference.
    pub(crate) unsupported: Option<&'static str>,
    /// Character settings the paragraph editor can retain but cannot synthesize.
    pub(crate) check_runs: bool,
    pub(crate) parent: std::sync::OnceLock<Option<u16>>,
}

// A small stylesheet needs no separate heap buffer for its declarations.
pub(crate) type DeclarationTable = smallvec::SmallVec<[StyleDeclarations; 8]>;

impl StyleProperty {
    pub(crate) const fn bit(self) -> u64 {
        1 << self as u32
    }
}

/// RTF style definition
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Style<'a> {
    /// Style index/ID
    pub id: u16,
    /// Style name
    pub name: Cow<'a, str>,
    /// Style type
    pub style_type: StyleType,
    /// Based-on style ID (parent style)
    pub based_on: Option<u16>,
    /// Next style ID (style for next paragraph)
    pub next_style: Option<u16>,
    /// Linked paragraph or character style ID
    pub linked_style: Option<u16>,
    /// Character formatting
    pub formatting: Formatting,
    /// Paragraph properties (for paragraph styles)
    pub paragraph: Option<Paragraph>,
    /// Table-style conditional formatting metadata (`\tsN` styles only).
    pub table_conditional: TableStyleConditionalFormatting,
    /// Whether this is a built-in style
    pub builtin: bool,
    /// Whether this style is hidden
    pub hidden: bool,
    /// Whether character properties are additive to the surrounding formatting
    pub additive: bool,
    /// Whether applications may automatically update the style definition
    pub auto_update: bool,
    /// Whether the style is locked against modification
    pub locked: bool,
    /// Whether the style is hidden until it is used
    pub semi_hidden: bool,
    /// Whether the style should become visible after it is used
    pub unhide_when_used: bool,
    /// Whether the style appears in the quick-style gallery
    pub quick_format: bool,
    /// Style UI sorting priority
    pub priority: Option<i32>,
    /// Style revision identifier
    pub revision_id: Option<i32>,
    /// Whether this is a personal e-mail style
    pub personal: bool,
    /// Whether this is an e-mail composition style
    pub compose: bool,
    /// Whether this is an e-mail reply style
    pub reply: bool,
}

impl<'a> Style<'a> {
    fn new(
        id: u16,
        name: Cow<'a, str>,
        style_type: StyleType,
        paragraph: Option<Paragraph>,
    ) -> Self {
        Self {
            id,
            name,
            style_type,
            based_on: None,
            next_style: None,
            linked_style: None,
            formatting: Formatting::default(),
            paragraph,
            table_conditional: TableStyleConditionalFormatting::default(),
            builtin: false,
            hidden: false,
            additive: false,
            auto_update: false,
            locked: false,
            semi_hidden: false,
            unhide_when_used: false,
            quick_format: false,
            priority: None,
            revision_id: None,
            personal: false,
            compose: false,
            reply: false,
        }
    }

    /// Create a new paragraph style
    #[inline]
    #[must_use]
    pub fn paragraph(id: u16, name: Cow<'a, str>) -> Self {
        Self::new(id, name, StyleType::Paragraph, Some(Paragraph::default()))
    }

    /// Create a new character style
    #[inline]
    #[must_use]
    pub fn character(id: u16, name: Cow<'a, str>) -> Self {
        Self::new(id, name, StyleType::Character, None)
    }

    /// Create a new section style.
    #[inline]
    #[must_use]
    pub fn section(id: u16, name: Cow<'a, str>) -> Self {
        Self::new(id, name, StyleType::Section, None)
    }

    /// Create a new table style.
    #[inline]
    #[must_use]
    pub fn table(id: u16, name: Cow<'a, str>) -> Self {
        Self::new(id, name, StyleType::Table, None)
    }

    /// Check if this is a paragraph style
    #[inline]
    #[must_use]
    pub fn is_paragraph_style(&self) -> bool {
        self.style_type == StyleType::Paragraph
    }

    /// Check if this is a character style
    #[inline]
    #[must_use]
    pub fn is_character_style(&self) -> bool {
        self.style_type == StyleType::Character
    }
}

/// Stylesheet containing all style definitions
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct StyleSheet<'a> {
    /// Style definitions
    styles: Vec<Style<'a>>,
}

impl<'a> StyleSheet<'a> {
    /// Create a new stylesheet
    #[inline]
    #[must_use]
    pub fn new() -> Self {
        Self { styles: Vec::new() }
    }

    /// Add a style to the stylesheet
    #[inline]
    pub fn add(&mut self, style: Style<'a>) {
        self.styles.push(style);
    }

    /// Get a style by ID
    #[must_use]
    pub fn get(&self, id: u16) -> Option<&Style<'a>> {
        self.styles.iter().find(|s| s.id == id)
    }

    /// Get a style by type and ID.
    ///
    /// For a table style with conditional definitions, prefer its unscoped
    /// base definition. If only conditional definitions exist, return the
    /// first one. All definitions remain available through [`Self::styles`].
    #[must_use]
    pub fn get_typed(&self, style_type: StyleType, id: u16) -> Option<&Style<'a>> {
        let mut matching = self
            .styles
            .iter()
            .filter(|style| style.style_type == style_type && style.id == id);
        let first = matching.next()?;
        if style_type == StyleType::Table && first.table_conditional.scope() != [false; 8] {
            matching
                .find(|style| style.table_conditional.scope() == [false; 8])
                .or(Some(first))
        } else {
            Some(first)
        }
    }

    /// Get a style by name
    #[must_use]
    pub fn get_by_name(&self, name: &str) -> Option<&Style<'a>> {
        self.styles.iter().find(|s| s.name.as_ref() == name)
    }

    /// Get all styles
    #[inline]
    #[must_use]
    pub fn styles(&self) -> &[Style<'a>] {
        &self.styles
    }

    /// Get all paragraph styles
    #[must_use]
    pub fn paragraph_styles(&self) -> Vec<&Style<'a>> {
        self.styles
            .iter()
            .filter(|s| s.is_paragraph_style())
            .collect()
    }

    /// Get all character styles
    #[must_use]
    pub fn character_styles(&self) -> Vec<&Style<'a>> {
        self.styles
            .iter()
            .filter(|s| s.is_character_style())
            .collect()
    }

    /// Return the based-on chain from the root ancestor to the selected style.
    ///
    /// Raw definitions remain unchanged so explicit resets survive writing.
    ///
    /// # Errors
    /// Returns an error when the input is malformed or a configured limit is exceeded.
    pub fn inheritance_chain(
        &self,
        style_type: StyleType,
        id: u16,
    ) -> crate::Result<Vec<&Style<'a>>> {
        let mut chain = Vec::new();
        let mut seen = HashSet::new();
        let mut current = self.get_typed(style_type, id);
        while let Some(style) = current {
            if !seen.insert((style.style_type, style.id)) {
                return Err(crate::Error::MalformedDocument(
                    "RTF stylesheet contains a based-on cycle".to_string(),
                ));
            }
            chain.push(style);
            current = style
                .based_on
                .and_then(|parent| self.get_typed(style.style_type, parent));
        }
        chain.reverse();
        Ok(chain)
    }

    pub(crate) fn validate(&self) -> crate::Result<()> {
        crate::error::Ceiling::new("RTF styles", MAX_STYLES).check(self.styles.len())?;

        let mut ids = HashSet::with_capacity(self.styles.len());
        for style in &self.styles {
            // RTF 1.9.1, Table Styles Example (p. 110): a table style may
            // contain multiple entries, one for each conditional region.
            let scope = if style.style_type == StyleType::Table {
                style.table_conditional.scope()
            } else {
                [false; 8]
            };
            if !ids.insert((style.style_type, style.id, scope)) {
                return Err(crate::Error::MalformedDocument(
                    "RTF stylesheet contains a duplicate typed style ID".to_string(),
                ));
            }
            crate::error::Ceiling::new("RTF style name", MAX_STYLE_NAME_BYTES)
                .check(style.name.len())?;
            if style.name.is_empty() || style.name.contains(';') {
                return Err(crate::Error::MalformedDocument(
                    "RTF style name is empty or contains a semicolon".to_string(),
                ));
            }
            if style
                .priority
                .is_some_and(|value| !(0..=99).contains(&value))
            {
                return Err(crate::Error::MalformedDocument(
                    "RTF style priority must be in 0..=99".to_string(),
                ));
            }
            if style.revision_id.is_some_and(|value| value < 0) {
                return Err(crate::Error::MalformedDocument(
                    "RTF style revision ID cannot be negative".to_string(),
                ));
            }
            self.inheritance_chain(style.style_type, style.id)?;
        }
        Ok(())
    }
}
