//! Character format patches and their source byte boundaries.

use super::{
    CharacterBaseline, CharacterExpansion, Error, NonZeroU16, Package, UnderlineStyle,
    effective_baseline,
};

/// Script placement in an ordinary body run (RTF 1.9.1, Character Formatting Properties).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Script {
    /// Normal text (\nosupersub).
    Normal,
    /// Superscript (\super).
    Super,
    /// Subscript (\sub).
    Sub,
    /// Clear superscript without disturbing subscript.
    ClearSuper,
    /// Clear subscript without disturbing superscript.
    ClearSub,
}

impl Script {
    /// Apply this request to the current script placement.
    #[must_use]
    pub fn resolve(self, current: Self) -> Self {
        match (self, current) {
            (Self::ClearSuper, Self::Super | Self::ClearSub)
            | (Self::ClearSub, Self::Sub | Self::ClearSuper) => Self::Normal,
            (Self::ClearSuper | Self::ClearSub, _) => current,
            _ => self,
        }
    }

    /// The script flag of a baseline. Numeric offsets are independent of script flags.
    #[must_use]
    pub const fn from_baseline(baseline: CharacterBaseline) -> Self {
        match baseline {
            CharacterBaseline::Superscript => Self::Super,
            CharacterBaseline::Subscript => Self::Sub,
            _ => Self::Normal,
        }
    }

    pub(super) const fn baseline(self) -> CharacterBaseline {
        match self {
            Self::Normal | Self::ClearSuper | Self::ClearSub => CharacterBaseline::Normal,
            Self::Super => CharacterBaseline::Superscript,
            Self::Sub => CharacterBaseline::Subscript,
        }
    }
}

// Presence is independent of the value, so an explicit false clears a flag.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
struct RunFlags {
    present: u16,
    values: u16,
}

enum Flag {
    Bold,
    Italic,
    Strike,
    DoubleStrike,
    Hidden,
    AllCaps,
    SmallCaps,
    Outline,
    Shadow,
    Emboss,
    Imprint,
    NoProof,
    Rtl,
    AssociatedBold,
    AssociatedItalic,
}

impl RunFlags {
    const fn set(&mut self, flag: Flag, value: bool) {
        let bit = 1 << flag as u8;
        self.present |= bit;
        if value {
            self.values |= bit;
        } else {
            self.values &= !bit;
        }
    }

    const fn get(self, flag: Flag) -> Option<bool> {
        let bit = 1 << flag as u8;
        if self.present & bit == 0 {
            None
        } else {
            Some(self.values & bit != 0)
        }
    }

    fn only(self, mask: u16) -> Self {
        Self {
            present: self.present & mask,
            values: self.values & mask,
        }
    }
}

// Store one-based table slots so an omitted reference takes no extra space.
pub(super) fn slot(index: u16) -> Option<NonZeroU16> {
    index.checked_add(1).and_then(NonZeroU16::new)
}

/// An omission-preserving character-format delta for one ordinary body run.
///
/// Every `None` facet keeps the value already stored by the selected run. The
/// patch is deliberately limited to the local character properties that the
/// unified operations API can address without rewriting the run's text,
/// paragraph properties, resources, or retained source syntax.
///
/// A patch is resolved against the immutable native paragraph/run axis and
/// published as one atomic source transaction. The native closure preserves
/// omitted facets, unrelated run and paragraph properties, and retained
/// metadata, including inline line breaks and neighboring destinations.
///
/// ```rust,no_run
/// use litchi_core::Position;
/// use litchi_rtf::edit::{RunFormatPatch, RunFormatUpdate};
/// use litchi_rtf::Package;
///
/// # fn main() -> Result<(), Box<dyn std::error::Error>> {
/// let package = Package::parse(r#"{\rtf1\ansi First\par Second}"#)?;
/// let patch = RunFormatPatch::new().with_bold(true).with_italic(true);
/// let mut edit = package.edit();
/// edit.patch_body_run_formats(&[RunFormatUpdate::new(
///     Position::new(0),
///     Position::new(0),
///     patch,
/// )])?;
/// let commit = edit.commit()?;
/// assert!(commit.diagnostics().changed());
/// # Ok(())
/// # }
/// ```
///
/// ```compile_fail
/// use litchi_rtf::edit::{RunFormatPatch, RunFormatUpdate};
///
/// let _ = RunFormatUpdate::new(0, 0, RunFormatPatch::new());
/// ```
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct RunFormatPatch {
    flags: RunFlags,
    pub(super) style: Option<NonZeroU16>,
    pub(super) scripts: super::scripts::Scripts,
    pub(super) font: Option<NonZeroU16>,
    pub(super) color: Option<NonZeroU16>,
    pub(super) highlight: Option<NonZeroU16>,
    pub(super) underline_color: Option<NonZeroU16>,
    pub(super) fill: Option<NonZeroU16>,
    pub(super) underline: Option<UnderlineStyle>,
    pub(super) size: Option<NonZeroU16>,
    pub(super) script: Option<Script>,
    pub(super) expansion: Option<CharacterExpansion>,
}

const _: () = assert!(size_of::<RunFormatPatch>() <= 56);

impl RunFormatPatch {
    /// Resolve this patch's primary font name against its source package.
    #[must_use]
    pub fn font_name(self, source: &Package) -> Option<&str> {
        Some(source.fonts().resolve(self.font?.get() - 1)?.name())
    }

    /// Resolve this patch's foreground, including implicit automatic color
    /// when the source has no palette.
    #[must_use]
    pub fn foreground(self, source: &Package) -> Option<crate::color::Value> {
        let index = self.color?.get() - 1;
        let palette = source.colors();
        if index == 0 && palette.is_empty() {
            Some(crate::color::Value::Automatic)
        } else {
            palette.resolve(index)
        }
    }

    /// Resolve this patch's explicit highlight against its source package.
    #[must_use]
    pub fn highlight(self, source: &Package) -> Option<crate::color::Value> {
        source.colors().resolve(self.highlight?.get() - 1)
    }

    /// Resolve the underline color requested by this patch.
    pub fn underline_paint(self, source: &Package) -> Option<crate::color::Value> {
        source.colors().resolve(self.underline_color?.get() - 1)
    }

    /// Resolve the character shading background requested by this patch.
    pub fn fill(self, source: &Package) -> Option<crate::color::Value> {
        source.colors().resolve(self.fill?.get() - 1)
    }

    /// Select an existing, unambiguous primary font name in the package being edited.
    /// Returns `None` for a missing or ambiguous name or a slot above 65534.
    #[must_use]
    pub fn with_font(mut self, source: &Package, name: &str) -> Option<Self> {
        let fonts = source.model().font_table();
        let mut matches = fonts.fonts().iter().enumerate().filter(|(i, font)| {
            font.name == name && u16::try_from(*i).is_ok_and(|id| fonts.is_defined(id))
        });
        self.font = Some(slot(u16::try_from(matches.next()?.0).ok()?)?);
        matches.next().is_none().then_some(self)
    }

    /// Select a foreground color from the package being edited.
    /// Returns `None` if no matching palette slot below 65535 exists.
    #[must_use]
    pub fn with_foreground(mut self, source: &Package, color: crate::color::Value) -> Option<Self> {
        self.color = Some(Self::color_slot(source, color)?);
        Some(self)
    }

    /// Select a highlight color from the package being edited.
    /// Returns `None` if no matching palette slot below 65535 exists.
    #[must_use]
    pub fn with_highlight(mut self, source: &Package, color: crate::color::Value) -> Option<Self> {
        self.highlight = Some(Self::color_slot(source, color)?);
        Some(self)
    }

    pub(super) fn color_slot(source: &Package, color: crate::color::Value) -> Option<NonZeroU16> {
        let index = source.colors().iter().position(|v| v == color)?;
        slot(u16::try_from(index).ok()?)
    }

    /// Creates an empty patch whose omitted facets preserve the source run.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            scripts: super::scripts::Scripts::EMPTY,
            flags: RunFlags {
                present: 0,
                values: 0,
            },
            style: None,
            font: None,
            color: None,
            highlight: None,
            underline_color: None,
            fill: None,
            underline: None,
            size: None,
            script: None,
            expansion: None,
        }
    }

    /// Set the shadow flag.
    #[must_use]
    pub const fn with_shadow(mut self, value: bool) -> Self {
        self.flags.set(Flag::Shadow, value);
        self
    }

    /// The requested shadow flag.
    pub const fn shadow(self) -> Option<bool> {
        self.flags.get(Flag::Shadow)
    }

    /// Set the emboss flag.
    #[must_use]
    pub const fn with_emboss(mut self, value: bool) -> Self {
        self.flags.set(Flag::Emboss, value);
        self
    }

    /// The requested emboss flag.
    pub const fn emboss(self) -> Option<bool> {
        self.flags.get(Flag::Emboss)
    }

    /// Set the imprint flag.
    #[must_use]
    pub const fn with_imprint(mut self, value: bool) -> Self {
        self.flags.set(Flag::Imprint, value);
        self
    }

    /// The requested imprint flag.
    pub const fn imprint(self) -> Option<bool> {
        self.flags.get(Flag::Imprint)
    }

    /// Set the no proof flag.
    #[must_use]
    pub const fn with_no_proof(mut self, value: bool) -> Self {
        self.flags.set(Flag::NoProof, value);
        self
    }

    /// The requested no proof flag.
    pub const fn no_proof(self) -> Option<bool> {
        self.flags.get(Flag::NoProof)
    }

    /// Set the rtl flag.
    #[must_use]
    pub const fn with_rtl(mut self, value: bool) -> Self {
        self.flags.set(Flag::Rtl, value);
        self
    }

    /// The requested rtl flag.
    pub const fn rtl(self) -> Option<bool> {
        self.flags.get(Flag::Rtl)
    }

    /// Sets the bold facet.
    #[must_use]
    pub const fn with_bold(mut self, value: bool) -> Self {
        self.flags.set(Flag::Bold, value);
        self
    }

    /// Sets the italic facet.
    #[must_use]
    pub const fn with_italic(mut self, value: bool) -> Self {
        self.flags.set(Flag::Italic, value);
        self
    }

    /// Sets the exact underline style.
    #[must_use]
    pub const fn with_underline(mut self, value: UnderlineStyle) -> Self {
        self.underline = Some(value);
        self
    }

    /// Sets the font size in half-points.
    #[must_use]
    pub const fn with_size(mut self, value: NonZeroU16) -> Self {
        self.size = Some(value);
        self
    }

    /// Sets the single-strike facet.
    #[must_use]
    pub const fn with_strike(mut self, value: bool) -> Self {
        self.flags.set(Flag::Strike, value);
        self
    }

    /// Sets the double-strike facet.
    #[must_use]
    pub const fn with_double_strike(mut self, value: bool) -> Self {
        self.flags.set(Flag::DoubleStrike, value);
        self
    }

    /// Sets the hidden-text facet.
    #[must_use]
    pub const fn with_hidden(mut self, value: bool) -> Self {
        self.flags.set(Flag::Hidden, value);
        self
    }

    /// Sets the all-capitals facet.
    #[must_use]
    pub const fn with_all_caps(mut self, value: bool) -> Self {
        self.flags.set(Flag::AllCaps, value);
        self
    }

    /// Sets the small-capitals facet.
    #[must_use]
    pub const fn with_small_caps(mut self, value: bool) -> Self {
        self.flags.set(Flag::SmallCaps, value);
        self
    }

    /// Sets the outline facet.
    #[must_use]
    pub const fn with_outline(mut self, value: bool) -> Self {
        self.flags.set(Flag::Outline, value);
        self
    }

    /// Set the run's superscript or subscript placement, or return to normal.
    #[must_use]
    pub const fn with_script(mut self, value: Script) -> Self {
        self.script = Some(value);
        self
    }

    // Direct controls supplied with a style win regardless of key order.
    pub(super) fn over(mut self, base: Self) -> Self {
        self.flags.values |= base.flags.values & !self.flags.present;
        self.flags.present |= base.flags.present;
        self.scripts.inherit(base.scripts, u64::MAX);
        self.font = self.font.or(base.font);
        self.color = self.color.or(base.color);
        self.size = self.size.or(base.size);
        self.underline = self.underline.or(base.underline);
        self.highlight = self.highlight.or(base.highlight);
        self.underline_color = self.underline_color.or(base.underline_color);
        self.fill = self.fill.or(base.fill);
        self.script = self.script.or(base.script);
        self.expansion = self.expansion.or(base.expansion);
        self
    }

    pub(super) fn resolved(mut self, current: &crate::types::Formatting) -> Self {
        self.resolve_scripts(current);
        if let Some(request) = self.script {
            let baseline = effective_baseline(current);
            let script = Script::from_baseline(baseline);
            self.script = Some(request.resolve(script));
        }
        self
    }

    /// The requested script placement.
    #[must_use]
    pub const fn script(self) -> Option<Script> {
        self.script
    }

    /// Set signed character spacing, normalizing either spelling of zero.
    #[must_use]
    pub const fn with_expansion(mut self, value: CharacterExpansion) -> Self {
        self.expansion = Some(match value {
            CharacterExpansion::Twips(0) | CharacterExpansion::QuarterPoints(0) => {
                CharacterExpansion::None
            },
            value => value,
        });
        self
    }

    /// The requested character spacing.
    #[must_use]
    pub const fn expansion(self) -> Option<CharacterExpansion> {
        self.expansion
    }

    /// Returns whether this patch names no character facet.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.scripts.is_empty()
            && self.style.is_none()
            && self.flags.present == 0
            && self.font.is_none()
            && self.color.is_none()
            && self.highlight.is_none()
            && self.underline_color.is_none()
            && self.fill.is_none()
            && self.underline.is_none()
            && self.size.is_none()
            && self.script.is_none()
            && self.expansion.is_none()
    }

    /// Returns the requested bold value, if present.
    #[must_use]
    pub const fn bold(self) -> Option<bool> {
        self.flags.get(Flag::Bold)
    }

    /// Returns the requested italic value, if present.
    #[must_use]
    pub const fn italic(self) -> Option<bool> {
        self.flags.get(Flag::Italic)
    }

    /// Returns the requested underline style, if present.
    #[must_use]
    pub const fn underline(self) -> Option<UnderlineStyle> {
        self.underline
    }

    /// Returns the requested font size, if present.
    #[must_use]
    pub const fn size(self) -> Option<NonZeroU16> {
        self.size
    }

    /// Returns the requested single-strike value, if present.
    #[must_use]
    pub const fn strike(self) -> Option<bool> {
        self.flags.get(Flag::Strike)
    }

    /// Returns the requested double-strike value, if present.
    #[must_use]
    pub const fn double_strike(self) -> Option<bool> {
        self.flags.get(Flag::DoubleStrike)
    }

    /// Returns the requested hidden-text value, if present.
    #[must_use]
    pub const fn hidden(self) -> Option<bool> {
        self.flags.get(Flag::Hidden)
    }

    /// Returns the requested all-capitals value, if present.
    #[must_use]
    pub const fn all_caps(self) -> Option<bool> {
        self.flags.get(Flag::AllCaps)
    }

    /// Returns the requested small-capitals value, if present.
    #[must_use]
    pub const fn small_caps(self) -> Option<bool> {
        self.flags.get(Flag::SmallCaps)
    }

    /// Returns the requested outline value, if present.
    #[must_use]
    pub const fn outline(self) -> Option<bool> {
        self.flags.get(Flag::Outline)
    }

    /// Capture the writable local facets of a run for comparison within this package.
    #[must_use]
    pub fn from_run(run: crate::text::Run<'_>) -> Self {
        let f = run.format().raw();
        let mut patch = Self::capture(f);
        patch.scripts.active = f.character_type;
        patch
    }

    /// Whether this request changes a snapshot obtained with [`Self::from_run`].
    #[must_use]
    pub fn changes(mut self, current: Self) -> bool {
        if let (Some(new), Some(old)) = (self.script, current.script) {
            self.script = Some(new.resolve(old));
        }
        let mut current = current;
        current.scripts = current.scripts.only(self.scripts);
        !Self::changed_from(current, self).is_empty()
    }

    /// Set bold or italic for complex scripts, preserving unspecified flags.
    #[must_use]
    pub fn with_associated(mut self, bold: Option<bool>, italic: Option<bool>) -> Self {
        self.set_associated(bold, italic);
        self
    }

    pub(super) fn set_associated(&mut self, bold: Option<bool>, italic: Option<bool>) {
        if let Some(value) = bold {
            self.flags.set(Flag::AssociatedBold, value);
        }
        if let Some(value) = italic {
            self.flags.set(Flag::AssociatedItalic, value);
        }
    }

    /// Requested complex-script bold setting.
    pub fn associated_bold(self) -> Option<bool> {
        self.flags.get(Flag::AssociatedBold)
    }
    /// Requested complex-script italic setting.
    pub fn associated_italic(self) -> Option<bool> {
        self.flags.get(Flag::AssociatedItalic)
    }

    pub(super) fn style_changes(
        mut self,
        source: &Package,
        position: litchi_core::Position,
    ) -> Self {
        use crate::style::Property as P;
        if self.has_script_controls() {
            self.scripts.skip_equal(source, position);
            for (key, flag, value) in [
                (P::ComplexBold, Flag::AssociatedBold, self.associated_bold()),
                (
                    P::ComplexItalic,
                    Flag::AssociatedItalic,
                    self.associated_italic(),
                ),
            ] {
                if let Some(value) = value
                    && let Some(style) = source.style_property_source(position, key)
                    && source.body().style_format(style).script_value(key) == Some(value.into())
                {
                    self.flags = self.flags.only(!(1 << flag as u8));
                }
            }
        }
        self
    }

    pub(super) fn restyle(mut self, old: Self, format: &crate::types::Formatting) -> Self {
        let mut current = Self::from_format(format, self);
        current.set_associated(
            self.associated_bold()
                .map(|_| format.associated.bold.unwrap_or(false)),
            self.associated_italic()
                .map(|_| format.associated.italic.unwrap_or(false)),
        );
        self.scripts.restyle(old.scripts, current.scripts);
        if format.character_grid.is_some() && format.character_grid != old.scripts.grid {
            self.scripts.grid = format.character_grid;
        }
        let own = Self::changed_from(old, current);
        self.flags.values = (self.flags.values & !own.flags.present) | own.flags.values;
        self.font = own.font.or(self.font);
        if let Some(font) = own.font {
            self.scripts.keep_primary(format, font);
        }
        self.color = own.color.or(self.color);
        self.size = own.size.or(self.size);
        self.underline = own.underline.or(self.underline);
        self.script = own.script.or(self.script);
        self.expansion = own.expansion.or(self.expansion);
        self.resolved(format)
    }

    fn capture(formatting: &crate::types::Formatting) -> Self {
        Self {
            scripts: super::scripts::Scripts::capture(formatting),
            style: formatting.character_style.and_then(slot),
            font: slot(formatting.font_ref),
            color: slot(formatting.color_ref),
            highlight: formatting.highlight_color.and_then(slot),
            underline_color: formatting.underline_color.and_then(slot),
            fill: formatting
                .character_shading
                .and_then(|s| s.background_color)
                .and_then(slot),
            underline: Some(formatting.underline),
            size: Some(formatting.font_size),
            script: Some(Script::from_baseline(effective_baseline(formatting))),
            ..Self::new()
        }
        .with_associated(formatting.associated.bold, formatting.associated.italic)
        .with_bold(formatting.bold)
        .with_italic(formatting.italic)
        .with_strike(formatting.strike)
        .with_double_strike(formatting.double_strike)
        .with_hidden(formatting.hidden)
        .with_all_caps(formatting.all_caps)
        .with_small_caps(formatting.smallcaps)
        .with_outline(formatting.outline)
        .with_shadow(formatting.shadow)
        .with_emboss(formatting.emboss)
        .with_imprint(formatting.imprint)
        .with_no_proof(formatting.no_proof)
        .with_direction(formatting.direction)
        .with_expansion(formatting.character_positioning.expansion)
    }

    fn with_direction(self, direction: Option<crate::TextDirection>) -> Self {
        match direction {
            Some(d) => self.with_rtl(d == crate::TextDirection::RightToLeft),
            None => self,
        }
    }

    pub(super) fn from_format(formatting: &crate::types::Formatting, requested: Self) -> Self {
        let mut current = Self::capture(formatting);
        current.scripts = current.scripts.only(requested.scripts);
        current.flags = current.flags.only(requested.flags.present);
        current.resolve_scripts(formatting);
        Self {
            scripts: current.scripts,
            flags: current.flags,
            style: requested.style.and(current.style),
            font: requested.font.and(current.font),
            color: requested.color.and(current.color),
            highlight: requested.highlight.and(current.highlight),
            underline_color: requested.underline_color.and(current.underline_color),
            fill: requested.fill.and(current.fill),
            underline: requested.underline.and(current.underline),
            size: requested.size.and(current.size),
            script: requested.script.and(current.script),
            expansion: requested.expansion.and(current.expansion),
        }
    }

    pub(super) fn all_from_format(
        formatting: &crate::types::Formatting,
        patch: Option<Self>,
    ) -> Self {
        let mut requested = patch.unwrap_or_default();
        requested.flags.present |= u16::from(u8::MAX);
        requested.underline = Some(formatting.underline);
        requested.size = Some(formatting.font_size);
        Self::from_format(formatting, requested)
    }

    pub(super) fn changed_from(before: Self, after: Self) -> Self {
        Self {
            scripts: after.scripts.changed(before.scripts),
            flags: after
                .flags
                .only((before.flags.values ^ after.flags.values) | !before.flags.present),
            style: after.style.filter(|_| before.style != after.style),
            font: after.font.filter(|_| before.font != after.font),
            color: after.color.filter(|_| before.color != after.color),
            underline_color: after
                .underline_color
                .filter(|_| before.underline_color != after.underline_color),
            fill: after.fill.filter(|_| before.fill != after.fill),
            highlight: after
                .highlight
                .filter(|_| before.highlight != after.highlight),
            underline: (before.underline != after.underline)
                .then_some(after.underline)
                .flatten(),
            size: (before.size != after.size).then_some(after.size).flatten(),
            script: (before.script != after.script)
                .then_some(after.script)
                .flatten(),
            expansion: (before.expansion != after.expansion)
                .then_some(after.expansion)
                .flatten(),
        }
    }

    pub(super) fn apply_to(self, formatting: &mut crate::types::Formatting) {
        if let Some(value) = self.style {
            formatting.character_style = Some(value.get() - 1);
        }
        if let Some(value) = self.font {
            formatting.font_ref = value.get() - 1;
            if self.selected_font().is_none()
                && let Some(active) = formatting.character_type
            {
                if let Some(slot) = formatting.script_fonts.get_mut(active as usize) {
                    *slot = Some(value);
                }
            }
        }
        if let Some(value) = self.color {
            formatting.color_ref = value.get() - 1;
        }
        if let Some(value) = self.underline_color {
            formatting.underline_color = Some(value.get() - 1);
        }
        if let Some(value) = self.fill {
            formatting
                .character_shading
                .get_or_insert_default()
                .background_color = Some(value.get() - 1);
        }
        if let Some(value) = self.highlight {
            formatting.highlight_color = Some(value.get() - 1);
        }
        if let Some(value) = self.bold() {
            formatting.bold = value;
        }
        if let Some(value) = self.italic() {
            formatting.italic = value;
        }
        if self.has_script_controls() {
            let _ = self.script_controls(formatting, None);
        }
        if let Some(value) = self.associated_bold() {
            formatting.associated.bold = Some(value);
        }
        if let Some(value) = self.associated_italic() {
            formatting.associated.italic = Some(value);
        }
        if let Some(value) = self.underline {
            formatting.underline = value;
        }
        if let Some(value) = self.size {
            formatting.font_size = value;
        }
        if let Some(value) = self.strike() {
            formatting.strike = value;
        }
        if let Some(value) = self.double_strike() {
            formatting.double_strike = value;
        }
        if let Some(value) = self.hidden() {
            formatting.hidden = value;
        }
        if let Some(value) = self.all_caps() {
            formatting.all_caps = value;
        }
        if let Some(value) = self.small_caps() {
            formatting.smallcaps = value;
        }
        if let Some(script) = self.script {
            formatting.character_positioning.baseline = script.baseline();
            formatting.superscript = script == Script::Super;
            formatting.subscript = script == Script::Sub;
        }
        if let Some(expansion) = self.expansion {
            formatting.character_positioning.expansion = expansion;
            formatting.char_spacing = match expansion {
                CharacterExpansion::None => 0,
                CharacterExpansion::QuarterPoints(n) | CharacterExpansion::Twips(n) => i32::from(n),
            };
        }
        if let Some(value) = self.rtl() {
            formatting.direction = Some(if value {
                crate::TextDirection::RightToLeft
            } else {
                crate::TextDirection::LeftToRight
            });
        }
        if let Some(value) = self.shadow() {
            formatting.shadow = value;
        }
        if let Some(value) = self.emboss() {
            formatting.emboss = value;
        }
        if let Some(value) = self.imprint() {
            formatting.imprint = value;
        }
        if let Some(value) = self.no_proof() {
            formatting.no_proof = value;
        }
        if let Some(value) = self.outline() {
            formatting.outline = value;
        }
    }
}

// The lexer indexes the UTF-8 encoding of the reader's byte-valued view.
// Map ordered insertion points back to the original transport in one walk.
pub(super) fn run_transport(bytes: &[u8]) -> Result<Option<String>, Error> {
    if bytes.is_ascii() {
        Ok(None)
    } else {
        Ok(Some(crate::document::Tree::decode_latin1_transport(bytes)?))
    }
}

pub(super) fn byte_offsets<'a>(
    view: &str,
    mut offsets: impl Iterator<Item = &'a mut usize>,
) -> Result<(), Error> {
    map_offsets(view, &mut offsets)
}

// The body span, run map and paragraph boundaries use different iterators
// over the same transport. Keep a single copy of the UTF-8 conversion.
#[inline(never)]
fn map_offsets(view: &str, offsets: &mut dyn Iterator<Item = &mut usize>) -> Result<(), Error> {
    let (mut from, mut to) = (0, 0);
    for offset in offsets {
        let part = view
            .get(from..*offset)
            .ok_or(Error::unsupported_source("invalid RTF run byte boundary"))?;
        to += part.chars().count();
        from = *offset;
        *offset = to;
    }
    Ok(())
}

impl super::RunTextInsertion {
    /// Place an insertion after the last run directly beside its text,
    /// before trailing objects or line breaks.
    #[must_use]
    pub const fn beside_last_run(mut self) -> Self {
        self.adjacent = true;
        self
    }

    /// Start the new run with scoped `\plain` defaults before applying its patch.
    #[must_use]
    pub const fn with_plain_defaults(mut self) -> Self {
        self.plain = true;
        self
    }
}

pub(super) fn plain(source: &Package) -> crate::types::Formatting {
    let defaults = source.model().language_defaults();
    let mut format = crate::types::Formatting {
        language: defaults.primary,
        east_asian_language: defaults.east_asian,
        language_no_proof: defaults.primary,
        east_asian_language_no_proof: defaults.east_asian,
        ..Default::default()
    };
    format.associated.language = defaults.complex_script;
    format
}
