//! Character decorations stored on the same automatic text style.
use super::{Ns, TextProperties, push_token};
use litchi_odf_common::value::{RGBColor, parse_color};

/// An emphasis mark and its position relative to the text.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Emphasis {
    /// No mark.
    None,
    /// A dot above the character.
    Dot,
    /// An accent above the character.
    Accent,
    /// A circle above the character.
    Circle,
    /// A dot below the character.
    UnderDot,
}

/// Decorations on a run or on paragraph text.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct TextEffects {
    /// Double strike-through.
    pub double_strike: Option<bool>,
    /// Hidden text.
    pub hidden: Option<bool>,
    /// Outlined letters.
    pub outline: Option<bool>,
    /// Offset shadow.
    pub shadow: Option<bool>,
    /// Raised relief.
    pub emboss: Option<bool>,
    /// Engraved relief.
    pub imprint: Option<bool>,
    /// Underline color.
    pub underline_color: Option<RGBColor>,
    /// Emphasis mark.
    pub emphasis: Option<Emphasis>,
}

impl TextProperties<'_> {
    /// Character decorations from the text style.
    #[must_use]
    pub fn effects(&self) -> TextEffects {
        let mut effects = self.effects;
        if self.strike() == Some(false) && effects.double_strike.is_some() {
            effects.double_strike = Some(false);
        }
        effects
    }
}

impl TextEffects {
    pub(super) fn read(&mut self, ns: Ns, local: &[u8], raw: &str) -> bool {
        let value = || super::xml::unescape(raw);
        match (ns, local) {
            (Ns::Style, b"text-line-through-type") => {
                self.double_strike = Some(value() == "double")
            },
            (Ns::Text, b"display") => {
                self.hidden = match value().as_ref() {
                    "none" => Some(true),
                    "true" => Some(false),
                    _ => None,
                }
            },
            (Ns::Style, b"text-outline") => {
                self.outline = Some(matches!(value().as_ref(), "true" | "1"))
            },
            (Ns::Fo, b"text-shadow") => self.shadow = Some(value() != "none"),
            (Ns::Style, b"font-relief") => {
                let relief = value();
                self.emboss = Some(relief == "embossed");
                self.imprint = Some(relief == "engraved");
            },
            (Ns::Style, b"text-underline-color") => {
                self.underline_color = parse_color(&value()).ok()
            },
            (Ns::Style, b"text-emphasize") => {
                self.emphasis = match value().as_ref() {
                    "none" => Some(Emphasis::None),
                    "dot above" => Some(Emphasis::Dot),
                    "accent above" => Some(Emphasis::Accent),
                    "circle above" => Some(Emphasis::Circle),
                    "dot below" => Some(Emphasis::UnderDot),
                    _ => None,
                }
            },
            _ => return false,
        }
        true
    }

    pub(super) fn merge(&mut self, later: Self) {
        self.double_strike = later.double_strike.or(self.double_strike);
        self.hidden = later.hidden.or(self.hidden);
        self.outline = later.outline.or(self.outline);
        self.shadow = later.shadow.or(self.shadow);
        self.underline_color = later.underline_color.or(self.underline_color);
        self.emphasis = later.emphasis.or(self.emphasis);
        self.emboss = later.emboss.or(self.emboss);
        self.imprint = later.imprint.or(self.imprint);
        if later.emboss == Some(true) {
            self.imprint = Some(false);
        } else if later.imprint == Some(true) {
            self.emboss = Some(false);
        }
    }

    pub(super) fn attributes(self, out: &mut Vec<(Ns, &'static str, String)>) {
        for (value, ns, key, on, off) in [
            (
                self.double_strike,
                Ns::Style,
                "text-line-through-type",
                "double",
                "single",
            ),
            (self.hidden, Ns::Text, "display", "none", "true"),
            (self.outline, Ns::Style, "text-outline", "true", "false"),
            (self.shadow, Ns::Fo, "text-shadow", "1pt 1pt", "none"),
        ] {
            if let Some(value) = value {
                push_token(out, ns, key, if value { on } else { off });
            }
        }
        if self.emboss.is_some() || self.imprint.is_some() {
            let value = if self.emboss == Some(true) {
                "embossed"
            } else if self.imprint == Some(true) {
                "engraved"
            } else {
                "none"
            };
            push_token(out, Ns::Style, "font-relief", value);
        }
        if let Some(color) = self.underline_color {
            out.push((Ns::Style, "text-underline-color", color.to_hex_string()));
        }
        if let Some(mark) = self.emphasis {
            let value = match mark {
                Emphasis::None => "none",
                Emphasis::Dot => "dot above",
                Emphasis::Accent => "accent above",
                Emphasis::Circle => "circle above",
                Emphasis::UnderDot => "dot below",
            };
            push_token(out, Ns::Style, "text-emphasize", value);
        }
    }
}

impl super::TextPropertyUpdate {
    /// Keep the other half of a shared ODF attribute when a request only
    /// turns off one decoration. Resolve against the selected base style,
    /// including a style changed by this same operation.
    pub(in crate::body) fn derived_attributes(
        &self,
        body: crate::body::Body<'_>,
        family: &str,
        base: Option<&str>,
    ) -> Vec<(Ns, &'static str, String)> {
        let mut out = self.attributes();
        let effects = self.effects;
        let color_only = effects.underline_color.is_some() && self.underline.is_none();
        let keep_single = effects.double_strike == Some(false) && self.strike.is_none();
        let keep_relief = matches!(
            (effects.emboss, effects.imprint),
            (Some(false), None) | (None, Some(false))
        );
        if (color_only || keep_single || keep_relief)
            && let Some(style) = base.and_then(|name| body.style_in_family(name, family))
        {
            let current = style.inherited_text_properties();
            let held = current.effects();
            out.retain(|(_, key, _)| match *key {
                "text-underline-style" | "text-underline-width" => {
                    !color_only || current.underline().is_none()
                },
                "text-line-through-style" => {
                    !keep_single
                        || current.strike() != Some(true)
                        || held.double_strike == Some(true)
                },
                "font-relief" => {
                    !keep_relief
                        || !(effects.emboss == Some(false) && held.imprint == Some(true)
                            || effects.imprint == Some(false) && held.emboss == Some(true))
                },
                _ => true,
            });
        }
        out
    }
}
