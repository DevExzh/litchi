//! Character assignments shared by named and automatic styles.
use super::{Ns, TextPropertyUpdate, check_length, family, push_token, xml};
use litchi_core::{Error, Result};

impl TextPropertyUpdate {
    /// An edit that changes nothing.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Whether the edit sets nothing.
    #[must_use]
    #[inline(never)]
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
        } else if later.effects.double_strike == Some(false)
            && self.effects.double_strike == Some(true)
        {
            // Disabling a staged double line removes it, even when an
            // intervening strike=true left its type unchanged.
            self.strike = Some(false);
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
