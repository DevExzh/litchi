//! Script-specific declarations on a text style. Only styles with additional
//! declarations need storage beyond the common character slots.
use super::{Field, Ns, TextProperties, TextPropertyUpdate, check_length, xml};
use litchi_core::{Error, Result};
use litchi_odf_common::value::{Length, LengthOrPercent};
use std::borrow::Cow;

type Attribute = (Ns, &'static str);

pub(in crate::body) static FONTS: [(&str, &str); 2] = [
    ("font-name-asian", "font-family-asian"),
    ("font-name-complex", "font-family-complex"),
];

pub(in crate::body) static LANGUAGE: [[Attribute; 4]; 3] = [
    [
        (Ns::Fo, "language"),
        (Ns::Fo, "script"),
        (Ns::Fo, "country"),
        (Ns::Style, "rfc-language-tag"),
    ],
    [
        (Ns::Style, "language-asian"),
        (Ns::Style, "script-asian"),
        (Ns::Style, "country-asian"),
        (Ns::Style, "rfc-language-tag-asian"),
    ],
    [
        (Ns::Style, "language-complex"),
        (Ns::Style, "script-complex"),
        (Ns::Style, "country-complex"),
        (Ns::Style, "rfc-language-tag-complex"),
    ],
];

static ATTRIBUTES: &[Attribute] = &[
    (Ns::Style, "font-name-asian"),
    (Ns::Style, "font-family-asian"),
    (Ns::Style, "font-name-complex"),
    (Ns::Style, "font-family-complex"),
    (Ns::Style, "font-weight-complex"),
    (Ns::Style, "font-style-complex"),
    (Ns::Style, "font-size-complex"),
    (Ns::Fo, "letter-spacing"),
    (Ns::Style, "font-weight-asian"),
    (Ns::Style, "font-style-asian"),
    (Ns::Style, "font-size-asian"),
    (Ns::Style, "font-size-rel-complex"),
    (Ns::Style, "font-size-rel-asian"),
    (Ns::Style, "font-size-rel"),
    (Ns::Style, "use-window-font-color"),
];

/// Additional character properties, independent of the Western font.
#[derive(Clone, Debug, Default, PartialEq)]
#[non_exhaustive]
pub struct ScriptUpdate {
    /// Asian and complex script family names.
    pub fonts: [Option<String>; 2],
    /// Western, Asian and complex script language tags.
    pub languages: [Option<String>; 3],
    /// Complex script weight.
    pub bold: Option<bool>,
    /// Complex script posture.
    pub italic: Option<bool>,
    /// Complex script font size.
    pub size: Option<Length>,
    /// Extra space between characters.
    pub letter_spacing: Option<Length>,
}

impl<'a> TextProperties<'a> {
    pub(super) fn extra_field<'t>(
        extra: &mut Cow<'a, [(usize, Field<'a>)]>,
        ns: Ns,
        name: &[u8],
        raw: &'t str,
        store: fn(&'t str) -> Field<'a>,
        seen: &mut u32,
    ) {
        let matches = |&(n, k): &Attribute| ns == n && name == k.as_bytes();
        let slot = if let Some(i) = ATTRIBUTES.iter().position(matches) {
            i
        } else if let Some(i) = LANGUAGE.iter().flatten().position(matches) {
            16 + i
        } else {
            return;
        };
        let fields = extra.to_mut();
        // Both font spellings and all components of a language are
        // inherited together. On the first local member, clear its group.
        let group = match slot {
            0..=3 => 3 << (slot & !1),
            16.. => 15 << (slot & !3),
            6 | 11 => (1 << 6) | (1 << 11),
            10 | 12 => (1 << 10) | (1 << 12),
            _ => 1 << slot,
        };
        if *seen & group == 0 {
            fields.retain(|(i, _)| group & (1 << i) == 0);
        }
        *seen |= 1 << slot;
        fields.push((slot, store(raw)));
    }

    pub(crate) fn face_references(&self) -> [Option<&str>; 3] {
        [self.fields[6].as_deref(), self.raw(0), self.raw(2)]
    }

    /// Slots with literal families or no local setting have no face to look up.
    pub(crate) fn resolved_faces(&self) -> [bool; 3] {
        self.face_references().map(|name| name.is_none())
    }

    /// Resolve the font-face identifier to its family before exposing a
    /// default as a font assignment on a document with a different catalog.
    pub(crate) fn resolve_default_face(
        &mut self,
        tag: &str,
        bindings: &xml::Bindings,
        resolved: &mut [bool; 3],
    ) {
        let names = self.face_references();
        // Decode only possible matches. An entity can hide the spelling.
        if !tag.as_bytes().contains(&b'&')
            && !names.iter().flatten().any(|n| {
                n.len() <= tag.len() && memchr::memmem::find(tag.as_bytes(), n.as_bytes()).is_some()
            })
        {
            return;
        }
        let face = bindings.face(tag);
        let Some(id) = face.face_name() else {
            return;
        };
        if !names.contains(&Some(id.as_ref())) {
            return;
        }
        let Some(raw) = face.font_family() else {
            return;
        };
        let family = unquote(&raw);
        if family.is_empty() {
            return;
        }
        if !resolved[0] && self.fields[6].as_deref() == Some(id.as_ref()) {
            resolved[0] = true;
            if family != id {
                self.fields.to_mut()[6] = Some(Field::Shared(family.into()));
            }
        }
        for (slot, name) in self.extra.to_mut() {
            if matches!(*slot, 0 | 2) && !resolved[1 + *slot / 2] && &**name == id.as_ref() {
                resolved[1 + *slot / 2] = true;
                if family != id {
                    *name = Field::Shared(family.into());
                }
            }
        }
    }

    fn raw(&self, slot: usize) -> Option<&str> {
        self.extra
            .iter()
            .find(|(i, _)| *i == slot)
            .map(|(_, v)| &**v)
    }

    /// Asian and complex script families, preferring a font face reference.
    #[must_use]
    pub fn script_fonts(&self) -> [Option<&str>; 2] {
        [0, 2].map(|i| self.raw(i).or_else(|| self.raw(i + 1).map(unquote)))
    }

    /// Language components and relative sizes have no document property in a dump.
    #[doc(hidden)]
    pub fn has_unmapped_script_defaults(&self) -> bool {
        self.extra
            .iter()
            .any(|(slot, _)| matches!(slot, 11..=13 | 16..=27))
    }

    /// Explicit Western, Asian and complex-script values for default style replay.
    #[doc(hidden)]
    pub fn default_slots(&self, group: usize) -> [&str; 3] {
        let (western, asian, complex) = match group {
            0 => (4, 10, 6),
            1 => (0, 8, 4),
            _ => (1, 9, 5),
        };
        [
            self.fields[western].as_deref(),
            self.raw(asian),
            self.raw(complex),
        ]
        .map(Option::unwrap_or_default)
    }

    /// Western, Asian or complex script language, in that order.
    #[must_use]
    pub fn language(&self, index: usize) -> Option<String> {
        if index >= 3 {
            return None;
        }
        let i = 16 + 4 * index;
        if let Some(tag) = self.raw(i + 3) {
            return Some(tag.to_owned());
        }
        let mut tag = self.raw(i)?.to_owned();
        for part in [i + 1, i + 2] {
            if let Some(value) = self.raw(part).filter(|s| *s != "none") {
                tag.push('-');
                tag.push_str(value);
            }
        }
        Some(tag)
    }
    /// Complex script weight.
    #[must_use]
    pub fn complex_bold(&self) -> Option<bool> {
        self.raw(4).map(super::bold)
    }
    /// Complex script posture.
    #[must_use]
    pub fn complex_italic(&self) -> Option<bool> {
        self.raw(5).map(super::italic)
    }
    /// Complex script size as an absolute length or percentage.
    #[must_use]
    pub fn complex_size(&self) -> Option<LengthOrPercent> {
        self.raw(6)?.parse().ok()
    }
    /// Extra space between characters.
    #[must_use]
    pub fn letter_spacing(&self) -> Option<Length> {
        self.raw(7)?.parse().ok()
    }
}
/// Strip one matching pair of family delimiters, preserving embedded quotes.
pub(in crate::body) fn unquote(name: &str) -> &str {
    for quote in ['\'', '"'] {
        if let Some(inner) = name.strip_prefix(quote).and_then(|s| s.strip_suffix(quote)) {
            return inner;
        }
    }
    name
}

fn language_parts(tag: &str) -> [Option<&str>; 4] {
    let mut parts = tag.split('-').peekable();
    let language = parts.next();
    let script = parts.next_if(|s| s.len() == 4 && s.bytes().all(|b| b.is_ascii_alphabetic()));
    let country =
        parts.next_if(|s| s.len() == 2 || (s.len() == 3 && s.bytes().all(|b| b.is_ascii_digit())));
    [language, script, country, Some(tag)]
}

impl ScriptUpdate {
    /// Whether the string can be represented as an ODF language tag.
    #[must_use]
    pub fn valid_language(tag: &str) -> bool {
        tag.len() <= 256
            && tag
                .split('-')
                .next()
                .is_some_and(|t| t.bytes().all(|b| b.is_ascii_alphabetic()))
            && tag.split('-').all(|part| {
                (1..=8).contains(&part.len()) && part.bytes().all(|b| b.is_ascii_alphanumeric())
            })
    }
    pub(super) fn validate(&self) -> Result<()> {
        for font in self.fonts.iter().flatten() {
            if font.trim().is_empty() || font.len() > 256 {
                return Err(Error::InvalidFormat("invalid ODT script font".into()));
            }
            xml::check_text(font, "font family")?;
        }
        if self
            .languages
            .iter()
            .flatten()
            .any(|tag| !Self::valid_language(tag))
        {
            return Err(Error::InvalidFormat("invalid ODT language tag".into()));
        }
        if let Some(size) = self.size {
            check_length(size, "complex font size", false)?;
        }
        if let Some(length) = self.letter_spacing {
            check_length(length, "character spacing", true)?;
        }
        Ok(())
    }

    pub(super) fn merge(&mut self, later: &TextPropertyUpdate) {
        // A plain assignment in a subsequent operation replaces a previous
        // script override. Within one operation the explicit script wins.
        if later.bold.is_some() {
            self.bold = None;
        }
        if later.italic.is_some() {
            self.italic = None;
        }
        if later.size.is_some() {
            self.size = None;
        }
        let Some(s) = &later.scripts else { return };
        self.bold = s.bold.or(self.bold);
        self.italic = s.italic.or(self.italic);
        self.size = s.size.or(self.size);
        self.letter_spacing = s.letter_spacing.or(self.letter_spacing);
        for (slot, value) in self
            .fonts
            .iter_mut()
            .chain(&mut self.languages)
            .zip(s.fonts.iter().chain(&s.languages))
        {
            if value.is_some() {
                slot.clone_from(value);
            }
        }
    }

    pub(super) fn attributes(&self, out: &mut Vec<(Ns, &'static str, String)>) {
        for ((_, key), font) in FONTS.iter().zip(&self.fonts) {
            if let Some(font) = font {
                out.push((Ns::Style, key, super::family(font)));
            }
        }
        if let Some(length) = self.letter_spacing {
            out.push((Ns::Fo, "letter-spacing", length.to_string()));
        }
        for (keys, tag) in LANGUAGE.iter().zip(&self.languages) {
            let Some(tag) = tag else { continue };
            for (&(ns, local), value) in keys.iter().zip(language_parts(tag)) {
                if let Some(value) = value {
                    out.push((ns, local, value.into()));
                }
            }
        }
    }
}

impl TextProperties<'_> {
    /// Whether an alternate declaration could override a reported value.
    #[must_use]
    pub fn has_conflicting_attributes(&self, change: &TextPropertyUpdate) -> bool {
        let script = change.scripts.as_deref();
        let conflict = |name: Option<&str>, family: Option<&str>| {
            name.zip(family).is_some_and(|(a, b)| a != unquote(b))
        };
        if change.font.is_some() && conflict(self.fields[6].as_deref(), self.fields[7].as_deref())
            || change.color.is_some() && matches!(self.raw(14), Some("true" | "1"))
            || change.size.is_some()
                && (self.raw(13).is_some()
                    || self.raw(12).is_some()
                    || self
                        .raw(10)
                        .is_some_and(|s| s.parse::<LengthOrPercent>().ok() != self.size()))
            || (change.size.is_some() || script.is_some_and(|s| s.size.is_some()))
                && self.raw(11).is_some()
        {
            return true;
        }
        if let Some(s) = script {
            for (i, tag) in s.languages.iter().enumerate() {
                let Some(tag) = tag else { continue };
                let start = 16 + i * 4;
                if self.raw(start + 3).is_some()
                    && language_parts(tag)[..3]
                        .iter()
                        .enumerate()
                        .any(|(j, expected)| {
                            self.raw(start + j)
                                .is_some_and(|held| held != "none" && Some(held) != *expected)
                        })
                {
                    return true;
                }
            }
            for (i, name) in s.fonts.iter().enumerate() {
                if name.is_some() && conflict(self.raw(2 * i), self.raw(2 * i + 1)) {
                    return true;
                }
            }
        }
        if let Some(value) = change.bold
            && (self.raw(8).is_some_and(|v| super::bold(v) != value)
                || self
                    .complex_bold()
                    .is_some_and(|v| v != script.and_then(|s| s.bold).unwrap_or(value)))
        {
            return true;
        }
        if let Some(value) = change.italic
            && (self.raw(9).is_some_and(|v| super::italic(v) != value)
                || self
                    .complex_italic()
                    .is_some_and(|v| v != script.and_then(|s| s.italic).unwrap_or(value)))
        {
            return true;
        }
        change.size.is_some()
            && script.is_none_or(|s| s.size.is_none())
            && self.raw(6).is_some()
            && self.complex_size() != self.size()
    }
}
