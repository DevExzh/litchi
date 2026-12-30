//! RTF 1.9.1, Associated Character Properties and Composite Fonts.
//! The selected repertoire uses \f. Other repertoires take \af before it.
use super::{BoundedVec, Error, Package, RunFormatPatch, RunTables};
use crate::style::Property as P;
use crate::{CharacterType as T, Formatting, LanguageId, TextDirection};
use std::io::Write as _;
use std::num::NonZeroU16;

pub(super) static FIELDS: [P; 11] = [
    P::AsciiFont,
    P::HighAnsiFont,
    P::EastAsianFont,
    P::ComplexFont,
    P::ComplexSize,
    P::Kerning,
    P::Language,
    P::EastAsianLanguage,
    P::ComplexLanguage,
    P::ProofLanguage,
    P::EastAsianProofLanguage,
];

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(super) struct Scripts {
    values: [u16; FIELDS.len()],
    present: u16,
    pub(super) themes: u8,
    pub(super) active: Option<T>,
    pub(super) grid: Option<crate::CharacterGrid>,
    rtl: bool,
    complex: bool,
}

impl Scripts {
    pub(super) const EMPTY: Self = Self {
        values: [0; FIELDS.len()],
        present: 0,
        themes: 0,
        active: None,
        grid: None,
        rtl: false,
        complex: false,
    };

    pub(super) const fn is_empty(self) -> bool {
        self.present == 0 && self.grid.is_none()
    }

    fn get(self, i: usize) -> Option<u16> {
        self.values
            .get(i)
            .copied()
            .filter(|_| self.present & (1 << i) != 0)
    }

    pub(super) fn set(&mut self, i: usize, value: u16) {
        if let Some(field) = self.values.get_mut(i) {
            *field = value;
            self.present |= 1 << i;
        }
    }

    pub(super) fn capture(f: &Formatting) -> Self {
        let mut result = Self::EMPTY;
        for (i, slot) in f.script_fonts.iter().enumerate() {
            if let Some(slot) = slot {
                result.set(i, slot.get() - 1);
            }
        }
        if let Some(size) = f.associated.font_size {
            result.set(4, size.get());
        }
        if f.kerning != 0 || f.kerning_disabled {
            result.set(5, f.character_positioning.kerning_half_points);
        }
        for (i, language) in [
            f.language,
            f.east_asian_language,
            f.associated.language,
            f.language_no_proof,
            f.east_asian_language_no_proof,
        ]
        .into_iter()
        .enumerate()
        {
            if let Some(language) = language {
                result.set(6 + i, language.value());
            }
        }
        result
    }

    // Compare each declared or inherited property with the original
    // stylesheet. A mismatched proofing copy still needs to be updated.
    pub(super) fn skip_equal(&mut self, source: &Package, position: litchi_core::Position) {
        for (i, &key) in FIELDS.iter().enumerate() {
            let Some(n) = self.get(i) else {
                continue;
            };
            let Some(style) = source.style_property_source(position, key) else {
                continue;
            };
            let current = Self::capture(&style.formatting);
            if (current.get(i) == Some(n)
                || matches!(i, 6 | 7)
                    && style.formatting.no_proof
                    && current.get(i) == Some(LanguageId::UNDEFINED.value())
                    && current.get(i + 3) == Some(n))
                && !(matches!(i, 6 | 7) && current.get(i + 3).is_some_and(|v| v != n))
            {
                self.present &= !(1 << i);
                if let Some(v) = self.values.get_mut(i) {
                    *v = 0;
                }
            }
        }
    }

    pub(super) fn only(mut self, request: Self) -> Self {
        if request.is_empty() {
            return Self::EMPTY;
        }
        // The proofing copies are independently optional in old documents.
        let companions = (request.present & ((1 << 6) | (1 << 7))) << 3;
        self.present &= request.present | companions;
        for (i, value) in self.values.iter_mut().enumerate() {
            if self.present & (1 << i) == 0 {
                *value = 0;
            }
        }
        self
    }

    pub(super) fn changed(self, before: Self) -> Self {
        if self.is_empty() || self == before.only(self) {
            return Self {
                active: self.active,
                rtl: self.rtl,
                complex: self.complex,
                ..Self::EMPTY
            };
        }
        self
    }

    pub(super) fn inherit(&mut self, source: Self, mask: u64) {
        for (i, key) in FIELDS.iter().enumerate() {
            if mask & key.bit() != 0
                && self.get(i).is_none()
                && let Some(n) = source.get(i)
            {
                self.set(i, n);
            }
        }
    }

    // A paragraph reset does not clear character properties. When switching
    // away from a composite font, reset the old slots to the document or
    // target style defaults instead of leaving part of the old font active.
    pub(super) fn reset_omissions(
        &mut self,
        old: Self,
        source: &Package,
        primary: Option<NonZeroU16>,
        size: Option<NonZeroU16>,
    ) {
        if old.present == 0 {
            return;
        }
        let defaults = source.model().default_formatting().fonts;
        let latin = primary
            .map(|id| id.get() - 1)
            .or(defaults.primary)
            .unwrap_or(0);
        let languages = source.model().language_defaults();

        let values = [
            latin,
            latin,
            defaults.stylesheet_double_byte.unwrap_or(latin),
            defaults
                .stylesheet_bidi
                .or(defaults.associated)
                .unwrap_or(latin),
            size.map_or(24, NonZeroU16::get),
            0,
        ];
        // A sparse style and a document without a default language leave
        // the run's language alone. 1024 would explicitly disable it.
        let ids = [
            languages.primary,
            languages.east_asian,
            languages.complex_script,
        ];
        let defaults = values
            .into_iter()
            .map(Some)
            .chain(ids.map(|id| id.map(LanguageId::value)));
        for (i, value) in defaults.enumerate() {
            if let Some(n) = value
                && old.get(i).is_some()
                && self.get(i).is_none()
            {
                self.set(i, n);
            }
        }
    }

    pub(super) fn keep_primary(&mut self, format: &Formatting, font: NonZeroU16) {
        let i = format.character_type.unwrap_or(T::LowAnsi) as usize;
        if i == 0
            && self.get(0) == self.get(1)
            && self.get(0).is_some()
            && format.script_fonts[1].is_none()
        {
            self.set(1, font.get() - 1);
        }
        if self.get(i).is_some() {
            self.set(i, font.get() - 1);
        }
    }

    pub(super) fn restyle(&mut self, before: Self, current: Self) {
        for i in 0..FIELDS.len() {
            if let Some(n) = current.get(i)
                && Some(n) != before.get(i).or_else(|| (i == 5).then_some(0))
                && self.get(i).is_some()
            {
                self.set(i, n);
            }
        }
    }
}

impl RunFormatPatch {
    /// Repertoire that a primary font assignment addresses in a run snapshot.
    #[must_use]
    pub fn primary_repertoire(self) -> T {
        self.scripts.active.unwrap_or(T::LowAnsi)
    }

    /// The selected script font in this package.
    #[must_use]
    pub fn script_font(self, package: &Package, key: P) -> Option<crate::font::Font<'_>> {
        let slot = key_index(key).filter(|i| *i < 4)?;
        package.fonts().resolve(self.scripts.get(slot)?)
    }

    /// Set a language identifier, complex-script size or kerning threshold.
    /// Returns None for a different property or an out-of-range value.
    #[must_use]
    pub fn with_script_value(mut self, key: P, n: u16) -> Option<Self> {
        let i = key_index(key)?;
        if i < 4 || i == 4 && n == 0 || i == 5 && n > 32767 {
            return None;
        }
        self.scripts.set(i, n);
        Some(self)
    }

    pub(super) fn has_script_controls(self) -> bool {
        !self.scripts.is_empty()
            || self.associated_bold().is_some()
            || self.associated_italic().is_some()
    }

    pub(super) fn associated(self) -> bool {
        self.scripts.get(3).is_some()
            || self.scripts.get(4).is_some()
            || self.scripts.get(8).is_some()
            || self.associated_bold().is_some()
            || self.associated_italic().is_some()
    }

    // Different selected runs may already use variants of the requested
    // role. Keep the original charset of each matching run.
    pub(super) fn for_run(mut self, source: &Package, f: &Formatting) -> Self {
        if f.character_style.is_none() && self.style == super::slot(0) {
            self.style = None;
        }
        if self.style.is_some() && self.style != f.character_style.and_then(super::slot) {
            self = self.style_defaults(source);
            if let Some(old) = f.character_style.and_then(super::slot) {
                let mut prior = Self::new();
                prior.style = Some(old);
                let mut defaults = prior.style_defaults(source);
                defaults.style = None;
                let plain = super::run_format::plain(source);
                let restore = Self::from_format(&plain, defaults).restyle(defaults, f);
                self = self.over(restore);
            }
        }
        if self.scripts.themes != 0 {
            let fonts = source.model().font_table();
            for (i, slot) in f.script_fonts.iter().enumerate() {
                if self.scripts.themes & (1 << i) != 0
                    && let Some(old) = slot
                    && let Some(theme) = self.scripts.get(i).and_then(|id| fonts.get(id)?.theme)
                    && fonts.get(old.get() - 1).and_then(|font| font.theme) == Some(theme)
                {
                    self.scripts.set(i, old.get() - 1);
                }
            }
        }
        self.resolved(f)
    }

    pub(super) fn resolve_scripts(&mut self, f: &Formatting) {
        self.scripts.themes = 0;
        let restore = self.no_proof() == Some(false) && f.no_proof;
        if restore || !self.scripts.is_empty() || self.associated() {
            self.scripts.active = f.character_type;
            // Word uses 1024 in the main slot while proofing is disabled.
            // Keep the sentinel and change the retained language instead.
            for (i, language, copy) in [
                (6, f.language, f.language_no_proof),
                (7, f.east_asian_language, f.east_asian_language_no_proof),
            ] {
                if restore
                    && language == Some(LanguageId::UNDEFINED)
                    && self.scripts.get(i).is_none()
                    && let Some(saved) = copy
                {
                    self.scripts.set(i, saved.value());
                }
                if let Some(n) = self.scripts.get(i)
                    && self.scripts.get(i + 3).is_none()
                    && copy.is_some()
                {
                    self.scripts.set(i + 3, n);
                    if self.no_proof().unwrap_or(f.no_proof)
                        && language == Some(LanguageId::UNDEFINED)
                    {
                        self.scripts.set(i, LanguageId::UNDEFINED.value());
                    }
                }
            }
            self.scripts.rtl = self
                .rtl()
                .unwrap_or(f.direction == Some(TextDirection::RightToLeft));
            self.scripts.complex = f.complex_script == Some(true);
        }
    }

    pub(super) fn selected_font(self) -> Option<NonZeroU16> {
        self.scripts
            .get(self.scripts.active.unwrap_or(T::LowAnsi) as usize)
            .and_then(super::slot)
    }

    pub(super) fn script_mask(self) -> u64 {
        let mut mask = if self.selected_font().is_some() {
            P::Font.bit()
        } else {
            0
        };
        for (i, key) in FIELDS.iter().enumerate() {
            if self.scripts.get(i).is_some() {
                mask |= key.bit();
            }
        }
        if self.associated_bold().is_some() {
            mask |= P::ComplexBold.bit();
        }
        if self.associated_italic().is_some() {
            mask |= P::ComplexItalic.bit();
        }
        mask
    }

    // Keep the parsed model and the source splice in the same control order.
    pub(super) fn script_controls(
        self,
        f: &mut Formatting,
        mut output: Option<&mut BoundedVec>,
    ) -> Result<(), Error> {
        let s = self.scripts;
        let mut write = |word: &str, value: Option<u16>| -> Result<(), Error> {
            if let Some(out) = output.as_deref_mut() {
                if let Some(n) = value {
                    write!(out, "\\{word}{n} ")
                } else {
                    write!(out, "\\{word} ")
                }
                .map_err(|e| out.map_io_error(e))?;
            }
            Ok(())
        };
        if self.associated() {
            write("rtlch", None)?;
            write("fcs", Some(1))?;
            if let Some(n) = s.get(3) {
                write("af", Some(n))?;
                f.script_fonts[3] = super::slot(n);
                f.associated.font_ref = Some(n);
            }
            if let Some(n) = s.get(4) {
                write("afs", Some(n))?;
                f.associated.font_size = NonZeroU16::new(n);
            }
            if let Some(n) = s.get(8) {
                write("alang", Some(n))?;
                f.associated.language = LanguageId::new(n.into()).ok();
            }
            for (name, value) in [
                ("ab", self.associated_bold()),
                ("ai", self.associated_italic()),
            ] {
                if let Some(value) = value {
                    write(name, Some(value.into()))?;
                }
            }
            write(if s.rtl { "rtlch" } else { "ltrch" }, None)?;
            write("fcs", Some(s.complex.into()))?;
            f.direction = Some(if s.rtl {
                TextDirection::RightToLeft
            } else {
                TextDirection::LeftToRight
            });
            f.complex_script = Some(s.complex);
        }
        if let Some(n) = s.get(5) {
            write("kerning", Some(n))?;
            f.character_positioning.kerning_half_points = n;
            f.kerning = n.into();
            f.kerning_disabled = n == 0;
        }
        for (i, name, language) in [
            (6, "lang", &mut f.language),
            (7, "langfe", &mut f.east_asian_language),
            (9, "langnp", &mut f.language_no_proof),
            (10, "langfenp", &mut f.east_asian_language_no_proof),
        ] {
            if let Some(n) = s.get(i) {
                write(name, Some(n))?;
                *language = LanguageId::new(n.into()).ok();
            }
        }
        if s.present & 7 != 0 || self.associated() && s.active.is_some() {
            let active = s.active.unwrap_or(T::LowAnsi);
            let slots = [
                (T::LowAnsi, "loch"),
                (T::HighAnsi, "hich"),
                (T::DoubleByte, "dbch"),
            ];
            for (i, ((kind, word), slot)) in slots.into_iter().zip(&mut f.script_fonts).enumerate()
            {
                if kind != active
                    && let Some(n) = s.get(i)
                {
                    write(word, None)?;
                    write("af", Some(n))?;
                    *slot = super::slot(n);
                    f.associated.font_ref = Some(n);
                }
            }
            let i = active as usize;
            let (_, word) = slots
                .get(i)
                .ok_or(Error::Internal("invalid RTF repertoire"))?;
            write(word, None)?;
            f.character_type = Some(active);
            if let Some(n) = s.get(i) {
                write("f", Some(n))?;
                f.font_ref = n;
                if let Some(slot) = f.script_fonts.get_mut(i) {
                    *slot = super::slot(n);
                }
            }
        }
        if let Some(grid) = s.grid {
            if let Some(out) = output {
                match grid {
                    crate::CharacterGrid::Parameterless => out.append(br"\cgrid ")?,
                    crate::CharacterGrid::Value(n) => {
                        write!(out, "\\cgrid{n} ").map_err(|e| out.map_io_error(e))?
                    },
                }
            }
            f.character_grid = Some(grid);
        }
        Ok(())
    }
}

pub(super) fn key_index(key: P) -> Option<usize> {
    (key as usize)
        .checked_sub(P::AsciiFont as usize)
        .filter(|i| *i < FIELDS.len())
}

impl RunTables {
    /// Select the existing or newly allocated font for one RTF repertoire.
    ///
    /// # Errors
    /// Returns an error if the name is ambiguous or cannot be added.
    pub fn script_font(
        &mut self,
        mut patch: RunFormatPatch,
        key: P,
        name: &str,
    ) -> Result<RunFormatPatch, Error> {
        let id = self
            .font(RunFormatPatch::new(), name)?
            .font
            .ok_or(Error::Internal("missing RTF font slot"))?;
        let i = key_index(key)
            .filter(|i| *i < 4)
            .ok_or(Error::unsupported_source("expected an RTF script font"))?;
        patch.scripts.set(i, id.get() - 1);
        Ok(patch)
    }
}

impl crate::text::Format<'_> {
    /// Whether a run has explicit script formatting to report.
    #[must_use]
    pub fn has_script_format(self) -> bool {
        let f = self.raw();
        f.script_fonts != [None; 4]
            || f.associated.bold.is_some()
            || f.associated.italic.is_some()
            || f.associated.font_size.is_some()
            || f.kerning != 0
            || f.kerning_disabled
            || f.language.is_some()
            || f.east_asian_language.is_some()
            || f.associated.language.is_some()
    }

    /// The language identifier, kerning threshold or complex-script size
    /// selected by the given script property.
    #[must_use]
    pub fn script_value(self, key: P) -> Option<u16> {
        let f = self.raw();
        let language = |main, copy: Option<LanguageId>| {
            if f.no_proof && main == Some(LanguageId::UNDEFINED) {
                copy.or(main)
            } else {
                main
            }
        };
        Some(match key {
            P::ComplexSize => f.associated.font_size?.get(),
            P::Kerning if f.kerning != 0 || f.kerning_disabled => self.kerning_half_points(),
            P::Language => language(f.language, f.language_no_proof)?.value(),
            P::EastAsianLanguage => {
                language(f.east_asian_language, f.east_asian_language_no_proof)?.value()
            },
            P::ComplexLanguage => f.associated.language?.value(),
            P::ComplexBold => f.associated.bold?.into(),
            P::ComplexItalic => f.associated.italic?.into(),
            _ => return None,
        })
    }
}
