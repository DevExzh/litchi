//! Edit current formatting inside an LPStd, retaining the source header,
//! unknown modifiers, original revision sets and unused style slots.

mod defaults;

use super::definition::{Fonts, replace};
use super::{CharacterEffect, CharacterValue, Edit, Error, ParagraphValue, Refusal, Result};
use crate::parts::styles::{StyleDefinition, StyleKind, StyleSheet};
use crate::tracked_revision::StyleUsers;
use crate::writer::stylesheet;

const INVALID: Error = Error::Refused(Refusal::InvalidProperty);

/// Changes to one Word paragraph or character style. Absent fields retain
/// their stored values. Style references use stylesheet slot numbers.
#[derive(Debug, Default)]
pub struct StyleUpdate<'a> {
    /// Kind of a new style. Leave absent when editing an existing slot.
    pub create: Option<StyleKind>,
    /// Primary display name.
    pub name: Option<&'a str>,
    /// Optional alternate name for a new style.
    pub alias: Option<&'a str>,
    /// Parent style of the same kind.
    pub based_on: Option<u16>,
    /// Following paragraph style.
    pub next: Option<u16>,
    /// Partner of the opposite kind. Zero clears both sides of a link.
    pub linked: Option<u16>,
    /// Direct character formatting, with fonts already registered. The
    /// last value of a property wins.
    pub character: &'a [CharacterValue<'a>],
    /// Direct paragraph formatting. The last value of a property wins.
    pub paragraph: &'a [ParagraphValue],
}

/// Additional direct settings for [`StyleEdits::stage_with_settings`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum StyleSetting {
    /// Include the style in the quick style gallery.
    QuickFormat(bool),
    /// Hide the style in the simplified style list.
    SemiHidden(bool),
    /// Reveal a hidden style when it is used.
    UnhideWhenUsed(bool),
    /// Restrict application of the style in Word.
    Locked(bool),
    /// Ordering in the styles UI, from 0 to 99.
    Priority(u16),
    /// Inherit the vertical character position from the parent.
    ClearVerticalPosition,
    /// Inherit the paragraph spacing and its rule.
    ClearLineSpacing,
    /// Inherit paragraph direction.
    ClearDirection,
    /// Inherit paragraph grid snapping.
    ClearSnapToGrid,
    /// Inherit shading of the style's own kind.
    ClearShading,
}

fn word(data: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([data[offset], data[offset + 1]])
}

fn put(data: &mut [u8], offset: usize, value: u16) {
    data[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
}

fn link(style: &StyleDefinition) -> Option<u16> {
    style.post_2000.as_ref()?.linked_style
}

impl StyleUpdate<'_> {
    // Check style names and links. The error names the field that would
    // introduce an ambiguous name, invalid relationship or cycle.
    fn check(
        &self,
        sheet: &StyleSheet,
        index: u16,
        names: &[(u16, String)],
    ) -> std::result::Result<StyleKind, &'static str> {
        let existing = sheet.get(index);
        let kind = match (self.create, existing) {
            (Some(kind), None)
                if index == sheet.header().style_count && index < 4093 && self.name.is_some() =>
            {
                kind
            },
            (None, Some(style)) if self.alias.is_none() => style.kind,
            _ => return Err("name"),
        };
        if !matches!(kind, StyleKind::Paragraph | StyleKind::Character) {
            return Err("type");
        }
        if let Some(next) = self.next
            && (kind != StyleKind::Paragraph
                || next != index && sheet.get(next).is_none_or(|s| s.kind != kind))
        {
            return Err("next");
        }
        if let Some(i) = self.linked
            && i != 0
            && (index == 0
                || sheet.get(i).is_none_or(|s| {
                    !matches!(s.kind, StyleKind::Paragraph | StyleKind::Character)
                        || s.kind == kind
                        || link(s).is_some_and(|v| v != index)
                }))
        {
            return Err("linked");
        }
        // A stored reference stays valid even where Word made an odd one.
        let mut parent = self
            .based_on
            .filter(|&i| existing.and_then(|s| s.base_style) != Some(i));
        while let Some(i) = parent {
            let base = sheet.get(i).ok_or("basedOn")?;
            if i == index || base.kind != kind {
                return Err("basedOn");
            }
            parent = base.base_style;
        }
        // The stored length covers the name and its aliases.
        let mut units = existing.map_or(0, |s| {
            let base = usize::from(sheet.header().stdf_size);
            usize::from(word(&s.raw_std, base)).saturating_sub(s.name.encode_utf16().count())
        });
        for (key, name) in [("name", self.name), ("id", self.alias)] {
            let Some(name) = name else { continue };
            if existing.is_some_and(|s| name == s.name) {
                continue;
            }
            units += name.encode_utf16().count() + usize::from(key == "id");
            if name.trim().is_empty()
                || name.contains([',', '\0'])
                || units > 253
                || taken(names, name) && {
                    let lower = name.to_lowercase();
                    existing.is_none_or(|s| s.name.to_lowercase() != lower)
                }
            {
                return Err(key);
            }
        }
        Ok(kind)
    }
}

#[inline(never)]
fn record_names(names: &mut Vec<(u16, String)>, style: &StyleDefinition) {
    for name in std::iter::once(&style.name).chain(&style.aliases) {
        names.push((style.index, name.to_lowercase()));
    }
}

fn taken(names: &[(u16, String)], name: &str) -> bool {
    let name = name.to_lowercase();
    names.iter().any(|(_, used)| *used == name)
}

/// Current definitions and names during a consecutive set of style edits.
/// Only the finished stylesheet is appended to the document.
pub struct StyleEdits<'a> {
    edit: &'a mut Edit,
    sheet: StyleSheet,
    // Names and aliases without case, by slot: Word files can hold
    // several styles of one name.
    names: Vec<(u16, String)>,
    fonts: Fonts,
    changes: usize,
    property: Option<&'static str>,
    users: Option<StyleUsers>,
}

impl Edit {
    pub(crate) fn styles(&mut self) -> Result<StyleEdits<'_>> {
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let mut names = Vec::new();
        for s in sheet.styles().iter().flatten() {
            record_names(&mut names, s);
        }
        let fonts = Fonts::new(self)?;
        Ok(StyleEdits {
            edit: self,
            sheet,
            names,
            fonts,
            changes: 0,
            property: None,
            users: None,
        })
    }
    pub(crate) fn write_style(&mut self, index: u16, change: &StyleUpdate<'_>) -> Result<()> {
        let mut styles = self.styles()?;
        styles.stage(index, change)?;
        styles.finish()
    }
    pub(crate) fn remove_style(&mut self, index: u16) -> Result<()> {
        let mut styles = self.styles()?;
        styles.remove(index)?;
        styles.finish()
    }
}

impl StyleEdits<'_> {
    /// The sheet including earlier successful assignments.
    #[must_use]
    pub fn sheet(&self) -> &StyleSheet {
        &self.sheet
    }

    /// The field responsible for the last staging error, if known.
    #[must_use]
    pub fn property(&self) -> Option<&'static str> {
        self.property
    }

    /// Register a font for use by a later formatting operand.
    ///
    /// # Errors
    /// Refuses a name a font table cannot hold and a full or missing table.
    pub fn register_font(&mut self, name: &str) -> Result<bool> {
        self.fonts.register(name)
    }

    /// Stage a change and report whether the definition changed.
    ///
    /// # Errors
    /// Rejects invalid relationships, conflicting formatting and overflows.
    pub fn stage(&mut self, index: u16, change: &StyleUpdate<'_>) -> Result<bool> {
        self.stage_with_settings(index, change, &[])
    }

    /// Stage formatting and display settings together against the current slot.
    ///
    /// # Errors
    /// Refuses invalid style changes or a priority outside 0 through 99.
    pub fn stage_with_settings(
        &mut self,
        index: u16,
        change: &StyleUpdate<'_>,
        settings: &[StyleSetting],
    ) -> Result<bool> {
        self.stage_style(index, change, None, false, settings)
    }

    /// Whether the stylesheet ASCII face already matches the supplied default.
    #[must_use]
    pub fn has_default_font(&self, name: &str) -> bool {
        self.sheet.default_fonts()[0]
            .is_some_and(|i| self.fonts.font_index(name, Some(i)).ok() == Some(i))
    }

    /// Set the document defaults in parentless paragraph styles and the stylesheet font slots.
    /// A positive line height is in 240ths of a line, a negative height
    /// is a fixed distance in twips (preserving an existing minimum rule).
    ///
    /// # Errors
    /// Refuses unavailable styles, invalid formatting or unregistered fonts.
    pub fn stage_defaults(
        &mut self,
        character: &[CharacterValue<'_>],
        paragraph: &[ParagraphValue],
        line: Option<i16>,
    ) -> Result<bool> {
        use super::ScriptFont;
        let source = self.sheet.default_paragraph_style();
        let current = self.sheet.default_fonts();
        // When ftcBi is omitted the complex-script default follows the
        // ASCII slot. Pin an explicit old face before changing that slot.
        let ascii_changes = character.iter().any(|value| match value {
            CharacterValue::Font(n) => self.fonts.font_index(n, current[0]).ok() != current[0],
            _ => false,
        });
        let mut faces = [None; 4];
        let mut direct = Vec::new();
        for &value in character {
            let (slot, name) = match value {
                CharacterValue::Font(n) => (0, n),
                CharacterValue::ScriptFont(ScriptFont::EastAsian, n) => (1, n),
                CharacterValue::HighAnsiFont(n) => (2, n),
                CharacterValue::ScriptFont(ScriptFont::Complex, n) => (3, n),
                _ => {
                    direct.push(value);
                    continue;
                },
            };
            let ftc = self.fonts.font_index(name, current[slot])?;
            let pin = slot == 3 && self.sheet.stshi_tail().is_empty() && ascii_changes;
            // STSHI owns the default faces. Explicit style operands
            // remain overrides, including those in Normal itself.
            if pin || slot != 3 || self.sheet.stshi_tail().len() >= 2 || current[slot] != Some(ftc)
            {
                faces[slot] = Some(ftc);
            }
        }
        let update = StyleUpdate {
            character: &direct,
            paragraph,
            ..Default::default()
        };
        let sync = faces.iter().any(Option::is_some);
        if faces[3].is_some() && self.sheet.stshi_tail().len() == 1 {
            return Err(INVALID);
        }
        if sync {
            self.admit()?;
        }
        let changed = (!direct.is_empty() || !paragraph.is_empty() || line.is_some())
            && self
                .apply_roots(source, &update, line)
                .inspect_err(|_| self.fonts.discard_pending())?;
        let header = sync && self.sheet.set_default_fonts(faces);
        if header || changed {
            self.changes += 1;
            self.fonts.keep();
        }
        Ok(header || changed)
    }

    fn stage_style(
        &mut self,
        index: u16,
        change: &StyleUpdate<'_>,
        line: Option<i16>,
        defaults: bool,
        settings: &[StyleSetting],
    ) -> Result<bool> {
        self.property = None;
        let sheet = &self.sheet;
        let kind = change.check(sheet, index, &self.names).map_err(|key| {
            self.property = Some(key);
            INVALID
        })?;
        if kind != StyleKind::Paragraph && !change.paragraph.is_empty() {
            return Err(INVALID);
        }
        if (change.character.iter()).any(|v| matches!(v, CharacterValue::Style(_))) {
            return Err(INVALID);
        }
        let original = sheet.get(index);
        let base = usize::from(sheet.header().stdf_size);
        let mut record = if let Some(style) = original {
            style.raw_std.clone()
        } else {
            let mut style = stylesheet::StyleDefinition::new(kind, change.name.ok_or(INVALID)?)
                .with_next_style(index);
            if let Some(alias) = change.alias {
                style = style.with_alias(alias);
            }
            if kind == StyleKind::Paragraph {
                style.property_sets[0].extend(index.to_le_bytes());
            }
            stylesheet::serialize_style(&style, index, base, None).map_err(|_error| INVALID)?
        };
        let mut priority = None;
        let mut clear_pap = Vec::new();
        let mut clear_chp = Vec::new();
        for &setting in settings {
            // [MS-DOC] 2.9.112 GRFSTD. Preserve all unrelated and reserved bits.
            use crate::sprm_operations as op;
            let (mask, on) = match setting {
                StyleSetting::ClearVerticalPosition => {
                    clear_chp.push(op::SPRM_C_ISS);
                    continue;
                },
                StyleSetting::ClearShading if kind == StyleKind::Character => {
                    clear_chp.extend([op::SPRM_C_SHD80, op::SPRM_C_SHD]);
                    continue;
                },
                StyleSetting::ClearShading => {
                    clear_pap.extend([op::SPRM_P_SHD80, op::SPRM_P_SHD]);
                    continue;
                },
                StyleSetting::ClearDirection => {
                    clear_pap
                        .extend_from_slice(crate::parts::pap::ParagraphFlag::RightToLeft.opcodes());
                    continue;
                },
                StyleSetting::ClearLineSpacing => {
                    clear_pap.push(op::SPRM_P_DYA_LINE);
                    continue;
                },
                StyleSetting::ClearSnapToGrid => {
                    clear_pap.push(op::SPRM_P_F_USE_PGSU_SETTINGS);
                    continue;
                },
                StyleSetting::QuickFormat(on) => (0x1000, on),
                StyleSetting::SemiHidden(on) => (0x0100, on),
                StyleSetting::UnhideWhenUsed(on) => (0x0800, on),
                StyleSetting::Locked(on) => (0x0200, on),
                StyleSetting::Priority(n) => {
                    if n > 99 {
                        self.property = Some("uiPriority");
                        return Err(INVALID);
                    }
                    priority = Some(n);
                    continue;
                },
            };
            let flags = word(&record, 8);
            put(
                &mut record,
                8,
                if on { flags | mask } else { flags & !mask },
            );
        }
        if let Some(parent) = change.based_on {
            let info = word(&record, 2);
            put(&mut record, 2, (parent << 4) | (info & 15));
        }
        if let Some(next) = change.next {
            let info = word(&record, 4);
            put(&mut record, 4, (next << 4) | (info & 15));
        }
        let mut offset = base + 4 + 2 * usize::from(word(&record, base));
        if let (Some(style), Some(name)) = (original, change.name)
            && name != style.name
        {
            let units = name.encode_utf16().count();
            let old = style.name.encode_utf16().count();
            let count = usize::from(word(&record, base)) - old + units;
            put(
                &mut record,
                base,
                u16::try_from(count).map_err(|_error| INVALID)?,
            );
            let tail = record.split_off(base + 2 + old * 2);
            record.truncate(base + 2);
            for unit in name.encode_utf16() {
                record.extend_from_slice(&unit.to_le_bytes());
            }
            record.extend_from_slice(&tail);
            offset = base + 4 + count * 2;
        }
        let changing_base = change
            .based_on
            .is_some_and(|i| original.and_then(|s| s.base_style) != Some(i));
        if kind != StyleKind::Paragraph && !clear_pap.is_empty() {
            return Err(INVALID);
        }
        let edit_pap = line.is_some() || !change.paragraph.is_empty() || !clear_pap.is_empty();
        let edit_chp = !change.character.is_empty() || !clear_chp.is_empty();
        if kind == StyleKind::Paragraph && (edit_pap || edit_chp) {
            let mut pap = original
                .and_then(StyleDefinition::paragraph_sprms)
                .unwrap_or_default()
                .to_vec();
            if !clear_pap.is_empty() {
                pap = super::properties::grpprl_without(&pap, &clear_pap)?;
            }
            for &v in change.paragraph {
                let (ops, fragment) = v.style_fragment(&pap)?;
                replace(&mut pap, ops, &fragment, None)?;
            }
            if let Some(height) = line {
                use crate::parts::pap::{LineSpacingType, ParagraphProperties};
                if matches!(height, 0 | i16::MIN) {
                    return Err(INVALID);
                }
                let rule = if height > 0 {
                    LineSpacingType::Multiple
                } else if ParagraphProperties::from_sprm(&pap)
                    .map_err(Error::Invalid)?
                    .line_spacing_type
                    == LineSpacingType::AtLeast
                {
                    LineSpacingType::AtLeast
                } else {
                    LineSpacingType::Exactly
                };
                let (ops, fragment) =
                    ParagraphValue::LineRule(rule).style_fragment_with_line(&pap, Some(height))?;
                replace(&mut pap, ops, &fragment, None)?;
            }
            let mut set = index.to_le_bytes().to_vec();
            set.extend(pap);
            rewrite_set(
                &mut record,
                &mut offset,
                (edit_pap
                    && original.and_then(StyleDefinition::paragraph_sprms) != Some(&set[2..]))
                .then_some(&set),
            )?;
        }
        if edit_chp {
            let start = offset + 2;
            let length = record
                .get(offset..start)
                .map(|b| usize::from(word(b, 0)))
                .ok_or(INVALID)?;
            let mut chp = record.get(start..start + length).ok_or(INVALID)?.to_vec();
            if !clear_chp.is_empty() {
                chp = super::properties::grpprl_without(&chp, &clear_chp)?;
            }
            let parent = change
                .based_on
                .or_else(|| original.and_then(|s| s.base_style));
            for &v in change.character {
                let prop = v.property();
                self.property = Some(prop.wire_name());
                if let CharacterValue::Effect(effect, true) = v {
                    use CharacterEffect as E;
                    let pairs = [E::Strike, E::DoubleStrike, E::Caps, E::SmallCaps];
                    let other = (pairs.iter().position(|e| *e == effect)).map(|at| pairs[at ^ 1]);
                    if let Some(other) = other {
                        if sheet.toggle(&chp, parent, other.opcodes()[0]) {
                            return Err(INVALID);
                        }
                    }
                }
                let Some(fragment) = self.fonts.fragment(&chp, v)? else {
                    continue;
                };
                let ops = prop.opcodes();
                // An existing automatic palette fallback can agree with
                // the new fallback while the RGB operand is still absent.
                // Fonts::fragment already retained equal RGB colours.
                if defaults && matches!(v, CharacterValue::Color(Some(_))) {
                    chp = super::properties::grpprl_without(&chp, ops)?;
                }
                let baseline = (!changing_base
                    && matches!(
                        v,
                        CharacterValue::Bold(_)
                            | CharacterValue::Italic(_)
                            | CharacterValue::ComplexBold(_)
                            | CharacterValue::ComplexItalic(_)
                            | CharacterValue::Effect(..)
                    ))
                .then(|| sheet.toggle(&[], parent, ops[0]));
                replace(&mut chp, ops, &fragment, baseline)?;
            }
            rewrite_set(&mut record, &mut offset, Some(&chp))?;
        }
        let old_link = original.and_then(link);
        if original.is_some_and(|s| {
            record == s.raw_std
                && priority.is_none_or(|n| s.post_2000.as_ref().is_some_and(|p| p.priority == n))
        }) && change.linked.is_none_or(|i| {
            if i == 0 {
                old_link.is_none()
            } else {
                Some(i) == old_link && sheet.get(i).and_then(link) == Some(index)
            }
        }) {
            return Ok(false);
        }
        self.property = None;
        self.admit()?;
        self.property = priority.map(|_| "uiPriority");
        self.sheet
            .stage_record(index, record, change.linked, priority)
            .map_err(Error::Invalid)?;
        self.property = None;
        if change.alias.is_some() {
            self.sheet.mark_identified(index);
        }
        if change.name.is_some()
            && let Some(style) = self.sheet.get(index)
        {
            self.names.retain(|(slot, _)| *slot != index);
            record_names(&mut self.names, style);
        }
        // Multiple root records make up a single default assignment.
        if !defaults {
            self.changes += 1;
            self.fonts.keep();
        }
        Ok(true)
    }

    /// Clear an unused custom style without renumbering the others.
    ///
    /// # Errors
    /// Refuses built-in styles and names the user of a referenced one.
    pub fn remove(&mut self, index: u16) -> Result<()> {
        let refuse = |reason| Err(Error::Refused(Refusal::StyleRemoval(reason)));
        let target = self.sheet.get(index).ok_or(INVALID)?;
        if index < 15
            || target.invariant_id != 0xffe
            || !matches!(target.kind, StyleKind::Paragraph | StyleKind::Character)
        {
            return refuse(
                "only unused custom paragraph or character styles can be removed".to_owned(),
            );
        }
        if let Some(user) = self.sheet.styles().iter().flatten().find(|s| {
            s.index != index
                && (s.base_style == Some(index) || s.next_style == index || link(s) == Some(index))
        }) {
            return refuse(format!("style '{}' uses this style", user.name));
        }
        // Style edits never change the text, so one scan serves the group.
        if self.users.is_none() {
            self.users = Some(self.edit.editor.style_users().map_err(Error::Invalid)?);
        }
        if let Some(user) = self.users.as_ref().and_then(|users| users.of(index)) {
            return refuse(user);
        }
        self.admit()?;
        self.sheet.clear_slot(index);
        self.names.retain(|(slot, _)| *slot != index);
        self.changes += 1;
        Ok(())
    }

    fn admit(&self) -> Result<()> {
        let fonts = usize::from(self.fonts.pending());
        let observed =
            self.edit.changes.len() + self.edit.auxiliary_operations + self.changes + fonts + 1;
        let limit = self.edit.source.transaction_limits.operations;
        if observed > limit {
            return Err(Error::Refused(Refusal::OperationLimit { observed, limit }));
        }
        Ok(())
    }

    /// Publish all staged definitions as one STSH.
    ///
    /// # Errors
    /// Refuses a malformed or protected document.
    pub fn finish(self) -> Result<()> {
        if self.changes != 0 {
            self.fonts.publish(self.edit)?;
            let source = self
                .edit
                .editor
                .table_slice(1)
                .map_err(Error::Invalid)?
                .ok_or(INVALID)?;
            let data = self.sheet.encode_records(source);
            self.edit
                .editor
                .publish_styles(&data)
                .map_err(Error::Invalid)?;
            self.edit.auxiliary_changed = true;
            self.edit.auxiliary_operations += self.changes;
        }
        Ok(())
    }
}

fn rewrite_set(record: &mut Vec<u8>, offset: &mut usize, replacement: Option<&[u8]>) -> Result<()> {
    let start = *offset;
    let size = record
        .get(start..start + 2)
        .map(|b| usize::from(word(b, 0)))
        .ok_or(INVALID)?;
    let end = start + 2 + size;
    let current = record.get(start + 2..end).ok_or(INVALID)?;
    *offset = (end + size % 2).min(record.len());
    if let Some(set) = replacement
        && set != current
    {
        let mut bytes = Vec::new();
        stylesheet::append_inner_upx(&mut bytes, set).map_err(|_error| INVALID)?;
        record.splice(start..*offset, bytes.iter().copied());
        *offset = start + bytes.len();
    }
    Ok(())
}
