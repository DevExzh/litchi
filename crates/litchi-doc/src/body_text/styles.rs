//! Edit current formatting inside an LPStd, retaining the source header,
//! unknown modifiers, original revision sets and unused style slots.

use super::{CharacterEffect, CharacterValue, Edit, Error, ParagraphValue, Refusal, Result};
use crate::parts::fonts::{FIB_INDEX, FontTable, MAX_FONTS};
use crate::parts::styles::{StyleDefinition, StyleKind, StyleSheet};
use crate::sprm::Grpprl;
use crate::tracked_revision::StyleUsers;
use crate::writer::font_table::FontDefinition;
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
        let mut units = existing.map_or(0, |s| {
            s.aliases
                .iter()
                .map(|a| a.encode_utf16().count() + 1)
                .sum::<usize>()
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

// Compare all compatibility operands as well as the current one. Word
// often writes only one of the pair. A relative toggle must become
// absolute when the caller also changes its baseline.
fn replace(
    group: &mut Vec<u8>,
    ops: &[u16],
    fragment: &[u8],
    baseline: Option<bool>,
) -> Result<()> {
    let incoming = Grpprl::parse(fragment).map_err(|_error| INVALID)?;
    let existing = Grpprl::parse(group).map_err(|_error| INVALID)?;
    let mut found = false;
    let mut same = true;
    for s in existing.iter().filter(|s| ops.contains(&s.opcode)) {
        let value = s.operand_bytes();
        found = true;
        same &= incoming.iter().any(|n| {
            n.opcode == s.opcode
                && (n.operand_bytes() == value
                    || baseline.is_some_and(|base| match value {
                        [0x80] => n.operand_byte() == Some(u8::from(base)),
                        [0x81] => n.operand_byte() == Some(u8::from(!base)),
                        _ => false,
                    }))
        });
    }
    if ops
        == [
            crate::sprm_operations::SPRM_C_RG_FTC0,
            crate::sprm_operations::SPRM_C_RG_FTC2,
        ]
    {
        same &= ops
            .iter()
            .all(|op| existing.iter().any(|s| s.opcode == *op));
    }
    if found && same {
        return Ok(());
    }
    let mut output = super::properties::grpprl_without(group, ops)?;
    // Insert in Word's property order without sorting or rewriting
    // unrelated operands, including unknown ones.
    for item in incoming.iter() {
        let pos = Grpprl::parse(&output)
            .map_err(|_error| INVALID)?
            .iter()
            .find(|s| s.opcode & 0x1ff > item.opcode & 0x1ff)
            .map_or(output.len(), |s| s.offset);
        output.splice(
            pos..pos,
            fragment[item.offset..item.offset + item.size]
                .iter()
                .copied(),
        );
    }
    *group = output;
    Ok(())
}

/// Current definitions and names during a consecutive set of style edits.
/// Only the finished stylesheet is appended to the document.
pub struct StyleEdits<'a> {
    edit: &'a mut Edit,
    sheet: StyleSheet,
    // Names and aliases without case, by slot: Word files can hold
    // several styles of one name.
    names: Vec<(u16, String)>,
    // The names of the font table, then those of new fonts. Only fonts
    // that a staged style needs are published.
    fonts: Vec<String>,
    stored_fonts: usize,
    needed_fonts: usize,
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
        let fonts = match self.editor.table_slice(FIB_INDEX).map_err(Error::Invalid)? {
            Some(bytes) => (FontTable::parse(bytes).map_err(Error::Invalid)?.iter())
                .map(|font| font.name().to_owned())
                .collect(),
            None => Vec::new(),
        };
        Ok(StyleEdits {
            edit: self,
            sheet,
            names,
            stored_fonts: fonts.len(),
            needed_fonts: fonts.len(),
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
        if self.fonts.iter().any(|font| font == name) {
            return Ok(false);
        }
        if self.stored_fonts == 0 {
            return Err(Error::Refused(Refusal::FontNotFound));
        }
        if self.fonts.len() >= MAX_FONTS || FontDefinition::plain(name).encode().is_none() {
            return Err(Error::Refused(Refusal::InvalidProperty));
        }
        self.fonts.push(name.to_owned());
        Ok(true)
    }

    /// Stage a change and report whether the definition changed.
    ///
    /// # Errors
    /// Rejects invalid relationships, conflicting formatting and overflows.
    pub fn stage(&mut self, index: u16, change: &StyleUpdate<'_>) -> Result<bool> {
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
        if kind == StyleKind::Paragraph
            && (!change.paragraph.is_empty() || !change.character.is_empty())
        {
            let mut pap = original
                .and_then(StyleDefinition::paragraph_sprms)
                .unwrap_or_default()
                .to_vec();
            for &v in change.paragraph {
                let (ops, fragment) = v.style_fragment(&pap)?;
                replace(&mut pap, ops, &fragment, None)?;
            }
            let mut set = index.to_le_bytes().to_vec();
            set.extend(pap);
            rewrite_set(
                &mut record,
                &mut offset,
                (!change.paragraph.is_empty()
                    && original.and_then(StyleDefinition::paragraph_sprms) != Some(&set[2..]))
                .then_some(&set),
            )?;
        }
        if !change.character.is_empty() {
            let start = offset + 2;
            let length = record
                .get(offset..start)
                .map(|b| usize::from(word(b, 0)))
                .ok_or(INVALID)?;
            let mut chp = record.get(start..start + length).ok_or(INVALID)?.to_vec();
            let parent = change
                .based_on
                .or_else(|| original.and_then(|s| s.base_style));
            for &v in change.character {
                // Word pairs the RGB value with its nearest palette entry, and
                // older files hold only the entry. Keep either form.
                if let CharacterValue::Color(Some(rgb)) = v
                    && crate::parts::chp::CharacterProperties::from_sprm(&chp)
                        .is_ok_and(|current| current.color == Some(rgb.into()))
                {
                    continue;
                }
                let prop = v.property();
                self.property = Some(prop.wire_name());
                if let CharacterValue::Effect(effect, true) = v {
                    use CharacterEffect as E;
                    let other = match effect {
                        E::Strike => Some(E::DoubleStrike),
                        E::DoubleStrike => Some(E::Strike),
                        E::Caps => Some(E::SmallCaps),
                        E::SmallCaps => Some(E::Caps),
                        _ => None,
                    };
                    if let Some(other) = other {
                        if sheet.toggle(&chp, parent, other.opcodes()[0]) {
                            return Err(INVALID);
                        }
                    }
                }
                let mut fragment = if let CharacterValue::Font(name)
                | CharacterValue::ScriptFont(_, name)
                | CharacterValue::HighAnsiFont(name) = v
                {
                    let first = (self.fonts.iter().position(|font| font == name))
                        .and_then(|index| u16::try_from(index).ok())
                        .ok_or(Error::Refused(Refusal::FontNotFound))?;
                    let current = Grpprl::parse(&chp).map_err(|_error| INVALID)?;
                    let mut fragment = Vec::new();
                    for op in prop.opcodes() {
                        // Several entries can have the same name.
                        let ftc = (current.iter().find(|s| s.opcode == *op))
                            .and_then(|s| s.operand_word())
                            .filter(|&i| self.fonts.get(usize::from(i)).is_some_and(|f| f == name))
                            .unwrap_or(first);
                        fragment.extend_from_slice(&op.to_le_bytes());
                        fragment.extend_from_slice(&ftc.to_le_bytes());
                    }
                    fragment
                } else {
                    self.edit.character_value_fragment(v)?
                };
                if matches!(v, CharacterValue::Color(_)) {
                    let [lo, hi] = crate::sprm_operations::SPRM_C_ICO.to_le_bytes();
                    if !fragment.starts_with(&[lo, hi]) {
                        let mut paired = vec![lo, hi, 0];
                        paired.extend_from_slice(&fragment);
                        fragment = paired;
                    }
                }
                crate::parts::styles::validate_character_style_sprms(&fragment, false)
                    .map_err(Error::Invalid)?;
                let ops = prop.opcodes();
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
        if original.is_some_and(|s| record == s.raw_std)
            && change.linked.is_none_or(|i| {
                if i == 0 {
                    old_link.is_none()
                } else {
                    Some(i) == old_link && sheet.get(i).and_then(link) == Some(index)
                }
            })
        {
            return Ok(false);
        }
        self.property = None;
        self.admit()?;
        self.sheet
            .stage_record(index, record, change.linked)
            .map_err(Error::Invalid)?;
        if let (Some(name), Some(alias)) = (change.name, change.alias) {
            // The id of a built-in style differs from the id of a user style
            // of that name only in case.
            let lower = |s: &str| s.to_lowercase().replace(|c: char| !c.is_alphanumeric(), "");
            if lower(name) == lower(alias) {
                self.sheet.mark_identified(index);
            }
        }
        if change.name.is_some()
            && let Some(style) = self.sheet.get(index)
        {
            self.names.retain(|(slot, _)| *slot != index);
            record_names(&mut self.names, style);
        }
        self.changes += 1;
        self.needed_fonts = self.fonts.len();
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
        let fonts = usize::from(self.fonts.len() > self.stored_fonts);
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
            let fonts = (self.fonts[self.stored_fonts..self.needed_fonts].iter())
                .map(String::as_str)
                .collect::<Vec<_>>();
            self.edit.register_fonts(&fonts, &mut 0)?;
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
