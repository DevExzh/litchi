//! Edit current formatting inside an LPStd, retaining the source header,
//! unknown modifiers, original revision sets and unused style slots.

use super::{CharacterValue, Edit, Error, ParagraphValue, Refusal, Result};
use crate::parts::styles::{StyleDefinition, StyleKind, StyleSheet};
use crate::sprm::Grpprl;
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
    /// Partner of the opposite kind.
    pub linked: Option<u16>,
    /// Direct character formatting, with fonts already registered.
    pub character: &'a [CharacterValue<'a>],
    /// Direct paragraph formatting.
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
    /// Check style names and links against a parsed stylesheet.
    ///
    /// # Errors
    ///
    /// Returns the name of the field that would introduce an ambiguous
    /// name, invalid relationship or inheritance cycle.
    pub fn validate_references(
        &self,
        sheet: &StyleSheet,
        index: u16,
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
            && (i == 0
                || index == 0
                || sheet.get(i).is_none_or(|s| {
                    !matches!(s.kind, StyleKind::Paragraph | StyleKind::Character)
                        || s.kind == kind
                        || link(s).is_some_and(|v| v != index)
                }))
        {
            return Err("linked");
        }
        let mut parent = self.based_on;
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
                || sheet.styles().iter().flatten().any(|s| {
                    (s.index != index && s.name.eq_ignore_ascii_case(name))
                        || s.aliases.iter().any(|a| a.eq_ignore_ascii_case(name))
                })
            {
                return Err(key);
            }
        }
        Ok(kind)
    }
}

// Compare all compatibility operands as well as the current one. Word
// often writes only one of the pair. A relative toggle must become
// absolute when the caller also changes its baseline.
fn replace(group: &mut Vec<u8>, ops: &[u16], fragment: &[u8], changing_base: bool) -> Result<()> {
    let incoming = Grpprl::parse(fragment).map_err(|_error| INVALID)?;
    let existing = Grpprl::parse(group).map_err(|_error| INVALID)?;
    let mut found = false;
    let mut same = true;
    for s in existing.iter().filter(|s| ops.contains(&s.opcode)) {
        let value = s.operand_bytes();
        // Word stores automatic as the palette fallback for an RGB
        // colour outside the Word 97 palette. Only the RGB record can
        // establish equality in that case.
        if s.opcode == crate::sprm_operations::SPRM_C_ICO
            && value == [0]
            && fragment.get(2) == Some(&0)
            && incoming
                .iter()
                .any(|n| n.opcode == crate::sprm_operations::SPRM_C_CV)
        {
            continue;
        }
        found = true;
        let relative = !changing_base && s.opcode >> 13 == 0;
        same &= incoming.iter().any(|n| {
            n.opcode == s.opcode
                && (n.operand_bytes() == value
                    || relative
                        && matches!((value, n.operand_bytes()), ([0x81], [1]) | ([0x80], [0])))
        });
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

impl Edit {
    pub(crate) fn write_style(&mut self, index: u16, change: &StyleUpdate<'_>) -> Result<()> {
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let kind = change
            .validate_references(&sheet, index)
            .map_err(|_key| INVALID)?;
        if kind != StyleKind::Paragraph && !change.paragraph.is_empty() {
            return Err(INVALID);
        }
        for (i, v) in change.character.iter().enumerate() {
            if matches!(v, CharacterValue::Style(_))
                || change.character[..i].iter().any(|u| {
                    u.property()
                        .opcodes()
                        .iter()
                        .any(|op| v.property().opcodes().contains(op))
                })
            {
                return Err(INVALID);
            }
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
            record.splice(
                base + 2..base + 2 + old * 2,
                name.encode_utf16().flat_map(u16::to_le_bytes),
            );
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
            for (i, &v) in change.paragraph.iter().enumerate() {
                if change.paragraph[..i]
                    .iter()
                    .any(|p| p.opcodes() == v.opcodes())
                {
                    return Err(INVALID);
                }
                let (ops, fragment) = v.style_fragment(&pap)?;
                replace(&mut pap, ops, &fragment, false)?;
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
            for &v in change.character {
                let mut fragment = self.character_value_fragment(v)?;
                if matches!(v, CharacterValue::Color(_)) {
                    let [lo, hi] = crate::sprm_operations::SPRM_C_ICO.to_le_bytes();
                    if !fragment.starts_with(&[lo, hi]) {
                        fragment.splice(..0, [lo, hi, 0]);
                    }
                }
                crate::parts::styles::validate_character_style_sprms(&fragment, false)
                    .map_err(Error::Invalid)?;
                replace(&mut chp, v.property().opcodes(), &fragment, changing_base)?;
            }
            rewrite_set(&mut record, &mut offset, Some(&chp))?;
        }
        let old_link = original.and_then(link);
        if original.is_some_and(|s| record == s.raw_std)
            && change
                .linked
                .is_none_or(|i| Some(i) == old_link && sheet.get(i).and_then(link) == Some(index))
        {
            return Ok(());
        }
        let source = self
            .editor
            .table_slice(1)
            .map_err(Error::Invalid)?
            .ok_or(INVALID)?;
        let mut data = source[..2 + usize::from(word(source, 0))].to_vec();
        let count = sheet.header().style_count + u16::from(original.is_none());
        put(&mut data, 2, count);
        let promote = change.linked.is_some() && base == 10;
        if promote {
            put(&mut data, 4, 18);
        }
        for i in 0..count {
            let style = sheet.get(i);
            let bytes = if i == index {
                &record[..]
            } else if let Some(s) = style {
                &s.raw_std
            } else {
                data.extend([0, 0]);
                continue;
            };
            let len = bytes.len() + if promote { 8 } else { 0 };
            data.extend(i16::try_from(len).map_err(|_error| INVALID)?.to_le_bytes());
            let start = data.len();
            data.extend(&bytes[..10]);
            if promote {
                data.extend([0; 8]);
            }
            data.extend(&bytes[10..]);
            put(
                &mut data,
                start + 6,
                u16::try_from(len).map_err(|_error| INVALID)?,
            );
            if let Some(other) = change.linked {
                let target = if i == index {
                    other
                } else if i == other {
                    index
                } else if Some(i) == old_link && style.and_then(link) == Some(index) {
                    0
                } else {
                    word(&data, start + 10) & 0xfff
                };
                let info = word(&data, start + 10);
                put(&mut data, start + 10, (info & 0xf000) | target);
            }
            if len % 2 != 0 {
                data.push(style.and_then(|s| s.outer_padding).unwrap_or(0));
            }
        }
        self.ensure_operation_capacity()?;
        self.editor.publish_styles(&data).map_err(Error::Invalid)?;
        self.auxiliary_changed = true;
        self.auxiliary_operations += 1;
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

impl Edit {
    pub(crate) fn remove_style(&mut self, index: u16) -> Result<()> {
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let target = sheet.get(index).ok_or(INVALID)?;
        if index < 15
            || target.invariant_id != 0xffe
            || !matches!(target.kind, StyleKind::Paragraph | StyleKind::Character)
        {
            return Err(INVALID);
        }
        if let Some(user) = sheet.styles().iter().flatten().find(|s| {
            s.index != index
                && (s.base_style == Some(index) || s.next_style == index || link(s) == Some(index))
        }) {
            return Err(Error::Invalid(crate::package::Error::InvalidFormat(
                format!("style '{}' uses this style", user.name),
            )));
        }
        self.editor
            .check_style_users(index)
            .map_err(Error::Invalid)?;
        let source = self
            .editor
            .table_slice(1)
            .map_err(Error::Invalid)?
            .ok_or(INVALID)?;
        let mut data = source.to_vec();
        let mut offset = 2 + usize::from(word(source, 0));
        for slot in &sheet.styles()[..usize::from(index)] {
            offset += 2 + slot
                .as_ref()
                .map_or(0, |s| s.raw_std.len().next_multiple_of(2));
        }
        put(&mut data, offset, 0);
        data.drain(offset + 2..offset + 2 + target.raw_std.len().next_multiple_of(2));
        self.ensure_operation_capacity()?;
        self.editor.publish_styles(&data).map_err(Error::Invalid)?;
        self.auxiliary_changed = true;
        self.auxiliary_operations += 1;
        Ok(())
    }
}
