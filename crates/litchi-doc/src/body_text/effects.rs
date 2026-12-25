//! Script-independent character effects on ordinary body runs.

use super::{
    CharacterValueProperty, Edit, Error, Refusal, Result, SourceSpan, TextTarget, properties,
};
use crate::CpRange;
use crate::parts::chp::{CharacterProperties, HighlightColor};
use crate::parts::pap::ParagraphProperties;
use crate::parts::paragraph_extractor::cascade_character_properties_with_table;
use crate::parts::styles::{StyleKind, StyleSheet};
use crate::sprm::Grpprl;
use crate::sprm_operations as op;

/// A character effect shared by all scripts in a DOC run.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[non_exhaustive]
pub enum CharacterEffect {
    /// Single strikethrough.
    Strike,
    /// Double strikethrough.
    DoubleStrike,
    /// All capitals.
    Caps,
    /// Small capitals.
    SmallCaps,
    /// Hidden text.
    Vanish,
    /// Outlined glyphs.
    Outline,
    /// Shadowed glyphs.
    Shadow,
    /// Raised relief.
    Emboss,
    /// Engraved relief.
    Imprint,
}

impl CharacterEffect {
    /// Property name used by the body transaction.
    #[must_use]
    pub const fn wire_name(self) -> &'static str {
        match self {
            Self::Strike => "strike",
            Self::DoubleStrike => "dstrike",
            Self::Caps => "caps",
            Self::SmallCaps => "smallcaps",
            Self::Vanish => "vanish",
            Self::Outline => "outline",
            Self::Shadow => "shadow",
            Self::Emboss => "emboss",
            Self::Imprint => "imprint",
        }
    }

    pub(crate) const fn opcodes(self) -> &'static [u16] {
        match self {
            Self::Strike => &[op::SPRM_C_F_STRIKE],
            Self::DoubleStrike => &[op::SPRM_C_F_D_STRIKE],
            Self::Caps => &[op::SPRM_C_F_CAPS],
            Self::SmallCaps => &[op::SPRM_C_F_SMALL_CAPS],
            Self::Vanish => &[op::SPRM_C_F_VANISH],
            Self::Outline => &[op::SPRM_C_F_OUTLINE],
            Self::Shadow => &[op::SPRM_C_F_SHADOW],
            Self::Emboss => &[op::SPRM_C_F_EMBOSS],
            Self::Imprint => &[op::SPRM_C_F_IMPRINT],
        }
    }

    /// The effect's value, including an explicit off setting.
    #[must_use]
    pub fn value(self, p: &CharacterProperties) -> Option<bool> {
        match self {
            Self::Strike => p.is_strikethrough,
            Self::DoubleStrike => p.is_double_strikethrough,
            Self::Caps => p.is_all_caps,
            Self::SmallCaps => p.is_small_caps,
            Self::Vanish => p.is_vanish.or(p.is_hidden),
            Self::Outline => p.is_outline,
            Self::Shadow => p.is_shadow,
            Self::Emboss => p.is_emboss,
            Self::Imprint => p.is_imprint,
        }
    }

    fn conflicts(self, p: &CharacterProperties) -> bool {
        let enabled = |effect: Self| effect.value(p) == Some(true);
        match self {
            Self::Strike => enabled(Self::DoubleStrike),
            Self::DoubleStrike => enabled(Self::Strike),
            Self::Caps => enabled(Self::SmallCaps),
            Self::SmallCaps => enabled(Self::Caps),
            Self::Vanish => false,
            Self::Outline | Self::Shadow => enabled(Self::Emboss) || enabled(Self::Imprint),
            Self::Emboss => {
                enabled(Self::Imprint) || enabled(Self::Outline) || enabled(Self::Shadow)
            },
            Self::Imprint => {
                enabled(Self::Emboss) || enabled(Self::Outline) || enabled(Self::Shadow)
            },
        }
    }
}

const EFFECTS: [CharacterEffect; 9] = [
    CharacterEffect::Strike,
    CharacterEffect::DoubleStrike,
    CharacterEffect::Caps,
    CharacterEffect::SmallCaps,
    CharacterEffect::Vanish,
    CharacterEffect::Outline,
    CharacterEffect::Shadow,
    CharacterEffect::Emboss,
    CharacterEffect::Imprint,
];

fn dependency() -> Error {
    Error::Refused(Refusal::FormattingDependency)
}

/// [MS-DOC] 2.9.327. The last two operands refer to the applied style,
/// even if another direct modifier for this property precedes this one.
fn toggle(value: u8, baseline: bool) -> Result<bool> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        0x80 => Ok(baseline),
        0x81 => Ok(!baseline),
        _ => Err(dependency()),
    }
}

#[derive(Clone, Copy, Default)]
struct Effects {
    flags: [bool; EFFECTS.len()],
    highlight: u8,
    inserted: Option<bool>,
    deleted: Option<bool>,
    ambiguous: bool,
}

impl Effects {
    fn style(sheet: &StyleSheet, index: u16, kind: StyleKind, mut inherited: Self) -> Result<Self> {
        use crate::{Defect, StyleDefect};
        let report = sheet.tolerance_report();
        let style = sheet.get(index).ok_or_else(dependency)?;
        for style in sheet.style_chain(style) {
            // Repaired parent links and truncated property sets cannot
            // supply a known baseline for a relative assignment.
            if style.kind != kind
                || style.revision.is_some()
                || report.unrecorded() != 0
                || report.defects().iter().any(|repair| {
                    repair.context == u32::from(style.index)
                        && matches!(
                            repair.defect,
                            Defect::Style(
                                StyleDefect::BaseStyle
                                    | StyleDefect::TruncatedPropertySet
                                    | StyleDefect::PropertyCount
                                    | StyleDefect::ForeignSprm
                            )
                        )
                })
            {
                return Err(dependency());
            }
            if let Some(group) = style.character_properties() {
                inherited = inherited.apply(group, None)?;
            }
        }
        Ok(inherited)
    }

    fn apply(self, group: &[u8], sheet: Option<&StyleSheet>) -> Result<Self> {
        let mut baseline = self;
        let mut current = self;
        let mut relief_enabled = false;
        let mut switched = false;
        let mut positions = [None; EFFECTS.len()];
        for sprm in Grpprl::parse(group)
            .map_err(|_malformed| dependency())?
            .iter()
        {
            let operand = || sprm.operand_byte().ok_or_else(dependency);
            match sprm.opcode {
                op::SPRM_C_ISTD => {
                    // [MS-DOC] 2.6.1. Each switch starts again from the
                    // paragraph style. Highlight and revision marks survive.
                    baseline = Self::style(
                        sheet.ok_or_else(dependency)?,
                        sprm.operand_word().ok_or_else(dependency)?,
                        StyleKind::Character,
                        self,
                    )?;
                    // Importers can preserve earlier direct effects across
                    // a switch or ignore a second switch. An edit may remove
                    // a masked modifier, but must not leave these ambiguities.
                    // An effect that is off on both sides is off either way.
                    let masked = (0..EFFECTS.len()).any(|index| {
                        positions[index].is_some()
                            && (current.flags[index] || baseline.flags[index])
                    });
                    current.ambiguous |= baseline.ambiguous || switched || masked;
                    switched = true;
                    current.flags = baseline.flags;
                },
                op::SPRM_C_F_RMARK | op::SPRM_C_F_RMARK_DEL if sheet.is_none() => {
                    return Err(Error::Refused(Refusal::TrackedText));
                },
                op::SPRM_C_F_RMARK => {
                    current.inserted = Some(toggle(operand()?, baseline.inserted.unwrap_or(false))?)
                },
                op::SPRM_C_F_RMARK_DEL => {
                    current.deleted = Some(toggle(operand()?, baseline.deleted.unwrap_or(false))?)
                },
                op::SPRM_C_WALL
                | op::SPRM_C_PROP_RMARK90
                | op::SPRM_C_PROP_RMARK_CURRENT
                | op::SPRM_C_DISP_FLD_RMARK => return Err(Error::Refused(Refusal::TrackedText)),
                op::SPRM_C_DEFAULT
                | op::SPRM_C_PLAIN
                | op::SPRM_C_MAJORITY
                | op::SPRM_C_MAJORITY50
                | op::SPRM_C_ISTD_PERMUTE
                | op::SPRM_C_CNF => return Err(dependency()),
                op::SPRM_C_ICO_HIGHLIGHT => {
                    current.highlight = operand()?;
                    if sheet.is_none() || current.highlight > 16 {
                        return Err(dependency());
                    }
                },
                opcode => {
                    if let Some(effect) = EFFECTS.into_iter().find(|e| e.opcodes()[0] == opcode) {
                        let index = effect as usize;
                        let value = operand()?;
                        positions[index] = Some(sprm.offset);
                        // A style-relative operand in a style can be read
                        // as a literal on even over a disabled parent. Keep
                        // this ambiguity through descendants and switches.
                        if sheet.is_none() && value >= 0x80 {
                            current.ambiguous = true;
                        }
                        // Some importers toggle relief on encountering its
                        // modifier, even for literal operands. Do not publish
                        // layered relief settings whose readers disagree.
                        if matches!(effect, CharacterEffect::Emboss | CharacterEffect::Imprint) {
                            current.ambiguous |= relief_enabled
                                || baseline.flags[CharacterEffect::Emboss as usize]
                                || baseline.flags[CharacterEffect::Imprint as usize];
                            relief_enabled = value != 0;
                        }
                        current.flags[index] = toggle(value, baseline.flags[index])?;
                    } else if op::get_sprm_type(opcode) == 2
                        // The reader dispatches on ispmd. An unrecognized
                        // encoding of one of these operations is ambiguous.
                        && matches!(
                            op::get_sprm_operation(opcode),
                            0 | 1 | 0x0c | 0x30..=0x33 | 0x37..=0x3c | 0x47
                                | 0x4c | 0x53 | 0x54 | 0x57 | 0x58 | 0x62 | 0x83 | 0x89
                        )
                    {
                        return Err(dependency());
                    }
                },
            }
        }
        // Writer treats the two members as one setting. A trailing off
        // can cancel an enabled member, including one supplied by a style.
        for (left, right) in PAIRS {
            let (a, b) = (left as usize, right as usize);
            if (current.flags[a] && positions[a] < positions[b])
                || (current.flags[b] && positions[b] < positions[a])
            {
                current.ambiguous = true;
            }
        }
        if current.inserted == Some(true) || current.deleted == Some(true) {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        // An explicit off marker still opens a revision in LibreOffice.
        if current.inserted.is_some() || current.deleted.is_some() {
            return Err(Error::Refused(Refusal::AmbiguousReviewRanges));
        }
        Ok(current)
    }

    fn value(self, property: CharacterValueProperty) -> Result<u8> {
        match property {
            CharacterValueProperty::Effect(effect) => Ok(u8::from(self.flags[effect as usize])),
            CharacterValueProperty::Highlight => Ok(self.highlight),
            _ => Err(dependency()),
        }
    }

    fn verify(self, projection: &CharacterProperties) -> Result<()> {
        if self.ambiguous
            || EFFECTS.iter().any(|&effect| {
                let enabled = effect.value(projection).unwrap_or(false);
                self.flags[effect as usize] != enabled || (enabled && effect.conflicts(projection))
            })
            || self.highlight
                != projection
                    .highlight
                    .unwrap_or(HighlightColor::None)
                    .wire_code()
            || projection.is_revision_inserted == Some(true)
            || projection.is_revision_deleted == Some(true)
        {
            return Err(dependency());
        }
        Ok(())
    }
}

/// Compare both the file-format result and the public reader's projection.
/// Refuse when either would contradict the requested value.
fn verify_group(
    sheet: &StyleSheet,
    style: u16,
    direct: &[u8],
    property: CharacterValueProperty,
    value: u8,
) -> Result<()> {
    let state = Effects::style(sheet, style, StyleKind::Paragraph, Effects::default())?
        .apply(direct, Some(sheet))?;
    if state.value(property)? != value {
        return Err(dependency());
    }
    let baseline = sheet
        .resolve_paragraph_style_sprms(style)
        .map_err(Error::Invalid)?
        .2;
    let projected = cascade_character_properties_with_table(
        Some(sheet),
        &[],
        &baseline,
        &CharacterProperties::default(),
        direct,
    )
    .map_err(Error::Invalid)?;
    state.verify(&projected)
}

fn paragraph_style(sheet: &StyleSheet, papx: &[u8]) -> Result<u16> {
    let index = properties::papx_style(papx)?;
    let direct = properties::papx_body_without(&papx[2..], &[])?;
    if Grpprl::parse(&direct)
        .map_err(|_malformed| dependency())?
        .iter()
        .any(|s| {
            matches!(
                s.opcode,
                op::SPRM_P_ISTD_PERMUTE
                    | op::SPRM_P_ISTD_LIST_PERMUTE
                    | op::SPRM_P_HUGE_PAPX
                    | op::SPRM_P_WALL
            )
        })
    {
        return Err(dependency());
    }
    let pap = ParagraphProperties::cascade_styles(
        Some(index),
        &direct,
        sheet,
        &mut crate::ToleranceReport::default(),
    )
    .map_err(Error::Invalid)?;
    if pap.locked || pap.in_table || pap.table_nesting_level != 0 || pap.style_index != Some(index)
    {
        return Err(dependency());
    }
    Ok(index)
}

fn relief(property: CharacterValueProperty) -> bool {
    matches!(
        property,
        CharacterValueProperty::Effect(CharacterEffect::Emboss | CharacterEffect::Imprint)
    )
}

// A removed direct relief modifier restores an enabled inherited effect.
fn requested(property: CharacterValueProperty, fragment: &[u8]) -> Result<u8> {
    match fragment {
        [] if relief(property) => Ok(1),
        [_, _, value] => Ok(*value),
        _ => Err(dependency()),
    }
}

const PAIRS: [(CharacterEffect, CharacterEffect); 3] = [
    (CharacterEffect::Caps, CharacterEffect::SmallCaps),
    (CharacterEffect::Strike, CharacterEffect::DoubleStrike),
    (CharacterEffect::Emboss, CharacterEffect::Imprint),
];

/// Insert a literal off before a surviving enabled partner. Never cross
/// a character-style switch or change the partner's operand. Use the same
/// operation for checking the candidate and writing its CHPX.
pub(crate) fn insert_character_fragment(
    retained: &mut Vec<u8>,
    fragment: &[u8],
) -> crate::package::Result<()> {
    let partner = match fragment {
        &[lo, hi, 0] => {
            let opcode = u16::from_le_bytes([lo, hi]);
            PAIRS.into_iter().find_map(|(a, b)| {
                if a.opcodes()[0] == opcode {
                    Some(b.opcodes()[0])
                } else if b.opcodes()[0] == opcode {
                    Some(a.opcodes()[0])
                } else {
                    None
                }
            })
        },
        _ => None,
    };
    let mut before = None;
    if let Some(other) = partner {
        for sprm in Grpprl::parse(retained)?.iter() {
            if sprm.opcode == op::SPRM_C_ISTD {
                before = None;
            } else if sprm.opcode == other {
                before = (sprm.operand_byte() == Some(1)).then_some(sprm.offset);
            }
        }
    }
    if let Some(offset) = before {
        retained.splice(offset..offset, fragment.iter().copied());
    } else {
        retained.extend_from_slice(fragment);
    }
    Ok(())
}

#[derive(Clone, Copy)]
pub(super) struct Request {
    value: u8,
    explicit_off: bool,
}

impl Request {
    fn satisfied(self, direct: &[u8], property: CharacterValueProperty) -> Result<bool> {
        if !self.explicit_off {
            return Ok(true);
        }
        let mut literal = false;
        for sprm in Grpprl::parse(direct)
            .map_err(|_malformed| dependency())?
            .iter()
        {
            if sprm.opcode == op::SPRM_C_ISTD {
                literal = false;
            } else if sprm.opcode == property.opcodes()[0] {
                literal = sprm.operand_byte() == Some(0);
            }
        }
        Ok(literal)
    }
}

/// Requests follow the same absolute main-story CPs as the editor's PLCs.
/// A request may be a byte no-op, so the reversible change list alone
/// cannot say which ranges must still be checked at publication.
#[derive(Clone, Default)]
pub(crate) struct PendingEffects {
    requests: std::collections::BTreeMap<(CpRange, CharacterValueProperty), Request>,
    lost: bool,
}

impl PendingEffects {
    /// The physical splice already shifts requests outside the replacement.
    /// Only overlapping requests need a map of the unchanged words inside it.
    pub(super) fn remap_replacement(
        &self,
        span: &SourceSpan,
        replacement: &str,
    ) -> Result<Option<Self>> {
        if !self
            .requests
            .keys()
            .any(|(range, _)| range.start < span.end_cp && span.start_cp < range.end)
        {
            return Ok(None);
        }
        let mut mapped = self.clone();
        let changes = super::segments::splices(span.start_cp, &span.text, replacement)?;
        for change in changes.into_iter().rev() {
            let added = u32::try_from(change.text.encode_utf16().count())
                .map_err(|_overflow| super::cp_overflow())?;
            mapped.splice(change.cps.start, change.cps.end, added);
        }
        Ok(Some(mapped))
    }

    /// An insertion at the start precedes the requested characters. At
    /// the end it follows them. Never transfer an obligation to new text
    /// just because it occupies the old CPs, even for equal-width edits.
    pub(crate) fn splice(&mut self, start: u32, end: u32, added: u32) {
        if self.lost || self.requests.keys().all(|(range, _)| range.end <= start) {
            return;
        }
        let Some(new_end) = start.checked_add(added) else {
            self.lost = true;
            return;
        };
        for ((range, property), request) in std::mem::take(&mut self.requests) {
            let mapped = if range.end <= start {
                range
            } else if range.start >= end {
                let Some(mapped) = translate(range, end, new_end) else {
                    self.lost = true;
                    return;
                };
                mapped
            } else {
                // The splice cuts through the requested text. A later
                // assignment must not be able to erase this failure.
                self.lost = true;
                return;
            };
            if self.requests.insert((mapped, property), request).is_some() {
                self.lost = true;
                return;
            }
        }
    }

    /// A move deletes and reinserts an exact paragraph copy. Carry its
    /// requests separately while both splices shift the remaining text.
    pub(super) fn detach(&mut self, paragraph: CpRange) -> Self {
        let mut moved = Self::default();
        self.requests.retain(|&(range, property), request| {
            if !paragraph.encloses(range) {
                return true;
            }
            let local = CpRange {
                start: range.start - paragraph.start,
                end: range.end - paragraph.start,
            };
            moved.requests.insert((local, property), *request);
            false
        });
        moved
    }

    pub(super) fn attach(&mut self, moved: Self, at: u32) -> Result<()> {
        for ((local, property), request) in moved.requests {
            let range = translate(local, 0, at).ok_or_else(dependency)?;
            if self.requests.insert((range, property), request).is_some() {
                return Err(dependency());
            }
        }
        Ok(())
    }

    pub(super) fn record(
        &mut self,
        range: CpRange,
        property: CharacterValueProperty,
        request: Request,
    ) {
        self.requests.insert((range, property), request);
    }
}

fn translate(range: CpRange, origin: u32, at: u32) -> Option<CpRange> {
    Some(CpRange {
        start: at.checked_add(range.start.checked_sub(origin)?)?,
        end: at.checked_add(range.end.checked_sub(origin)?)?,
    })
}

impl Edit {
    pub(super) fn effect_request(
        &self,
        range: CpRange,
        property: CharacterValueProperty,
        fragment: &[u8],
        explicit: bool,
    ) -> Result<Request> {
        let pending = &self.editor.pending_effects;
        if pending.lost {
            return Err(dependency());
        }
        let previous = pending.requests.get(&(range, property));
        let limit = self.source.transaction_limits.operations;
        if previous.is_none() && pending.requests.len() >= limit {
            return Err(Error::Refused(Refusal::OperationLimit {
                observed: pending.requests.len().saturating_add(1),
                limit,
            }));
        }
        let value = requested(property, fragment)?;
        Ok(Request {
            value,
            explicit_off: value == 0
                && (explicit || previous.is_some_and(|request| request.explicit_off)),
        })
    }

    /// Only ordinary text with private physical coverage can take a run override.
    pub(super) fn checked_run_papx(&mut self, span: &SourceSpan) -> Result<Vec<u8>> {
        let TextTarget::BodySpan { paragraph, .. } = span.target else {
            return Err(dependency());
        };
        let (start, end) = (span.start_cp, span.end_cp);
        if !self.can_format_run(start, end)? {
            return Err(dependency());
        }
        if let Some(index) = self.format_index()
            && index.field_free
            && index.revision_free
        {
            let (_, _, papx) = self.untracked_paragraph(paragraph)?;
            let source = &index.paragraphs[paragraph.get()];
            if self.editor.crosses_section(source.start_cp, source.end_cp) {
                return Err(dependency());
            }
            return Ok(papx);
        }
        // Check the text as well as PlcffldMom. A missing begin marker
        // would otherwise expose part of a field result as plain text.
        let text = self.editor.main_story_text().map_err(Error::Invalid)?;
        let mut markers = self.editor.main_field_markers().into_iter();
        let mut depth = 0usize;
        for (cp, unit) in text.encode_utf16().enumerate() {
            if (start as usize..end as usize).contains(&cp) && depth != 0 {
                return Err(Error::Refused(Refusal::ComplexField));
            }
            if (0x13..=0x15).contains(&unit) {
                if markers.next().is_none_or(|(pos, record)| {
                    pos as usize != cp || u16::from(record[0] & 0x1f) != unit
                }) {
                    return Err(Error::Refused(Refusal::ComplexField));
                }
                match unit {
                    0x13 => depth += 1,
                    _ if depth == 0 => return Err(Error::Refused(Refusal::ComplexField)),
                    0x15 => depth -= 1,
                    _ => {},
                }
            }
        }
        if depth != 0 || markers.next().is_some() {
            return Err(Error::Refused(Refusal::ComplexField));
        }
        let (paragraph_start, mark, papx) = self.untracked_paragraph(paragraph)?;
        // The transaction numbers CR-terminated paragraphs. A section
        // break can put another PAPX inside one.
        if self.editor.crosses_section(paragraph_start, mark) {
            return Err(dependency());
        }
        if self
            .editor
            .revisions()
            .map_err(Error::Invalid)?
            .iter()
            .any(|r| r.start_cp < end && start < r.end_cp)
        {
            return Err(Error::Refused(Refusal::TrackedText));
        }
        Ok(papx)
    }

    /// Validate the mapping and style cascade before staging. Return true
    /// when the effective setting is already present, including inheritance.
    pub(super) fn check_run_effect(
        &mut self,
        span: &SourceSpan,
        property: CharacterValueProperty,
        fragment: &mut Vec<u8>,
        request: Request,
    ) -> Result<bool> {
        let papx = self.checked_run_papx(span)?;
        let start = span.start_cp;
        let sheet = self.editor.stylesheet().map_err(Error::Invalid)?;
        let style = paragraph_style(&sheet, &papx)?;
        let direct = self
            .editor
            .character_grpprl_at(start)
            .map_err(Error::Invalid)?;
        let current = Effects::style(&sheet, style, StyleKind::Paragraph, Effects::default())?
            .apply(&direct, Some(&sheet))?;
        let value = request.value;
        if current.value(property)? == value && request.satisfied(&direct, property)? {
            verify_group(&sheet, style, &direct, property, value)?;
            return Ok(true);
        }
        let mut updated = properties::grpprl_without(&direct, property.opcodes())?;
        // A direct "on" over inherited relief can render as off. If the
        // style already supplies the requested effect, drop its override.
        if relief(property)
            && value == 1
            && verify_group(&sheet, style, &updated, property, value).is_ok()
        {
            fragment.clear();
            return Ok(false);
        }
        if updated.len().saturating_add(fragment.len()) > usize::from(u8::MAX) {
            return Err(Error::Refused(Refusal::CharacterFormattingCapacity));
        }
        insert_character_fragment(&mut updated, fragment).map_err(Error::Invalid)?;
        verify_group(&sheet, style, &updated, property, value)?;
        Ok(false)
    }

    /// Check the emitted FKPs against the effective style of each edited
    /// run, including style changes staged after the effect assignment.
    pub(super) fn verify_saved_effects(&self, bytes: &[u8]) -> Result<()> {
        let pending = &self.editor.pending_effects;
        if pending.lost {
            return Err(dependency());
        }
        if pending.requests.is_empty() {
            return Ok(());
        }
        let saved = self.reopen_editor(bytes.to_vec())?;
        let paragraphs = super::source_paragraphs(&saved)?;
        let sheet = saved.stylesheet().map_err(Error::Invalid)?;
        for (&(range, property), &request) in &pending.requests {
            let index = paragraphs.partition_point(|p| p.end_cp <= range.start);
            let paragraph = paragraphs.get(index).ok_or_else(dependency)?;
            if range.is_empty()
                || range.start < paragraph.start_cp
                || range.end > paragraph.end_cp
                || saved.crosses_section(paragraph.start_cp, paragraph.end_cp)
            {
                return Err(dependency());
            }
            let papx = saved
                .paragraph_grpprl(paragraph.end_cp)
                .map_err(Error::Invalid)?;
            let style = paragraph_style(&sheet, &papx)?;
            // A later edit may split or coalesce runs. Check every covered
            // CHPX against the saved style, including literal off operands.
            for direct in saved
                .character_groups(range.start, range.end)
                .map_err(Error::Invalid)?
            {
                if !request.satisfied(direct, property)? {
                    return Err(dependency());
                }
                verify_group(&sheet, style, direct, property, request.value)?;
            }
        }
        Ok(())
    }
}
