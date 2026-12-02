//! The Word 6.0/95 stylesheet and its Word 97 form.
//!
//! A Word 6 `STSH` is a `cbStshi`-prefixed header followed by one
//! `cbStd`-prefixed `STD` per style. The `STD` has an 8-byte base (no
//! `grfstd`), an 8-bit Pascal name and word-aligned `UPX` property groups
//! whose `SPRM`s use Word 6 opcodes. Word 97 ([MS-DOC] 2.9.271 `STSH`)
//! widens the base to 10 bytes, stores the name as UTF-16 and fixes the
//! first fifteen style slots: Normal and the nine headings, Default
//! Paragraph Font, the default table and list styles and two reserved
//! slots. Word 6 fixes only slots 0 through 10, so every other style moves
//! past the reserved range.

use super::lower::Report;
use super::sprm::{self, Targets};
use super::text::{Charset, Decoder};
use super::{Defect, strings};

/// `STD.sti` of a user-defined style.
const USER_STYLE: u16 = 0x0FFE;
/// The nil style index.
const NIL: u16 = 0x0FFF;
/// The first Word 97 slot open to styles that are not fixed.
const FIRST_FREE_SLOT: u16 = 15;
/// The `sti` each of the Word 97 fixed paragraph and character slots holds.
const FIXED_STI: [u16; 11] = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 65];

/// One Word 6 style.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Style {
    /// `STD` word 0: `sti` and the four flag bits.
    info: u16,
    /// 1 for a paragraph style, 2 for a character style.
    kind: u16,
    base: u16,
    next: u16,
    name: Vec<u8>,
    /// The paragraph `UPX` `grpprl` (after its `istd`).
    paragraph: Vec<u8>,
    /// The character `UPX` `grpprl`.
    character: Vec<u8>,
    /// The `STD`'s `WordDocument` offset.
    location: u32,
}

impl Style {
    const fn sti(&self) -> u16 {
        self.info & 0x0FFF
    }
}

/// The parsed Word 6 stylesheet.
#[derive(Debug, Clone, Default)]
pub(super) struct Stylesheet {
    styles: Vec<Option<Style>>,
    default_font: u16,
    max_sti: u16,
    /// The Word 97 slot of each Word 6 style index.
    slots: Vec<Option<u16>>,
    /// The font each Word 6 style resolves to through its base styles.
    fonts: Vec<Option<u16>>,
}

fn word(data: &[u8], at: usize) -> Option<u16> {
    data.get(at..at + 2)
        .map(|bytes| u16::from_le_bytes([bytes[0], bytes[1]]))
}

impl Stylesheet {
    /// Parse a Word 6 `STSH` located at `location` in `WordDocument`. A
    /// stylesheet that cannot be read is recorded as [`Defect::Table`] and
    /// reads as one with only the Normal style.
    pub(super) fn parse(data: Option<&[u8]>, location: u32, report: &mut Report) -> Self {
        let parsed = data.and_then(|data| Self::parse_data(data, location, report));
        let mut sheet = parsed.unwrap_or_else(|| {
            if data.is_some() {
                report.record(Defect::Table, location);
            }
            Self::default()
        });
        if sheet.styles.first().is_none_or(Option::is_none) {
            // Word 97 needs the Normal style; Word 6 always writes it, so
            // its absence means the table was unreadable.
            if sheet.styles.is_empty() {
                sheet.styles.push(None);
            }
            sheet.styles[0] = Some(Style {
                info: 0,
                kind: 1,
                base: NIL,
                next: 0,
                name: Vec::new(),
                paragraph: Vec::new(),
                character: Vec::new(),
                location,
            });
        }
        sheet.repair_links(report);
        sheet.resolve_fonts(report);
        sheet.assign_slots();
        sheet
    }

    fn parse_data(data: &[u8], location: u32, report: &mut Report) -> Option<Self> {
        let header_len = usize::from(word(data, 0)?);
        let header = data.get(2..2 + header_len)?;
        let count = usize::from(word(header, 0)?);
        let base_len = usize::from(word(header, 2)?);
        let max_sti = word(header, 6).unwrap_or(0);
        let default_font = word(header, 12).unwrap_or(0);
        if base_len < 8 {
            return None;
        }
        let mut styles = Vec::with_capacity(count);
        let mut offset = 2 + header_len;
        for _ in 0..count {
            let Some(size) = word(data, offset) else {
                break;
            };
            let size = usize::from(size);
            let start = offset + 2;
            offset = start + size;
            if size == 0 {
                styles.push(None);
                continue;
            }
            let Some(std) = data.get(start..start + size) else {
                report.record(Defect::Table, location);
                break;
            };
            let std_location = location.saturating_add(u32::try_from(start).unwrap_or(u32::MAX));
            let style = Self::parse_std(std, base_len, std_location);
            if style.is_none() {
                report.record(Defect::Table, std_location);
            }
            styles.push(style);
        }
        Some(Self {
            styles,
            default_font,
            max_sti,
            slots: Vec::new(),
            fonts: Vec::new(),
        })
    }

    fn parse_std(std: &[u8], base_len: usize, location: u32) -> Option<Style> {
        let info = word(std, 0)?;
        let kind_base = word(std, 2)?;
        let count_next = word(std, 4)?;
        let kind = kind_base & 0x000F;
        if kind != 1 && kind != 2 {
            return None;
        }
        let name_len = usize::from(*std.get(base_len)?);
        let name = std.get(base_len + 1..base_len + 1 + name_len)?.to_vec();
        let mut offset = base_len + 2 + name_len;
        let mut groups = Vec::new();
        // A paragraph style holds a paragraph and a character group, a
        // character style a character group.
        let groups_expected = if kind == 1 { 2 } else { 1 };
        for _ in 0..(count_next & 0x000F).min(groups_expected) {
            offset = offset.next_multiple_of(2);
            let Some(size) = word(std, offset) else {
                break;
            };
            let size = usize::from(size);
            let Some(bytes) = std.get(offset + 2..offset + 2 + size) else {
                break;
            };
            groups.push(bytes.to_vec());
            offset += 2 + size;
        }
        let (paragraph, character) = if kind == 1 {
            let mut groups = groups.into_iter();
            let paragraph = groups.next().unwrap_or_default();
            let paragraph = paragraph.get(2..).map(<[u8]>::to_vec).unwrap_or_default();
            (paragraph, groups.next().unwrap_or_default())
        } else {
            (Vec::new(), groups.into_iter().next().unwrap_or_default())
        };
        Some(Style {
            info,
            kind,
            base: kind_base >> 4,
            next: count_next >> 4,
            name,
            paragraph,
            character,
            location,
        })
    }

    fn exists(&self, istd: u16) -> bool {
        self.styles
            .get(usize::from(istd))
            .is_some_and(Option::is_some)
    }

    /// Point every base and next link at an existing style and break
    /// inheritance cycles.
    fn repair_links(&mut self, report: &mut Report) {
        for index in 0..self.styles.len() {
            let Some(style) = &self.styles[index] else {
                continue;
            };
            let istd = u16::try_from(index).unwrap_or(NIL);
            let (base, next, location) = (style.base, style.next, style.location);
            let base_ok = base == NIL || (base != istd && self.exists(base));
            let next_ok = self.exists(next);
            if !base_ok || !next_ok {
                report.record(Defect::StyleLink, location);
            }
            if let Some(style) = &mut self.styles[index] {
                if !base_ok {
                    style.base = NIL;
                }
                if !next_ok {
                    style.next = istd;
                }
            }
        }
        // Break inheritance cycles in one pass: walk each unvisited chain,
        // and a base that leads back onto the chain being walked is cut.
        const UNVISITED: u8 = 0;
        const ON_CHAIN: u8 = 1;
        const DONE: u8 = 2;
        let mut state = vec![UNVISITED; self.styles.len()];
        let mut chain = Vec::new();
        for index in 0..self.styles.len() {
            let mut current = index;
            while state[current] == UNVISITED {
                let Some(style) = &self.styles[current] else {
                    break;
                };
                state[current] = ON_CHAIN;
                chain.push(current);
                let base = usize::from(style.base);
                if style.base == NIL || base >= state.len() {
                    break;
                }
                if state[base] == ON_CHAIN {
                    if let Some(style) = &mut self.styles[current] {
                        report.record(Defect::StyleLink, style.location);
                        style.base = NIL;
                    }
                    break;
                }
                current = base;
            }
            for &walked in &chain {
                state[walked] = DONE;
            }
            chain.clear();
        }
    }

    /// Resolve every style's font through its base styles, each style once.
    fn resolve_fonts(&mut self, report: &mut Report) {
        let own: Vec<Option<u16>> = self
            .styles
            .iter()
            .map(|style| {
                style.as_ref().and_then(|style| {
                    sprm::CharacterHints::of(&sprm::collect(
                        &style.character,
                        style.location,
                        report,
                    ))
                    .font
                })
            })
            .collect();
        let mut resolved: Vec<Option<Option<u16>>> = vec![None; self.styles.len()];
        let mut chain = Vec::new();
        for index in 0..self.styles.len() {
            // The chains are acyclic once `repair_links` has run.
            let mut current = index;
            let found = loop {
                if let Some(font) = resolved[current] {
                    break font;
                }
                let Some(style) = &self.styles[current] else {
                    break None;
                };
                chain.push(current);
                if own[current].is_some() {
                    break own[current];
                }
                let base = usize::from(style.base);
                if style.base == NIL || base >= self.styles.len() {
                    break None;
                }
                current = base;
            };
            for &walked in &chain {
                resolved[walked] = Some(own[walked].or(found));
            }
            chain.clear();
        }
        self.fonts = resolved.into_iter().map(Option::flatten).collect();
    }

    fn assign_slots(&mut self) {
        let mut next_free = FIRST_FREE_SLOT;
        self.slots = self
            .styles
            .iter()
            .enumerate()
            .map(|(index, style)| {
                let style = style.as_ref()?;
                let fixed = FIXED_STI.get(index).is_some_and(|&sti| {
                    style.sti() == sti && style.kind == if index == 10 { 2 } else { 1 }
                });
                if fixed {
                    return u16::try_from(index).ok();
                }
                let slot = next_free;
                next_free = next_free.saturating_add(1);
                Some(slot)
            })
            .collect();
    }

    /// The Word 97 slot of Word 6 style `istd`; a style that does not exist
    /// maps to Normal.
    pub(super) fn slot(&self, istd: u16) -> u16 {
        self.slots
            .get(usize::from(istd))
            .copied()
            .flatten()
            .unwrap_or(0)
    }

    /// The Word 6 style index of each Word 97 slot, for the slots that hold
    /// a style.
    pub(super) fn word6_indexes(&self) -> Vec<Option<u16>> {
        let mut indexes = Vec::new();
        for (istd, slot) in self.slots.iter().enumerate() {
            if let Some(slot) = slot {
                let slot = usize::from(*slot);
                if indexes.len() <= slot {
                    indexes.resize(slot + 1, None);
                }
                indexes[slot] = u16::try_from(istd).ok();
            }
        }
        indexes
    }

    /// The stylesheet's default font (`rgftcStandardChpStsh[0]`).
    pub(super) const fn default_font(&self) -> u16 {
        self.default_font
    }

    /// The font style `istd` gives its text, through its base styles.
    pub(super) fn font(&self, istd: u16) -> Option<u16> {
        self.fonts.get(usize::from(istd)).copied().flatten()
    }

    /// Whether `istd` names a character style.
    pub(super) fn is_character_style(&self, istd: u16) -> bool {
        self.styles
            .get(usize::from(istd))
            .and_then(Option::as_ref)
            .is_some_and(|style| style.kind == 2)
    }

    /// The Word 97 `STSH`, with the style names decoded from `charset`,
    /// the document's table character set.
    pub(super) fn lower(
        &self,
        targets: &mut impl Targets,
        charset: Charset,
        decoder: &mut Decoder,
        report: &mut Report,
    ) -> Vec<u8> {
        let mut lowered: Vec<Option<Vec<u8>>> = Vec::new();
        for (index, style) in self.styles.iter().enumerate() {
            let Some(style) = style else {
                continue;
            };
            let slot = usize::from(self.slot(u16::try_from(index).unwrap_or(0)));
            if lowered.len() <= slot {
                lowered.resize(slot + 1, None);
            }
            lowered[slot] = Some(self.lower_style(style, slot, targets, charset, decoder, report));
        }
        let count = lowered.len().max(usize::from(FIRST_FREE_SLOT));
        lowered.resize(count, None);

        let mut out = Vec::new();
        out.extend_from_slice(&18u16.to_le_bytes());
        out.extend_from_slice(&u16::try_from(count).unwrap_or(u16::MAX).to_le_bytes());
        out.extend_from_slice(&10u16.to_le_bytes());
        out.extend_from_slice(&1u16.to_le_bytes());
        out.extend_from_slice(&self.max_sti.to_le_bytes());
        out.extend_from_slice(&FIRST_FREE_SLOT.to_le_bytes());
        out.extend_from_slice(&0u16.to_le_bytes());
        for _ in 0..3 {
            out.extend_from_slice(&self.default_font.to_le_bytes());
        }
        for std in lowered {
            match std {
                Some(std) => {
                    out.extend_from_slice(&u16::try_from(std.len()).unwrap_or(0).to_le_bytes());
                    out.extend_from_slice(&std);
                },
                None => out.extend_from_slice(&0u16.to_le_bytes()),
            }
        }
        out
    }

    fn lower_style(
        &self,
        style: &Style,
        slot: usize,
        targets: &mut impl Targets,
        charset: Charset,
        decoder: &mut Decoder,
        report: &mut Report,
    ) -> Vec<u8> {
        let slot = u16::try_from(slot).unwrap_or(0);
        let base = if style.base == NIL {
            NIL
        } else {
            self.slot(style.base)
        };
        let next = self.slot(style.next);
        let mut name = strings::decode(&style.name, charset, decoder);
        if name.is_empty() {
            let builtin = if style.sti() == USER_STYLE {
                None
            } else {
                builtin_name(style.sti())
            };
            let text = builtin.map_or_else(
                || {
                    report.record(Defect::StyleName, style.location);
                    format!("Style {slot}")
                },
                str::to_string,
            );
            name = text.encode_utf16().collect();
        }

        let mut groups = Vec::new();
        if style.kind == 1 {
            let lowered = lower_group(&style.paragraph, style, targets, report);
            let allowed = keep_allowed(&lowered, style.location, report, |sprm| {
                let mut check = slot.to_le_bytes().to_vec();
                check.extend_from_slice(sprm);
                crate::parts::styles::validate_paragraph_style_sprms(&check, slot, false).is_ok()
            });
            let mut paragraph = slot.to_le_bytes().to_vec();
            paragraph.extend_from_slice(&allowed);
            groups.push(paragraph);
        }
        let lowered = lower_group(&style.character, style, targets, report);
        groups.push(keep_allowed(&lowered, style.location, report, |sprm| {
            crate::parts::styles::validate_character_style_sprms(sprm, false).is_ok()
        }));

        let mut std = Vec::new();
        std.extend_from_slice(&(style.info & 0xF000 | style.sti()).to_le_bytes());
        std.extend_from_slice(&(style.kind | (base << 4)).to_le_bytes());
        let cupx = u16::try_from(groups.len()).unwrap_or(0);
        std.extend_from_slice(&(cupx | (next << 4)).to_le_bytes());
        // bchUpe is the STD length, patched once it is known.
        std.extend_from_slice(&0u16.to_le_bytes());
        std.extend_from_slice(&0u16.to_le_bytes());
        std.extend_from_slice(&u16::try_from(name.len()).unwrap_or(0).to_le_bytes());
        for unit in name.iter().copied().chain([0]) {
            std.extend_from_slice(&unit.to_le_bytes());
        }
        for group in groups {
            std.extend_from_slice(&u16::try_from(group.len()).unwrap_or(0).to_le_bytes());
            std.extend_from_slice(&group);
            if group.len() % 2 == 1 {
                std.push(0);
            }
        }
        let length = u16::try_from(std.len()).unwrap_or(0).to_le_bytes();
        std[6..8].copy_from_slice(&length);
        std
    }
}

fn lower_group(
    grpprl: &[u8],
    style: &Style,
    targets: &mut impl Targets,
    report: &mut Report,
) -> Vec<u8> {
    let sprms = sprm::collect(grpprl, style.location, report);
    sprm::lower_in(
        &sprms,
        targets,
        style.location,
        report,
        sprm::Context::Style,
    )
}

/// Keep the Word 97 SPRMs of `grpprl` that `allowed` accepts in a style,
/// recording each dropped one as [`Defect::StyleProperty`].
fn keep_allowed(
    grpprl: &[u8],
    location: u32,
    report: &mut Report,
    allowed: impl Fn(&[u8]) -> bool,
) -> Vec<u8> {
    let Ok(sprms) = crate::sprm::parse_sprms(grpprl) else {
        return Vec::new();
    };
    let mut out = Vec::with_capacity(grpprl.len());
    for sprm in sprms {
        let bytes = &grpprl[sprm.offset..sprm.offset + sprm.size];
        if allowed(bytes) {
            out.extend_from_slice(bytes);
        } else {
            report.record(Defect::StyleProperty, location);
        }
    }
    out
}

/// Word's built-in English name of `sti`, used when a Word 6 stylesheet
/// leaves a built-in style unnamed (`fStdStylenamesWritten` clear).
fn builtin_name(sti: u16) -> Option<&'static str> {
    const NAMES: [&str; 100] = [
        "Normal",
        "heading 1",
        "heading 2",
        "heading 3",
        "heading 4",
        "heading 5",
        "heading 6",
        "heading 7",
        "heading 8",
        "heading 9",
        "index 1",
        "index 2",
        "index 3",
        "index 4",
        "index 5",
        "index 6",
        "index 7",
        "index 8",
        "index 9",
        "toc 1",
        "toc 2",
        "toc 3",
        "toc 4",
        "toc 5",
        "toc 6",
        "toc 7",
        "toc 8",
        "toc 9",
        "Normal Indent",
        "footnote text",
        "annotation text",
        "header",
        "footer",
        "index heading",
        "caption",
        "table of figures",
        "envelope address",
        "envelope return",
        "footnote reference",
        "annotation reference",
        "line number",
        "page number",
        "endnote reference",
        "endnote text",
        "table of authorities",
        "macro",
        "toa heading",
        "List",
        "List Bullet",
        "List Number",
        "List 2",
        "List 3",
        "List 4",
        "List 5",
        "List Bullet 2",
        "List Bullet 3",
        "List Bullet 4",
        "List Bullet 5",
        "List Number 2",
        "List Number 3",
        "List Number 4",
        "List Number 5",
        "Title",
        "Closing",
        "Signature",
        "Default Paragraph Font",
        "Body Text",
        "Body Text Indent",
        "List Continue",
        "List Continue 2",
        "List Continue 3",
        "List Continue 4",
        "List Continue 5",
        "Message Header",
        "Subtitle",
        "Salutation",
        "Date",
        "Body Text First Indent",
        "Body Text First Indent 2",
        "Note Heading",
        "Body Text 2",
        "Body Text 3",
        "Body Text Indent 2",
        "Body Text Indent 3",
        "Block Text",
        "Hyperlink",
        "FollowedHyperlink",
        "Strong",
        "Emphasis",
        "Document Map",
        "Plain Text",
        "E-mail Signature",
        "HTML Top of Form",
        "HTML Bottom of Form",
        "Normal (Web)",
        "HTML Acronym",
        "HTML Address",
        "HTML Cite",
        "HTML Code",
        "HTML Definition",
    ];
    NAMES.get(usize::from(sti)).copied()
}
