//! Word for MS-DOS character, paragraph and division properties, and their
//! Word 97 SPRM form.
//!
//! A stored property group (`FPROP`, or the `SEP` of a division) is a count
//! byte followed by that many bytes of the full property record; the bytes
//! it leaves out keep their default values.

use super::Omission;
use crate::sprm_operations as sprm;

/// The formatting kinds met while decoding property groups that the
/// document model does not carry, each with the file offset of the
/// structure it was first met in.
#[derive(Debug, Default)]
pub(super) struct Unread {
    pub(super) kinds: Vec<(Omission, u32)>,
    /// The file offset of the structure being decoded.
    pub(super) location: u32,
}

impl Unread {
    fn note(&mut self, omission: Omission) {
        if !self.kinds.iter().any(|&(kind, _)| kind == omission) {
            self.kinds.push((omission, self.location));
        }
    }
}

fn byte(bytes: &[u8], at: usize, default: u8) -> u8 {
    bytes.get(at).copied().unwrap_or(default)
}

fn word(bytes: &[u8], at: usize, default: u16) -> u16 {
    match bytes.get(at..at + 2) {
        Some(pair) => u16::from_le_bytes([pair[0], pair[1]]),
        None => default,
    }
}

/// Character properties (`CHP`).
///
/// Byte 0 holds the style flag (bit 0) and the style code; byte 1 bold
/// (bit 0), italic (bit 1) and the font code (bits 2 to 7); byte 2 the size
/// in half points; byte 3 underline (bit 0), the special-character flag
/// (bit 6, set on page numbers and footnote references) and hidden text
/// (bit 7); byte 5 the signed baseline offset in half points.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(super) struct Character {
    pub(super) bold: bool,
    pub(super) italic: bool,
    pub(super) underline: bool,
    pub(super) hidden: bool,
    pub(super) special: bool,
    /// The font code, 0 through 63.
    pub(super) font: u8,
    pub(super) half_points: u8,
    /// Above (positive) or below (negative) the baseline.
    pub(super) position: i8,
}

impl Default for Character {
    fn default() -> Self {
        Self {
            bold: false,
            italic: false,
            underline: false,
            hidden: false,
            special: false,
            font: 0,
            half_points: 24,
            position: 0,
        }
    }
}

impl Character {
    pub(super) fn parse(bytes: &[u8], unread: &mut Unread) -> Self {
        if byte(bytes, 0, 0) & 1 != 0 {
            unread.note(Omission::StyleSheet);
        }
        let flags = byte(bytes, 1, 0);
        let effects = byte(bytes, 3, 0);
        if effects & 0x3E != 0 || byte(bytes, 4, 0) != 0 || byte(bytes, 6, 0) != 0 {
            unread.note(Omission::CharacterFlags);
        }
        let half_points = match byte(bytes, 2, 24) {
            0 => 24,
            size => size,
        };
        Self {
            bold: flags & 1 != 0,
            italic: flags & 2 != 0,
            underline: effects & 1 != 0,
            hidden: effects & 0x80 != 0,
            special: effects & 0x40 != 0,
            font: flags >> 2,
            half_points,
            position: i8::from_le_bytes([byte(bytes, 5, 0)]),
        }
    }

    /// The Word 97 character SPRMs, naming font table entry `font`.
    pub(super) fn grpprl(&self, font: u16) -> Vec<u8> {
        let mut grpprl = Vec::with_capacity(24);
        push_word(&mut grpprl, sprm::SPRM_C_RG_FTC0, font);
        push_word(&mut grpprl, sprm::SPRM_C_RG_FTC2, font);
        push_word(&mut grpprl, sprm::SPRM_C_HPS, u16::from(self.half_points));
        for (on, opcode) in [
            (self.bold, sprm::SPRM_C_F_BOLD),
            (self.italic, sprm::SPRM_C_F_ITALIC),
            (self.hidden, sprm::SPRM_C_F_VANISH),
        ] {
            if on {
                push_byte(&mut grpprl, opcode, 1);
            }
        }
        if self.underline {
            push_byte(&mut grpprl, sprm::SPRM_C_KUL, 1);
        }
        match self.position {
            1.. => push_byte(&mut grpprl, sprm::SPRM_C_ISS, 1),
            ..0 => push_byte(&mut grpprl, sprm::SPRM_C_ISS, 2),
            0 => {},
        }
        grpprl
    }
}

/// The running-head code (`rhc`) bits of a paragraph.
pub(super) mod running_head {
    /// The running head prints at the bottom of the page (a footer).
    pub(in crate::write) const BOTTOM: u8 = 0x01;
    /// It prints on odd pages.
    pub(in crate::write) const ODD: u8 = 0x02;
    /// It prints on even pages.
    pub(in crate::write) const EVEN: u8 = 0x04;
    /// It prints on the first page of its division.
    pub(in crate::write) const FIRST: u8 = 0x08;
    /// A paragraph is a running head when any page kind is selected.
    pub(in crate::write) const PAGES: u8 = ODD | EVEN | FIRST;
}

/// One tab stop: its position in twips, alignment and leader.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Tab {
    pub(super) position: i16,
    /// 0 left, 1 centred, 2 right, 3 decimal, 4 bar.
    pub(super) alignment: u8,
    /// 0 none, 1 dots, 2 hyphens, 3 underline.
    pub(super) leader: u8,
}

/// Paragraph properties (`PAP`).
///
/// Byte 0 holds the style flag (bit 0) and the style code; byte 1 the
/// alignment (bits 0 and 1: left, centred, right, justified); bytes 4, 6 and
/// 8 the right, left and first-line indents and byte 10 the line spacing, as
/// signed twips (a line spacing of zero or less is automatic); bytes 12 and
/// 14 the space before and after in twips; byte 16 the running-head code;
/// and from byte 22 on, four bytes per tab stop: its position in twips, then
/// its alignment (bits 0 to 2) and leader (bits 3 to 5), up to the first
/// all-zero entry.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Paragraph {
    pub(super) alignment: u8,
    pub(super) right: i16,
    pub(super) left: i16,
    pub(super) first_line: i16,
    pub(super) line: i16,
    pub(super) before: u16,
    pub(super) after: u16,
    pub(super) running_head: u8,
    pub(super) tabs: Vec<Tab>,
}

impl Default for Paragraph {
    fn default() -> Self {
        Self {
            alignment: 0,
            right: 0,
            left: 0,
            first_line: 0,
            line: 240,
            before: 0,
            after: 0,
            running_head: 0,
            tabs: Vec::new(),
        }
    }
}

/// Word 97 allows 64 added tab stops in one `sprmPChgTabsPapx` ([MS-DOC]
/// `PChgTabsAdd`).
const MAX_TABS: usize = 64;

#[allow(clippy::cast_possible_wrap)]
fn signed(value: u16) -> i16 {
    value as i16
}

impl Paragraph {
    /// Decode a stored paragraph group, returning whether its tab stops had
    /// to be sorted.
    pub(super) fn parse(bytes: &[u8], unread: &mut Unread) -> (Self, bool) {
        if byte(bytes, 0, 0) & 1 != 0 {
            unread.note(Omission::StyleSheet);
        }
        let flags = byte(bytes, 1, 0);
        let running_head = byte(bytes, 16, 0);
        if flags & 0xFC != 0
            || byte(bytes, 3, 0) != 0
            || running_head & 0xF0 != 0
            || bytes
                .get(17..22)
                .is_some_and(|rest| rest.iter().any(|&b| b != 0))
        {
            unread.note(Omission::ParagraphFlags);
        }
        // A group may pad its tab table with all-zero entries; the table
        // ends at the first one.
        let mut tabs: Vec<Tab> = bytes
            .get(22..)
            .unwrap_or_default()
            .chunks(4)
            .take_while(|chunk| chunk.len() >= 2 && chunk.iter().any(|&byte| byte != 0))
            .map(|chunk| {
                let kind = chunk.get(2).copied().unwrap_or(0);
                if kind & 0xC0 != 0 {
                    unread.note(Omission::ParagraphFlags);
                }
                Tab {
                    position: signed(u16::from_le_bytes([chunk[0], chunk[1]])),
                    alignment: (kind & 0x07).min(4),
                    leader: (kind >> 3) & 0x07,
                }
            })
            .collect();
        let sorted = tabs
            .windows(2)
            .all(|pair| pair[0].position < pair[1].position);
        if !sorted {
            litchi_core::private::sort_by_key(&mut tabs, |tab| tab.position);
            tabs.dedup_by_key(|tab| tab.position);
        }
        tabs.truncate(MAX_TABS);
        let paragraph = Self {
            alignment: flags & 0x03,
            right: signed(word(bytes, 4, 0)),
            left: signed(word(bytes, 6, 0)),
            first_line: signed(word(bytes, 8, 0)),
            line: signed(word(bytes, 10, 240)),
            before: word(bytes, 12, 0),
            after: word(bytes, 14, 0),
            running_head,
            tabs,
        };
        (paragraph, !sorted)
    }

    /// Whether the paragraph is a running head (a header or footer line).
    pub(super) const fn is_running_head(&self) -> bool {
        self.running_head & running_head::PAGES != 0
    }

    /// The Word 97 paragraph SPRMs.
    pub(super) fn grpprl(&self) -> Vec<u8> {
        let mut grpprl = Vec::with_capacity(32 + self.tabs.len() * 3);
        if self.alignment != 0 {
            push_byte(&mut grpprl, sprm::SPRM_P_JC, self.alignment);
        }
        for (value, opcode) in [
            (self.right, sprm::SPRM_P_DXA_RIGHT),
            (self.left, sprm::SPRM_P_DXA_LEFT),
            (self.first_line, sprm::SPRM_P_DXA_LEFT1),
        ] {
            if value != 0 {
                push_word(&mut grpprl, opcode, value.cast_unsigned());
            }
        }
        // A positive spacing is a multiple of single (240) spacing, as
        // LibreOffice reads it; automatic spacing is Word 97's default.
        if self.line > 0 && self.line != 240 {
            grpprl.extend_from_slice(&sprm::SPRM_P_DYA_LINE.to_le_bytes());
            grpprl.extend_from_slice(&self.line.to_le_bytes());
            grpprl.extend_from_slice(&1u16.to_le_bytes());
        }
        for (value, opcode) in [
            (self.before, sprm::SPRM_P_DYA_BEFORE),
            (self.after, sprm::SPRM_P_DYA_AFTER),
        ] {
            if value != 0 {
                push_word(&mut grpprl, opcode, value);
            }
        }
        if !self.tabs.is_empty() {
            // [MS-DOC] 2.6.2 sprmPChgTabsPapx: cb, then no deletions, then
            // the added positions and their TBD bytes.
            let count = u8::try_from(self.tabs.len()).unwrap_or(0);
            grpprl.extend_from_slice(&sprm::SPRM_P_CHG_TABS_PAPX.to_le_bytes());
            grpprl.push(2u8.saturating_add(count.saturating_mul(3)));
            grpprl.push(0);
            grpprl.push(count);
            for tab in &self.tabs {
                grpprl.extend_from_slice(&tab.position.to_le_bytes());
            }
            for tab in &self.tabs {
                grpprl.push(tab.alignment | (tab.leader.min(3) << 3));
            }
        }
        grpprl
    }
}

/// [MS-DOC] 2.6.4 section SPRMs that `sprm_operations` does not name.
mod section_sprm {
    pub(super) const PGN_RESTART: u16 = 0x3011;
    pub(super) const HEADER_TOP: u16 = 0xB017;
    pub(super) const FOOTER_BOTTOM: u16 = 0xB018;
    pub(super) const PGN_START: u16 = 0x501C;
    pub(super) const PAGE_WIDTH: u16 = 0xB01F;
    pub(super) const PAGE_HEIGHT: u16 = 0xB020;
    pub(super) const LEFT: u16 = 0xB021;
    pub(super) const RIGHT: u16 = 0xB022;
    pub(super) const TOP: u16 = 0x9023;
    pub(super) const BOTTOM: u16 = 0x9024;
}

/// Division properties (`SEP`), as twips.
///
/// Bytes 2 and 4 hold the page height and width; byte 6 the first page
/// number (0xFFFF to continue the numbering); bytes 8 and 10 the top margin
/// and text height; bytes 12 and 14 the left margin and text width; byte 17
/// the column count; bytes 18 and 20 the header and footer positions from
/// the top of the page; byte 22 the space between columns. Bytes 0 and 1
/// (the division break and page-number format), byte 16 and the bytes from
/// 24 on are not read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Division {
    pub(super) page_height: u16,
    pub(super) page_width: u16,
    pub(super) first_page_number: Option<u16>,
    pub(super) top: u16,
    pub(super) text_height: u16,
    pub(super) left: u16,
    pub(super) text_width: u16,
    pub(super) columns: u8,
    pub(super) header: u16,
    pub(super) footer: u16,
    pub(super) column_spacing: u16,
}

impl Default for Division {
    /// The defaults a short property group leaves in place: a letter page,
    /// 1-inch top and bottom and 1.25-inch side margins, the header 0.75
    /// inch from the top and the footer 0.75 inch from the bottom.
    fn default() -> Self {
        Self {
            page_height: 15840,
            page_width: 12240,
            first_page_number: None,
            top: 1440,
            text_height: 12960,
            left: 1800,
            text_width: 8640,
            columns: 1,
            header: 1080,
            footer: 14760,
            column_spacing: 720,
        }
    }
}

impl Division {
    pub(super) fn parse(bytes: &[u8], unread: &mut Unread) -> Self {
        let defaults = Self::default();
        if !bytes.is_empty() {
            unread.note(Omission::DivisionFormat);
        }
        let first = word(bytes, 6, 0xFFFF);
        Self {
            page_height: word(bytes, 2, defaults.page_height),
            page_width: word(bytes, 4, defaults.page_width),
            first_page_number: (first != 0xFFFF).then_some(first),
            top: word(bytes, 8, defaults.top),
            text_height: word(bytes, 10, defaults.text_height),
            left: word(bytes, 12, defaults.left),
            text_width: word(bytes, 14, defaults.text_width),
            columns: byte(bytes, 17, 1).max(1),
            header: word(bytes, 18, defaults.header),
            footer: word(bytes, 20, defaults.footer),
            column_spacing: word(bytes, 22, defaults.column_spacing),
        }
    }

    /// The Word 97 section SPRMs, and whether a margin had to be clamped to
    /// zero because the text area overruns the page.
    pub(super) fn grpprl(&self, title_page: bool) -> (Vec<u8>, bool) {
        let right = i32::from(self.page_width) - i32::from(self.left) - i32::from(self.text_width);
        let bottom =
            i32::from(self.page_height) - i32::from(self.top) - i32::from(self.text_height);
        let footer = i32::from(self.page_height) - i32::from(self.footer);
        let clamped = right < 0 || bottom < 0;
        let clamp = |value: i32| u16::try_from(value.max(0)).unwrap_or(0);
        let mut grpprl = Vec::with_capacity(48);
        push_word(&mut grpprl, section_sprm::PAGE_WIDTH, self.page_width);
        push_word(&mut grpprl, section_sprm::PAGE_HEIGHT, self.page_height);
        push_word(&mut grpprl, section_sprm::LEFT, self.left);
        push_word(&mut grpprl, section_sprm::RIGHT, clamp(right));
        push_word(&mut grpprl, section_sprm::TOP, self.top);
        push_word(&mut grpprl, section_sprm::BOTTOM, clamp(bottom));
        push_word(&mut grpprl, section_sprm::HEADER_TOP, self.header);
        push_word(&mut grpprl, section_sprm::FOOTER_BOTTOM, clamp(footer));
        if let Some(first) = self.first_page_number {
            push_byte(&mut grpprl, section_sprm::PGN_RESTART, 1);
            push_word(&mut grpprl, section_sprm::PGN_START, first);
        }
        if self.columns > 1 {
            push_word(
                &mut grpprl,
                sprm::SPRM_S_C_COLUMNS,
                u16::from(self.columns - 1),
            );
            push_word(&mut grpprl, sprm::SPRM_S_DXA_COLUMNS, self.column_spacing);
        }
        if title_page {
            push_byte(&mut grpprl, sprm::SPRM_S_F_TITLE_PAGE, 1);
        }
        (grpprl, clamped)
    }
}

fn push_byte(grpprl: &mut Vec<u8>, opcode: u16, value: u8) {
    grpprl.extend_from_slice(&opcode.to_le_bytes());
    grpprl.push(value);
}

fn push_word(grpprl: &mut Vec<u8>, opcode: u16, value: u16) {
    grpprl.extend_from_slice(&opcode.to_le_bytes());
    grpprl.extend_from_slice(&value.to_le_bytes());
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn short_groups_keep_the_defaults() {
        let mut unread = Unread::default();
        let character = Character::parse(&[0x00, 0x61, 0x28], &mut unread);
        assert!(character.bold && !character.italic);
        assert_eq!((character.font, character.half_points), (24, 40));
        assert!(unread.kinds.is_empty());

        let (paragraph, resorted) = Paragraph::parse(&[0x3C, 0x02], &mut unread);
        assert_eq!(paragraph.alignment, 2);
        assert_eq!(paragraph.line, 240);
        assert!(!resorted);

        let division = Division::parse(&[0xD5], &mut unread);
        assert_eq!(
            division,
            Division {
                ..Division::default()
            }
        );
        assert_eq!(unread.kinds, [(Omission::DivisionFormat, 0)]);
    }

    #[test]
    fn decodes_indents_spacing_running_heads_and_tabs() {
        let mut unread = Unread::default();
        let bytes = [
            0x68, 0x02, 0x34, 0x00, 0xA0, 0x05, 0x00, 0x00, 0x00, 0x00, 0x18, 0x01, 0xF0, 0x00,
            0x00, 0x00, 0x06, 0, 0, 0, 0, 0, 0x90, 0x24, 0x0A, 0x00,
        ];
        let (paragraph, _) = Paragraph::parse(&bytes, &mut unread);
        assert_eq!(
            (paragraph.right, paragraph.line, paragraph.before),
            (1440, 280, 240)
        );
        assert!(paragraph.is_running_head());
        assert_eq!(
            paragraph.tabs,
            [Tab {
                position: 9360,
                alignment: 2,
                leader: 1
            }]
        );
        let grpprl = paragraph.grpprl();
        crate::sprm::parse_sprms(&grpprl).expect("the lowered SPRMs parse");
    }

    #[test]
    fn styled_groups_and_unknown_flags_are_noted() {
        let mut unread = Unread::default();
        let _ = Character::parse(&[0x01, 0x00, 0x18, 0x10], &mut unread);
        unread.location = 128;
        let _ = Paragraph::parse(&[0x65, 0x04], &mut unread);
        assert_eq!(
            unread.kinds,
            [
                (Omission::StyleSheet, 0),
                (Omission::CharacterFlags, 0),
                (Omission::ParagraphFlags, 128)
            ]
        );
    }

    #[test]
    fn an_overrunning_text_area_clamps_the_margins() {
        let division = Division {
            left: 0,
            text_width: 28080,
            page_width: 27360,
            ..Division::default()
        };
        let (grpprl, clamped) = division.grpprl(false);
        assert!(clamped);
        crate::sprm::parse_sprms(&grpprl).expect("the lowered SPRMs parse");
    }
}
