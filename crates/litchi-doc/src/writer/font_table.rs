//! Font Table (STTBFFFN) generation for DOC files
//!
//! The font table lists all fonts used in the document.
//! Based on Microsoft's "[MS-DOC]" specification and Apache POI's FontTable.

/// Order of a complete run font assignment. The legacy default modifier
/// is distinct from the four independently inherited script fonts.
pub(crate) const RUN_FONT_OPCODES: [u16; 5] = [
    crate::sprm_operations::SPRM_C_FTC_DEFAULT,
    crate::sprm_operations::SPRM_C_RG_FTC0,
    crate::sprm_operations::SPRM_C_RG_FTC1,
    crate::sprm_operations::SPRM_C_RG_FTC2,
    crate::sprm_operations::SPRM_C_FTC_BI,
];

/// Direct font indexes for a DOC run in legacy default, ASCII, East Asian,
/// other and complex-script order. A missing entry means no such modifier
/// was stored. Returns `None` when the run combines different assignments
/// or its resolved fonts cannot be reconstructed from its direct records.
#[must_use]
pub fn direct_font_slots(document: &crate::Document, run: &crate::Run) -> Option<[Option<u16>; 5]> {
    let mut common = None;
    let mut cursor = run.cp_range()?.start();
    for (range, group) in document.character_groups(run) {
        if range.start() != cursor {
            return None;
        }
        cursor = range.end();
        let mut slots = [None; 5];
        for modifier in crate::sprm::Grpprl::parse(group).ok()?.iter() {
            if let Some(index) = RUN_FONT_OPCODES
                .iter()
                .position(|&op| op == modifier.opcode)
                && slots[index].replace(modifier.operand_word()?).is_some()
            {
                return None;
            }
        }
        if common
            .replace(slots)
            .is_some_and(|previous| previous != slots)
        {
            return None;
        }
    }
    let slots = common.unwrap_or_default();
    let [legacy, ascii, east, other, complex] = slots;
    let props = run.properties();
    // The ordinary reader exposes the effective ASCII face for both
    // sprmCFtcDefault and sprmCRgFtc0. Replay needs the distinction.
    (ascii.or(legacy) == props.font_index
        && east == props.font_index_fe
        && other == props.font_index_other
        && complex == props.font_index_bidi
        && (common.is_none() || cursor == run.cp_range()?.end()))
    .then_some(slots)
}

/// Generate a minimal font table (STTBFFFN) matching Apache POI
///
/// Layout:
/// - stringCount (u16)
/// - extraDataSz (u16) -> 0
/// - repeated FFN structures (cbFfnM1 header + UTF-16LE name with null)
#[must_use]
pub fn generate_minimal_font_table() -> Vec<u8> {
    let mut sttbfffn = Vec::new();
    sttbfffn.extend_from_slice(&1u16.to_le_bytes()); // stringCount
    sttbfffn.extend_from_slice(&0u16.to_le_bytes()); // extraDataSz

    let ffn = build_ffn("Times New Roman");
    sttbfffn.extend_from_slice(&ffn);

    sttbfffn
}

/// A Word binary FFN definition. The family and pitch use the bit fields
/// from FFID. PANOSE contains the ten byte font classification.
pub struct FontDefinition<'a> {
    pub name: &'a str,
    pub alternate: Option<&'a str>,
    pub family: crate::parts::fonts::FontFamily,
    pub pitch: crate::parts::fonts::FontPitch,
    pub charset: u8,
    pub panose: [u8; 10],
}

impl<'a> FontDefinition<'a> {
    /// A font known by name only.
    pub(crate) fn plain(name: &'a str) -> Self {
        use crate::parts::fonts::{FontFamily, FontPitch};
        Self {
            name,
            alternate: None,
            family: FontFamily::Roman,
            pitch: FontPitch::Variable,
            charset: 0,
            panose: [0; 10],
        }
    }

    pub(crate) fn encode(&self) -> Option<Vec<u8>> {
        use crate::parts::fonts::{FontFamily as F, FontPitch as P};
        if self.name.is_empty()
            || self.name.contains('\0')
            || self.alternate.is_some_and(|a| a.contains('\0'))
        {
            return None;
        }
        let primary = self.name.encode_utf16().count() + 1;
        let alt = self.alternate.map_or(0, |a| a.encode_utf16().count() + 1);
        let size = 40 + (primary + alt) * 2;
        let length = u8::try_from(size - 1).ok()?;
        let family = match self.family {
            F::Unspecified => 0,
            F::Roman => 1,
            F::Swiss => 2,
            F::Modern => 3,
            F::Script => 4,
            F::Decorative => 5,
            F::Other(x) if x <= 7 => x,
            _ => return None,
        };
        let pitch = match self.pitch {
            P::Default => 0,
            P::Fixed => 1,
            P::Variable => 2,
            P::Other(3) => 3,
            _ => return None,
        };
        let mut bytes = build_ffn(self.name);
        bytes[0] = length;
        bytes[1] = pitch | 0x04 | (family << 4);
        bytes[4] = self.charset;
        bytes[6..16].copy_from_slice(&self.panose);
        if let Some(alternate) = self.alternate {
            bytes[5] = u8::try_from(primary).ok()?;
            for c in alternate.encode_utf16().chain(std::iter::once(0)) {
                bytes.extend(c.to_le_bytes());
            }
        }
        Some(bytes)
    }
}

/// Builder for STTBFFFN (Font Table)
///
/// Collects fonts used in the document and generates a proper STTBFFFN block.
#[derive(Debug, Default)]
pub struct FontTableBuilder {
    fonts: Vec<String>,
}

impl FontTableBuilder {
    /// Create a new builder with default font "Times New Roman"
    #[must_use]
    pub fn new() -> Self {
        let mut b = Self { fonts: Vec::new() };
        b.get_or_add("Times New Roman");
        b
    }

    /// Get the index of a font, inserting it if not present
    pub fn get_or_add(&mut self, name: &str) -> u16 {
        if let Some(idx) = self.fonts.iter().position(|f| f.eq_ignore_ascii_case(name)) {
            return idx as u16;
        }
        self.fonts.push(name.to_string());
        (self.fonts.len() as u16) - 1
    }

    /// Generate the STTBFFFN bytes for all collected fonts (POI-compatible)
    #[must_use]
    pub fn generate(&self) -> Vec<u8> {
        self.generate_with_definitions(&std::collections::BTreeMap::new())
    }
    pub(crate) fn generate_with_definitions(
        &self,
        definitions: &std::collections::BTreeMap<String, Vec<u8>>,
    ) -> Vec<u8> {
        let mut sttbfffn = Vec::new();
        sttbfffn.extend_from_slice(&(self.fonts.len() as u16).to_le_bytes());
        sttbfffn.extend_from_slice(&0u16.to_le_bytes()); // extraDataSz = 0

        for name in &self.fonts {
            if let Some(bytes) = definitions.get(name) {
                sttbfffn.extend_from_slice(bytes);
                continue;
            }
            let ffn = build_ffn(name);
            sttbfffn.extend_from_slice(&ffn);
        }

        sttbfffn
    }
}

/// Build an FFN structure for a given font name (UTF-16LE, zero-terminated)
fn build_ffn(name: &str) -> Vec<u8> {
    // Header is 1+1+2+1+1+10+24 = 40 bytes, name is UTF-16LE with null terminator
    let mut header = vec![0u8; 40];
    // prq=2, fTrueType=1, ff=1 (Roman)
    header[1] = 0x02 | 0x04 | (0x01 << 4);
    // wWeight = 400
    header[2..4].copy_from_slice(&400u16.to_le_bytes());
    // chs = 0 (ANSI)
    header[4] = 0x00;
    // ixchSzAlt = 0 (no alternate)
    header[5] = 0x00;

    // Name UTF-16LE + terminating 0x0000
    let mut name_bytes = Vec::with_capacity((name.len() + 1) * 2);
    for ch in name.encode_utf16() {
        name_bytes.extend_from_slice(&ch.to_le_bytes());
    }
    name_bytes.extend_from_slice(&0u16.to_le_bytes());

    // cbFfnM1 = total length - 1
    let total_len = header.len() + name_bytes.len();
    header[0] = (total_len as u8).wrapping_sub(1);

    let mut ffn = header;
    ffn.extend_from_slice(&name_bytes);
    ffn
}

// [MS-DOC] 2.9.80 and 2.9.82 constrain FFID and FFN on output.
// The unused bit at 0x08 is ignored, whereas 0x80 must be clear.
fn valid_replay_font(font: &crate::parts::fonts::Font) -> bool {
    let ffid = font.ffid();
    ffid & 0x03 != 3
        && (ffid >> 4) <= 5
        && (0..=1000).contains(&font.weight())
        && matches!(
            font.charset(),
            0..=2 | 77 | 128..=130 | 134 | 136 | 161..=163 | 177 | 178 | 186 | 204 | 222 | 238 | 255
        )
}

/// Encode the font table needed when replaying named fonts on a blank DOC.
///
/// The standard entry stays at index zero. Records that ordinary name
/// registration can reconstruct are omitted. An empty result means the
/// replay needs no extra font data. Returns `None` for ambiguous names,
/// unrepresentable records or a table exceeding Word's font limit.
#[must_use]
pub fn replay_font_table<'a>(
    fonts: impl IntoIterator<Item = &'a crate::parts::fonts::Font>,
) -> Option<Vec<u8>> {
    replay_font_table_with_default(None, fonts)
}

/// Encode replay records for a blank DOC, placing the inherited text font
/// at index zero. The blank stylesheet references that index for text
/// without a more specific font. With no inherited font, the ordinary
/// blank document default applies.
///
/// Returns `None` if a referenced record cannot be written, or the same
/// font name would have to refer to different records.
#[must_use]
pub fn replay_font_table_with_default<'a>(
    inherited: Option<&'a crate::parts::fonts::Font>,
    fonts: impl IntoIterator<Item = &'a crate::parts::fonts::Font>,
) -> Option<Vec<u8>> {
    use crate::parts::fonts::MAX_FONTS;
    let mut selected = std::collections::BTreeMap::new();
    for font in inherited.into_iter().chain(fonts) {
        if !valid_replay_font(font) {
            return None;
        }
        if let Some(other) = selected.insert(font.name(), font)
            && other != font
        {
            return None;
        }
    }
    const STANDARD: &str = "Times New Roman";
    let default_name = inherited.map_or(STANDARD, crate::parts::fonts::Font::name);
    let mut table = generate_minimal_font_table();
    let mut count = 1_usize;
    let mut custom = false;
    // Stable name order makes the metadata independent of the source
    // document's font indexes and the order of the replay commands.
    let first = selected.remove(default_name);
    for font in first.into_iter().chain(selected.into_values()) {
        let mut record = FontDefinition {
            name: font.name(),
            alternate: font.alternate_name(),
            charset: font.charset(),
            family: font.family(),
            pitch: font.pitch(),
            panose: font.panose(),
        }
        .encode()?;
        record[1] = font.ffid();
        record[2..4].copy_from_slice(&font.weight().to_le_bytes());
        record[16..40].copy_from_slice(&font.signature());
        if font.name() == default_name {
            if record == table[4..] {
                continue;
            }
            table.truncate(4);
        } else {
            if record == build_ffn(font.name()) {
                continue;
            }
            count += 1;
            if count > MAX_FONTS {
                return None;
            }
        }
        table.extend(record);
        custom = true;
    }
    if !custom {
        return Some(Vec::new());
    }
    table[..2].copy_from_slice(&u16::try_from(count).ok()?.to_le_bytes());
    Some(table)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parts::fonts::FontTable;

    #[test]
    fn replay_accepts_word_font_attributes_at_their_boundaries() {
        for ffid in [0, 0x08, 0x51, 0x56, 0x5e] {
            for weight in [0_i16, 1000] {
                for charset in [
                    0, 1, 2, 77, 128, 129, 130, 134, 136, 161, 162, 163, 177, 178, 186, 204, 222,
                    238, 255,
                ] {
                    let mut data = generate_minimal_font_table();
                    data[5] = ffid;
                    data[6..8].copy_from_slice(&weight.to_le_bytes());
                    data[8] = charset;
                    let parsed = FontTable::parse(&data).unwrap();
                    assert_eq!(replay_font_table(parsed.iter()), Some(data));
                }
            }
        }
    }

    #[test]
    fn replay_keeps_record_flags_weight_and_signature_and_rejects_ambiguity() {
        let mut bytes = generate_minimal_font_table();
        let mut record = build_ffn("Custom");
        record[1] = 0x21;
        record[2..4].copy_from_slice(&700_i16.to_le_bytes());
        record[4] = 2;
        record[16..40].fill(0x45);
        bytes.extend_from_slice(&record);
        bytes[0] = 2;
        let table = FontTable::parse(&bytes).unwrap();
        assert_eq!(replay_font_table(table.iter()), Some(bytes.clone()));
        record[4] = 0;
        bytes.extend_from_slice(&record);
        bytes[0] = 3;
        let ambiguous = FontTable::parse(&bytes).unwrap();
        assert!(replay_font_table(ambiguous.iter()).is_none());
    }
}
