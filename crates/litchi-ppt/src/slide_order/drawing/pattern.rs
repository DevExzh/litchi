//! PowerPoint pattern names and monochrome tiles, top row first.
// A one bit selects the foreground color, independent of palette order.

use super::DrawingChange;

// Store the short strings together. Offsets avoid two pointer relocations
// per tile in every application linking the presentation reader.
pub(super) struct Preset {
    mask: [u8; 8],
    start: u16,
    token_len: u8,
    label_len: u8,
}

impl Preset {
    fn token(&self) -> &'static str {
        let start = usize::from(self.start);
        &NAMES[start..start + usize::from(self.token_len)]
    }

    pub(super) fn label(&self) -> &'static str {
        let start = usize::from(self.start) + usize::from(self.token_len);
        &NAMES[start..start + usize::from(self.label_len)]
    }
}

macro_rules! patterns {
    ($(($token:literal, $label:literal, $mask:literal $(,)?)),+ $(,)?) => {
        static NAMES: &str = concat!($($token, $label),+);
        static PRESETS: &[Preset] = &{
            let mut rows = [$(Preset {
                mask: u64::to_be_bytes($mask),
                start: 0,
                token_len: $token.len() as u8,
                label_len: $label.len() as u8,
            }),+];
            let mut i = 0;
            let mut offset = 0;
            while i < rows.len() {
                rows[i].start = offset;
                offset += rows[i].token_len as u16 + rows[i].label_len as u16;
                i += 1;
            }
            assert!(offset as usize == NAMES.len());
            rows
        };
    };
}

patterns![
    ("pct5", "5%", 0x8000_0000_0800_0000),
    ("pct10", "10%", 0x8000_0800_8000_0800),
    ("pct20", "20%", 0x8800_2200_8800_2200),
    ("pct25", "25%", 0x8822_8822_8822_8822),
    ("pct30", "30%", 0xaa44_aa11_aa44_aa11),
    ("pct40", "40%", 0xaa55_aa51_aa55_aa15),
    ("pct50", "50%", 0xaa55_aa55_aa55_aa55),
    ("pct60", "60%", 0xee55_bb55_ee55_bb55),
    ("pct70", "70%", 0x77dd_77dd_77dd_77dd),
    ("pct75", "75%", 0x77ff_ddff_77ff_ddff),
    ("pct80", "80%", 0xefff_feff_efff_feff),
    ("pct90", "90%", 0xffff_fff7_ffff_ff7f),
    ("ltHorz", "Light horizontal", 0xff00_0000_ff00_0000),
    ("ltVert", "Light vertical", 0x8888_8888_8888_8888),
    ("dkHorz", "Dark horizontal", 0xffff_0000_ffff_0000),
    ("dkVert", "Dark vertical", 0xcccc_cccc_cccc_cccc),
    ("narHorz", "Narrow horizontal", 0xff00_ff00_ff00_ff00),
    ("narVert", "Narrow vertical", 0x5555_5555_5555_5555),
    ("dashHorz", "Dashed horizontal", 0xf000_0000_0f00_0000),
    ("dashVert", "Dashed vertical", 0x8080_8080_0808_0808),
    ("ltDnDiag", "Light downward diagonal", 0x8844_2211_8844_2211),
    ("ltUpDiag", "Light upward diagonal", 0x1122_4488_1122_4488),
    ("dkDnDiag", "Dark downward diagonal", 0xcc66_3399_cc66_3399),
    ("dkUpDiag", "Dark upward diagonal", 0x3366_cc99_3366_cc99),
    ("wdDnDiag", "Wide downward diagonal", 0xc1e0_7038_1c0e_0783),
    ("wdUpDiag", "Wide upward diagonal", 0x8307_0e1c_3870_e0c1),
    (
        "dashDnDiag",
        "Dashed downward diagonal",
        0x0000_8844_2211_0000,
    ),
    (
        "dashUpDiag",
        "Dashed upward diagonal",
        0x0000_1122_4488_0000,
    ),
    ("diagCross", "Diagonal cross", 0x8142_2418_1824_4281),
    ("smCheck", "Small checker board", 0x9966_6699_9966_6699),
    ("lgCheck", "Large checker board", 0xf0f0_f0f0_0f0f_0f0f),
    ("smGrid", "Small grid", 0xff88_8888_ff88_8888),
    ("lgGrid", "Large grid", 0xff80_8080_8080_8080),
    ("dotGrid", "Dotted grid", 0xaa00_8000_8000_8000),
    ("smConfetti", "Small confetti", 0x8008_4002_1001_2004),
    ("lgConfetti", "Large confetti", 0xb130_031b_d8c0_0c8d),
    ("horzBrick", "Horizontal brick", 0xff80_8080_ff08_0808),
    ("diagBrick", "Diagonal brick", 0x0102_0408_1824_4281),
    ("solidDmnd", "Solid diamond", 0x1038_7cfe_7c38_1000),
    ("openDmnd", "Outlined diamond", 0x8244_2810_2844_8201),
    ("dotDmnd", "Dotted diamond", 0x8000_2200_0800_2200),
    ("plaid", "Plaid", 0xaa55_aa55_f0f0_f0f0),
    ("sphere", "Sphere", 0x7789_8f8f_7798_f8f8),
    ("weave", "Weave", 0x8854_2245_8814_2251),
    ("divot", "Divot", 0x0010_0810_0080_0180),
    ("shingle", "Shingle", 0x0384_4830_0c02_0101),
    ("wave", "Wave", 0x0018_25c0_0018_25c0),
    ("trellis", "Trellis", 0xff66_ff99_ff66_ff99),
    ("zigZag", "Zig zag", 0x8142_2418_8142_2418),
];

impl DrawingChange {
    /// Resolve a DrawingML preset to a monochrome PowerPoint tile.
    #[must_use]
    pub fn pattern_mask(token: &str) -> Option<[u8; 8]> {
        // Office stores the cross hatch as a large grid.
        let token = if token.eq_ignore_ascii_case("cross") {
            "lgGrid"
        } else {
            token
        };
        PRESETS
            .iter()
            .find(|row| {
                let name = row.token();
                name.eq_ignore_ascii_case(token)
                    || name
                        .strip_prefix("lt")
                        .is_some_and(|n| n.eq_ignore_ascii_case(token))
            })
            .map(|p| p.mask)
    }

    /// Canonical DrawingML spelling of a known tile.
    #[must_use]
    pub fn pattern_name(mask: [u8; 8]) -> Option<&'static str> {
        preset(mask).map(Preset::token)
    }
}

pub(super) fn preset(mask: [u8; 8]) -> Option<&'static Preset> {
    PRESETS.iter().find(|p| p.mask == mask)
}
