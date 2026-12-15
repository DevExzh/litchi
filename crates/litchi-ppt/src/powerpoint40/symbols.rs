//! Glyph positions in symbol runs bypass both Windows and Macintosh
//! code pages. Preserve paragraph, tab and line break bytes.

pub(crate) fn glyphs(face: &str) -> Option<fn(u8) -> char> {
    match face {
        "Symbol" | "SymbolMT" => Some(symbol),
        "Monotype Sorts" | "Zapf Dingbats" => Some(dingbat),
        "Wingdings" => Some(wingding),
        _ => None,
    }
}

fn symbol(byte: u8) -> char {
    // Adobe Symbol encoding, indexed in glyph order.
    const UPPER: &str = "ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ";
    const LOWER: &str = "αβχδεφγηιϕκλμνοπθρστυϖωξψζ";
    const HIGH: &str = concat!(
        "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓",
        "°±″≥×∝∂•÷≠≡≈…⏐⎯↵",
        "ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉",
        "∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓",
        "◊⟨®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪",
        "�⟩∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭�",
    );
    let (table, first) = match byte {
        b'A'..=b'Z' => (UPPER, b'A'),
        b'a'..=b'z' => (LOWER, b'a'),
        0xa0..=0xff => (HIGH, 0xa0),
        b'"' => return '∀',
        b'$' => return '∃',
        b'\'' => return '∋',
        b'*' => return '∗',
        b'-' => return '−',
        b'@' => return '≅',
        b'\\' => return '∴',
        b'^' => return '⊥',
        0x60 => return '‾',
        b'~' => return '∼',
        _ => return char::from(byte),
    };
    table.chars().nth(usize::from(byte - first)).unwrap_or('�')
}

fn dingbat(byte: u8) -> char {
    let value = match byte {
        0x25 => return '☎',
        0x2a => return '☛',
        0x2b => return '☞',
        0x48 => return '★',
        0x6c => return '●',
        0x6e => return '■',
        0x73 => return '▲',
        0x74 => return '▼',
        0x75 => return '◆',
        0x77 => return '◗',
        0x21..=0x7e => 0x2701 + u32::from(byte - 0x21),
        0xa8 => return '♣',
        0xa9 => return '♦',
        0xaa => return '♥',
        0xab => return '♠',
        0xac..=0xb5 => 0x2460 + u32::from(byte - 0xac),
        0xd5 => return '→',
        0xd6 => return '↔',
        0xd7 => return '↕',
        0xa1..=0xef | 0xf1..=0xfe => 0x2761 + u32::from(byte - 0xa1),
        _ => return char::from(byte),
    };
    char::from_u32(value).unwrap_or('�')
}

fn wingding(byte: u8) -> char {
    match byte {
        0x00..=0x20 => char::from(byte),
        0x4a => '☺',
        0x4c => '☹',
        0x6c => '●',
        0x6e => '■',
        0xd8 => '➢',
        0xe0 => '⇨',
        0xfc => '✓',
        _ => char::from_u32(0xf000 + u32::from(byte)).unwrap_or('�'),
    }
}
