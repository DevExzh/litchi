//! Glyph positions in symbol runs bypass both Windows and Macintosh
//! code pages. Preserve paragraph, tab and line break bytes.

pub(crate) fn glyphs(face: &str) -> Option<fn(u8) -> char> {
    match face {
        "Symbol" => Some(symbol),
        "Monotype Sorts" => Some(sorts),
        "Zapf Dingbats" => Some(dingbat),
        "Wingdings" => Some(wingding),
        _ => None,
    }
}

fn symbol(byte: u8) -> char {
    // Symbol glyph order, retaining the private-use extender and logo.
    const UPPER: &str = "ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ";
    const LOWER: &str = "αβχδεφγηιϕκλμνοπθρστυϖωξψζ";
    const HIGH: &str = concat!(
        "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓",
        "°±″≥×∝∂•÷≠≡≈…⏐⎯↵",
        "ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉",
        "∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓",
        "◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪",
        "\u{f8ff}〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭ÿ",
    );
    let (table, first) = match byte {
        b'A'..=b'Z' => (UPPER, b'A'),
        b'a'..=b'z' => (LOWER, b'a'),
        0xa0..=0xff => (HIGH, 0xa0),
        b'"' => return '∀',
        b'$' => return '∃',
        b'\'' => return '∍',
        b'*' => return '∗',
        b'-' => return '−',
        b'@' => return '≅',
        b'\\' => return '∴',
        b'^' => return '⊥',
        0x60 => return '\u{f8e5}',
        b'~' => return '∼',
        _ => return char::from(byte),
    };
    table
        .chars()
        .nth(usize::from(byte - first))
        .unwrap_or_else(|| char::from(byte))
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
    char::from_u32(value).unwrap_or_else(|| char::from(byte))
}

/// Wingdings glyph order for printable codes starting at 0x21.
fn wingding(byte: u8) -> char {
    const GLYPHS: [char; 223] = [
        '✏', '✂', '✁', '👓', '🔔', '🔔', '✐', '☎', '✆', '✉', '☎', '📪', '📫', '📬', '📭', '📁',
        '📂', '📄', '📄', '📄', '▯', '⌛', '⌨', '🐯', '⌨', '💻', '⌨', '💾', '💾', '✇', '✍', '✍',
        '✌', '👌', '👍', '👎', '☜', '☞', '☝', '☟', '✋', '☺', '😐', '☹', '💣', '☠', '⚐', '🚩', '✈',
        '☼', '💧', '❄', '✞', '✞', '✝', '✠', '✡', '☪', '☯', 'ॐ', '☸', '♈', '♉', '♊', '♋', '♌',
        '♍', '♎', '♏', '♐', '♑', '♒', '♓', '&', '&', '●', '❍', '■', '➡', '❑', '❑', '❒', '⬧',
        '⧫', '◆', '❖', '⬥', '⌧', '⍓', '⌘', '❀', '✿', '❝', '❞', '▯', '⓪', '①', '②', '③', '④', '⑤',
        '⑥', '⑦', '⑧', '⑨', '⑩', '⓿', '❶', '❷', '❸', '❹', '❺', '❻', '❼', '❽', '❾', '❿', '⚛', '⚛',
        '⚛', '⚛', '⚛', '⚛', '⚛', '⚛', '·', '❿', '▪', '○', '⭕', '⭕', '◉', '◎', '○', '▪', '◻', '✦',
        '✦', '★', '✶', '✴', '✹', '✵', '⌖', '⌖', '⟡', '⌑', '⟡', '○', '✰', '🕐', '🕑', '🕒', '🕓',
        '🕔', '🕕', '🕖', '🕗', '🕘', '🕙', '🕚', '🕛', '↵', '↳', '↰', '↱', '↻', '↺', '↺', '↻',
        '✢', '✢', '❃', '❃', '❃', '❃', '❃', '❃', '❃', '❃', '⌫', '⌦', '⇦', '➢', '⇧', '⇩', '⇦', '➲',
        '⇧', '⇩', '⇦', '⇨', '⇧', '⇩', '⬀', '⬁', '⬃', '⬂', '⇦', '➔', '⇧', '⇩', '⬀', '⬁', '⬃', '⬂',
        '⇦', '⟨', '⟧', '⇩', '⬄', '⇳', '⬀', '⬁', '⬃', '⬂', '▭', '▫', '✗', '✓', '☒', '☑', 'ÿ',
    ];
    match byte.checked_sub(0x21) {
        Some(index) => GLYPHS[usize::from(index)],
        None => char::from(byte),
    }
}

/// MonotypeSorts glyph order for printable codes starting at 0x21.
fn sorts(byte: u8) -> char {
    const GLYPHS: [char; 223] = [
        '✁', '✀', '✃', '✄', 'ɠ', '✆', '☢', '✈', '✉', '☛', '☞', '✌', '✍', '✎', '✏', '✐', '✑', '✒',
        '✓', '✔', '✕', '✖', '✗', '✘', '✙', '✚', '✛', '✜', '✝', '✞', '✟', '✠', '✡', '✢', '✣', '✤',
        '✥', '✦', '✧', '★', '✩', '✪', '✫', '✬', '✭', '✮', '✯', '✰', '✶', '✲', '✱', '✱', '✵', '✶',
        '✷', '✸', '✹', '✺', '✻', '✼', '✽', '✾', '✿', '❀', '❁', '❂', '❃', '❄', '❅', '❆', '❇', '❈',
        '❉', '❊', '❋', '●', '◯', '⬛', '❏', '❐', '❑', '❒', '▲', '▼', '◆', '❖', '◗', '❘', '❙', '❚',
        '❛', '❜', '❝', '❞', '\u{7f}', '❨', '❩', '(', ')', '〈', '〉', '⟨', '⟩', '❰', '❱', '[', ']',
        '{', '}', '\u{8e}', '\u{8f}', '\u{90}', '\u{91}', '\u{92}', '\u{93}', '\u{94}', '\u{95}',
        '\u{96}', '\u{97}', '\u{98}', '\u{99}', '\u{9a}', '\u{9b}', '\u{9c}', '\u{9d}', '\u{9e}',
        '\u{9f}', '\u{a0}', '❡', '❢', '❣', '❤', '❥', '❦', '❧', '♣', '♦', '♥', '♠', '①', '②', '③',
        '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩', '❶', '❷', '❸', '❹', '❺', '❻', '❼', '❽', '❾', '❿', '➀',
        '➁', '➂', '➃', '➄', '➅', '➆', '➇', '➈', '➉', '❶', '❷', '❸', '❹', '❺', '❻', '❼', '❽', '❾',
        '❿', '➜', '→', '↔', '↕', '➘', '➙', '➚', '➛', '➜', '➝', '➞', '➟', '➠', '➡', '➢', '➣', '➤',
        '➥', '➦', '➧', '➨', '➩', '➪', '➫', '➬', '➭', '➮', '➯', 'ð', '➱', '➲', '➳', '➴', '➵', '➶',
        '➷', '➼', '➹', '➺', '➻', '➼', '➽', '➾', 'ÿ',
    ];
    match byte.checked_sub(0x21) {
        Some(index) => GLYPHS[usize::from(index)],
        None => char::from(byte),
    }
}
