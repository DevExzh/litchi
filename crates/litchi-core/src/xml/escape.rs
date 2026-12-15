// The five escaped characters are all ASCII, so they are single identical
// bytes in UTF-8 and can never appear inside a multi-byte sequence. A plain
// left-to-right byte scan is therefore exactly equivalent to the previous
// Aho-Corasick automaton: every pattern is one byte, no two patterns can
// match at the same position, and replacement text is never rescanned.

/// Escape XML special characters.
///
/// # Examples
///
/// ```
/// use litchi_core::xml::escape_xml;
/// assert_eq!(escape_xml("a & b"), "a &amp; b");
/// assert_eq!(escape_xml("<tag>\"hello\"</tag>"), "&lt;tag&gt;&quot;hello&quot;&lt;/tag&gt;");
/// ```
#[inline]
pub fn escape_xml(s: &str) -> String {
    let bytes = s.as_bytes();
    let mut specials = litchi_simd::xml_escape_positions(bytes);
    let Some(first) = specials.next() else {
        return s.to_string();
    };
    let mut out = String::with_capacity(s.len() + 16);
    let mut cursor = 0;
    for special in std::iter::once(first).chain(specials) {
        // `special` and `cursor` are char boundaries because every matched
        // byte is ASCII.
        if cursor != special {
            out.push_str(&s[cursor..special]);
        }
        out.push_str(match bytes[special] {
            b'&' => "&amp;",
            b'<' => "&lt;",
            b'>' => "&gt;",
            b'"' => "&quot;",
            _ => "&apos;",
        });
        cursor = special + 1;
    }
    out.push_str(&s[cursor..]);
    out
}

// The five entities share only the leading `&` and no entity is a prefix of
// another, so at any position at most one entity can match. Matching the
// single applicable entity at each `&` and never rescanning replacement text
// is therefore exactly equivalent to leftmost-longest automaton semantics.
const ENTITIES: [(&str, &str); 5] = [
    ("&amp;", "&"),
    ("&lt;", "<"),
    ("&gt;", ">"),
    ("&quot;", "\""),
    ("&apos;", "'"),
];

// Short values and adjacent references need only a few byte comparisons.
// The fixed prefix keeps the vector search off that path.
#[inline]
fn find_ampersand(bytes: &[u8]) -> Option<usize> {
    let Some((head, rest)) = bytes.split_first_chunk::<16>() else {
        return bytes.iter().position(|&byte| byte == b'&');
    };
    head.iter()
        .position(|&byte| byte == b'&')
        .or_else(|| memchr::memchr(b'&', rest).map(|index| head.len() + index))
}

/// Unescape XML special characters.
///
/// Replaces the five standard XML entities with their corresponding characters.
/// Unknown or malformed entities are left unchanged.
///
/// # Examples
///
/// ```
/// use litchi_core::xml::unescape_xml;
/// assert_eq!(unescape_xml("&lt;a &amp; b&gt;"), "<a & b>");
/// assert_eq!(unescape_xml("&quot;hello&apos;"), "\"hello'");
/// assert_eq!(unescape_xml("&amp;lt;"), "&lt;"); // &amp; is matched first
/// assert_eq!(unescape_xml("a & b"), "a & b"); // unchanged
/// assert_eq!(unescape_xml("&invalid;"), "&invalid;"); // unknown entity
/// assert_eq!(unescape_xml("&amp"), "&amp"); // incomplete, no semicolon
/// ```
#[inline]
pub fn unescape_xml(s: &str) -> String {
    let bytes = s.as_bytes();
    let Some(first) = find_ampersand(bytes) else {
        return s.to_string();
    };
    let mut out = String::with_capacity(s.len());
    out.push_str(&s[..first]);
    let mut cursor = first;
    while cursor < bytes.len() {
        let rest = &s[cursor..];
        if let Some((entity, replacement)) =
            ENTITIES.iter().find(|(entity, _)| rest.starts_with(entity))
        {
            out.push_str(replacement);
            cursor += entity.len();
        } else {
            out.push('&');
            cursor += 1;
        }
        // `cursor` stays on a char boundary: it advances past either an
        // ASCII `&` or a complete ASCII entity.
        match find_ampersand(&bytes[cursor..]) {
            Some(relative) => {
                out.push_str(&s[cursor..cursor + relative]);
                cursor += relative;
            },
            None => {
                out.push_str(&s[cursor..]);
                break;
            },
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::{escape_xml, unescape_xml};

    #[test]
    fn escape_matches_every_special_byte_without_rescanning() {
        assert_eq!(escape_xml(""), "");
        assert_eq!(escape_xml("plain"), "plain");
        assert_eq!(escape_xml("&<>\"'"), "&amp;&lt;&gt;&quot;&apos;");
        assert_eq!(escape_xml("&&"), "&amp;&amp;");
        assert_eq!(
            escape_xml("caf\u{00E9} & \u{1F600}"),
            "caf\u{00E9} &amp; \u{1F600}"
        );
        // The ampersand in a literal "&lt;" is escaped, not preserved.
        assert_eq!(escape_xml("&lt;"), "&amp;lt;");
    }

    #[test]
    fn unescape_matches_leftmost_longest_without_rescanning() {
        assert_eq!(unescape_xml(""), "");
        assert_eq!(unescape_xml("plain"), "plain");
        // "&amp;lt;" decodes to the literal text "&lt;", never to "<".
        assert_eq!(unescape_xml("&amp;lt;"), "&lt;");
        assert_eq!(unescape_xml("&amp;amp;"), "&amp;");
        assert_eq!(unescape_xml("&amp;&amp;"), "&&");
        assert_eq!(unescape_xml("&"), "&");
        assert_eq!(unescape_xml("&&amp;"), "&&");
        assert_eq!(unescape_xml("&amp;&invalid;&lt;"), "&&invalid;<");
        assert_eq!(
            unescape_xml("caf\u{00E9}&lt;\u{1F600}"),
            "caf\u{00E9}<\u{1F600}"
        );
    }

    #[test]
    fn escape_and_unescape_round_trip() {
        for value in ["a & b", "<tag>\"x\"</tag>", "'", "&lt;already&gt;", "plain"] {
            assert_eq!(unescape_xml(&escape_xml(value)), value);
        }
    }

    #[test]
    fn mixed_text_matches_character_wise_replacement() {
        let mut seed = 0x4d95_2d1b_u32;
        let pieces = [
            "a", "🤔", "裂", "é", "\0", "'", "<", "&", ">", "\"", "&amp;", "&amp;lt;", "&bad;",
            "&quo",
        ];
        for len in 0..=257 {
            let mut input = String::new();
            while input.len() < len {
                seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
                input.push_str(pieces[seed as usize % pieces.len()]);
            }
            let mut expected = String::new();
            for c in input.chars() {
                match c {
                    '<' => expected.push_str("&lt;"),
                    '>' => expected.push_str("&gt;"),
                    '&' => expected.push_str("&amp;"),
                    '\'' => expected.push_str("&apos;"),
                    '"' => expected.push_str("&quot;"),
                    _ => expected.push(c),
                }
            }
            assert_eq!(escape_xml(&input), expected);
            assert_eq!(unescape_xml(&expected), input);
            let mut raw = input.as_str();
            let mut decoded = String::new();
            while let Some(ch) = raw.chars().next() {
                if let Some((name, value)) = super::ENTITIES
                    .iter()
                    .find(|(name, _)| raw.starts_with(name))
                {
                    raw = &raw[name.len()..];
                    decoded.push_str(value);
                } else {
                    raw = &raw[ch.len_utf8()..];
                    decoded.push(ch);
                }
            }
            assert_eq!(unescape_xml(&input), decoded);
        }
    }
}
