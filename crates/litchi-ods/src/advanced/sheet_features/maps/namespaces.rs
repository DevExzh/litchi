//! Map edits require conventional namespace names throughout both XML parts.

use super::{CALCEXT, OFFICE, STYLE, TABLE};
use crate::advanced::{FO, TEXT};
use litchi_odf_common::namespace::OFNS;

/// Whether both parts use the namespace spellings needed by cell maps.
/// Repeating the same binding on a local element is harmless.
#[must_use]
pub fn map_namespaces(content: &str, styles: Option<&str>) -> bool {
    compatible(content) && styles.is_none_or(compatible)
}

#[inline(never)]
fn compatible(xml: &str) -> bool {
    static PAIRS: &[(&str, &str)] = &[
        ("table", TABLE),
        ("style", STYLE),
        ("fo", FO),
        ("calcext", CALCEXT),
        ("office", OFFICE),
        ("text", TEXT),
        ("of", OFNS),
    ];
    // Inspect declarations only. A potential conflict in text, a comment or
    // another attribute must not disable editing of the real worksheet.
    for (at, _) in xml.match_indices("xmlns") {
        if !xml
            .as_bytes()
            .get(at.wrapping_sub(1))
            .is_some_and(u8::is_ascii_whitespace)
        {
            continue;
        }
        let suffix = &xml[at + 5..];
        let Some((name, rest)) = suffix.split_once('=') else {
            continue;
        };
        let name = name.trim_end();
        let prefix = if name.is_empty() {
            ""
        } else if let Some(prefix) = name.strip_prefix(':') {
            prefix
        } else {
            continue;
        };
        let rest = rest.trim_start();
        let Some(quote @ (b'"' | b'\'')) = rest.as_bytes().first().copied() else {
            continue;
        };
        let Some((value, _)) = rest[1..].split_once(char::from(quote)) else {
            continue;
        };
        let Ok(value) = quick_xml::escape::unescape(value) else {
            return false;
        };
        if PAIRS
            .iter()
            .any(|&(p, uri)| (prefix == p) != (value == uri))
            && let Some(start) = xml[..at].rfind('<')
            && !xml[start + 1..].starts_with(['!', '?', '/'])
            && let Ok((_, attrs, _)) = super::super::tag_parts(&xml[start..])
            && attrs
                .iter()
                .any(|(key, uri)| key == &xml[at..at + 5 + name.len()] && uri == &value)
        {
            return false;
        }
    }
    true
}
