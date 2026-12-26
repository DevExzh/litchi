use super::super::{
    lexed_source::{rust_block_comment_end, rust_code_marker_count, rust_route_literal_end},
    production_codec_guard::source::production_codec_source,
};

/// Count an exact private or crate-visible route declaration.
///
/// Route constants are implementation details. Accept a private declaration
/// or restricted `pub(...)` visibility, but reject a public item; checking the
/// complete trimmed line avoids accepting `const NAME ...` as a substring of
/// `pub const NAME ...`. The lexical count also keeps declaration text in
/// comments and string literals from satisfying the marker.
pub(super) fn rust_non_public_declaration_count(source: &str, declaration: &str) -> usize {
    let Some(expected) = rust_declaration_item(declaration) else {
        return 0;
    };
    let production = production_codec_source(source);
    let candidates = production
        .lines()
        .filter_map(rust_declaration_item)
        .filter(|line| *line == expected)
        .count();
    if candidates == 1 && rust_code_marker_count(source, expected) == 1 {
        1
    } else {
        0
    }
}

/// Strip a Rust item's visibility while rejecting an unrestricted `pub`
/// declaration.  Restricted forms such as `pub(crate)`, `pub(super)`, and
/// `pub(in crate::pages)` remain implementation details and are accepted by
/// the numeric-route ratchet.
fn rust_declaration_item(declaration: &str) -> Option<&str> {
    let declaration = declaration.trim();
    if declaration.starts_with("pub ") {
        return None;
    }
    if let Some(rest) = declaration.strip_prefix("pub(") {
        let end = rest.find(") ")?;
        return Some(&rest[end + 2..]);
    }
    Some(declaration)
}

/// Count one exact Rust string literal in production code. Unlike a marker
/// count, this intentionally matches the literal token itself: generated
/// include paths are strings, but a comment or another literal containing the
/// same text must not satisfy the generated module boundary.
pub(super) fn rust_string_literal_count(source: &str, expected: &str) -> usize {
    let production = production_codec_source(source);
    let source = production.as_ref();
    let bytes = source.as_bytes();
    let expected = expected.as_bytes();
    let mut count = 0usize;
    let mut cursor = 0usize;
    while cursor < bytes.len() {
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'/') {
            cursor = bytes[cursor..]
                .iter()
                .position(|byte| *byte == b'\n')
                .map_or(bytes.len(), |offset| cursor + offset + 1);
            continue;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            cursor = rust_block_comment_end(bytes, cursor);
            continue;
        }
        let Some(end) = rust_route_literal_end(bytes, cursor) else {
            cursor += 1;
            continue;
        };
        if bytes.get(cursor..end) == Some(expected) {
            count = count.saturating_add(1);
        }
        cursor = end;
    }
    count
}
