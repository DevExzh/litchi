//! Handwritten sources split into code, comments and literals, kept while the
//! source rules look for their markers.

use std::{cell::RefCell, rc::Rc};

use super::production_codec_source;

/// A source without its test items, and which of its bytes are code.
struct LexedSource {
    source: String,
    production: String,
    /// Bytes outside comments.
    code: Vec<bool>,
    /// Bytes outside comments and literals.
    marker_start: Vec<bool>,
}

thread_local! {
    /// The sources lexed last, newest first. A rule looks for many markers in
    /// one source, and lexing it again for each took most of this script's
    /// time.
    static LEXED: RefCell<Vec<Rc<LexedSource>>> = const { RefCell::new(Vec::new()) };
}

impl LexedSource {
    fn of(source: &str) -> Rc<Self> {
        const KEPT: usize = 4;
        LEXED.with_borrow_mut(|kept| {
            let lexed = match kept.iter().position(|lexed| lexed.source == source) {
                Some(index) => kept.remove(index),
                None => Rc::new(Self::new(source)),
            };
            kept.insert(0, Rc::clone(&lexed));
            kept.truncate(KEPT);
            lexed
        })
    }

    fn new(source: &str) -> Self {
        let production = production_codec_source(source).into_owned();
        let (code, marker_start) = rust_code_maps(production.as_bytes());
        Self {
            source: source.to_owned(),
            production,
            code,
            marker_start,
        }
    }
}

/// Count a route marker only when it starts in production Rust code and does
/// not cross a comment. String literals remain searchable because a few route
/// markers intentionally include a literal type name; a marker that starts
/// inside a literal is rejected. `production_codec_source` removes complete
/// `#[cfg(test)]` items before the lexical pass.
pub(super) fn rust_code_marker_count(source: &str, marker: &str) -> usize {
    rust_code_marker_offsets(source, marker).len()
}

fn rust_code_marker_offsets(source: &str, marker: &str) -> Vec<usize> {
    if marker.is_empty() {
        return Vec::new();
    }

    let lexed = LexedSource::of(source);
    lexed
        .production
        .match_indices(marker)
        .filter_map(|(start, _)| {
            let end = start.checked_add(marker.len())?;
            (lexed.marker_start.get(start).copied().unwrap_or(false)
                && lexed
                    .code
                    .get(start..end)
                    .is_some_and(|span| span.iter().all(|is_code| *is_code)))
            .then_some(start)
        })
        .collect()
}

fn rust_code_maps(bytes: &[u8]) -> (Vec<bool>, Vec<bool>) {
    let mut code = vec![false; bytes.len()];
    let mut marker_start = vec![false; bytes.len()];
    let mut cursor = 0usize;

    while cursor < bytes.len() {
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'/') {
            cursor += 2;
            while cursor < bytes.len() && bytes[cursor] != b'\n' {
                cursor += 1;
            }
            continue;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            let mut depth = 1usize;
            cursor += 2;
            while cursor < bytes.len() && depth != 0 {
                if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
                    depth = depth.saturating_add(1);
                    cursor += 2;
                } else if bytes.get(cursor) == Some(&b'*') && bytes.get(cursor + 1) == Some(&b'/') {
                    depth = depth.saturating_sub(1);
                    cursor += 2;
                } else {
                    cursor += 1;
                }
            }
            continue;
        }

        if let Some(end) = rust_route_literal_end(bytes, cursor) {
            for is_code in &mut code[cursor..end] {
                *is_code = true;
            }
            cursor = end;
            continue;
        }

        code[cursor] = true;
        marker_start[cursor] = true;
        cursor += 1;
    }

    (code, marker_start)
}

/// Check a marker within the body of the one function carrying `declaration`.
/// This keeps strict wrapper/cross-check pairs associated without depending on
/// item order or line layout.  The small brace scanner skips comments and Rust
/// literals so fixture text cannot manufacture a function boundary.
#[cfg(test)]
pub(super) fn rust_function_body_contains_marker(
    source: &str,
    declaration: &str,
    marker: &str,
) -> bool {
    let production = production_codec_source(source);
    let source = production.as_ref();
    let Some(start) = rust_code_marker_offsets(source, declaration)
        .first()
        .copied()
    else {
        return false;
    };
    let signature_start = start.saturating_add(declaration.len());
    let Some(opening_brace) = rust_code_opening_brace(source, signature_start) else {
        return false;
    };
    let Some(end) = rust_braced_item_end(source, opening_brace) else {
        return false;
    };
    rust_code_marker_count(&source[opening_brace..end], marker) != 0
}

#[cfg(test)]
fn rust_code_opening_brace(source: &str, mut cursor: usize) -> Option<usize> {
    let bytes = source.as_bytes();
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
        if let Some(end) = rust_route_literal_end(bytes, cursor) {
            cursor = end;
            continue;
        }
        if bytes[cursor] == b'{' {
            return Some(cursor);
        }
        cursor += 1;
    }
    None
}

#[cfg(test)]
fn rust_braced_item_end(source: &str, opening_brace: usize) -> Option<usize> {
    let bytes = source.as_bytes();
    let mut depth = 0usize;
    let mut cursor = opening_brace;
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
        if let Some(end) = rust_route_literal_end(bytes, cursor) {
            cursor = end;
            continue;
        }
        match bytes[cursor] {
            b'{' => depth = depth.checked_add(1)?,
            b'}' => {
                depth = depth.checked_sub(1)?;
                if depth == 0 {
                    return cursor.checked_add(1);
                }
            },
            _ => {},
        }
        cursor += 1;
    }
    None
}

pub(super) fn rust_block_comment_end(bytes: &[u8], mut cursor: usize) -> usize {
    let mut depth = 0usize;
    while cursor < bytes.len() {
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            depth = depth.saturating_add(1);
            cursor += 2;
        } else if bytes.get(cursor) == Some(&b'*') && bytes.get(cursor + 1) == Some(&b'/') {
            depth = depth.saturating_sub(1);
            cursor += 2;
            if depth == 0 {
                return cursor;
            }
        } else {
            cursor += 1;
        }
    }
    cursor
}

/// Return the end of a Rust string, byte string, raw string, character, or
/// byte-character literal beginning at `cursor`. Lifetimes are left in normal
/// code so a `'name` token cannot hide a route marker.
pub(super) fn rust_route_literal_end(bytes: &[u8], cursor: usize) -> Option<usize> {
    let (quote, raw_hashes) = if bytes.get(cursor) == Some(&b'r')
        || (bytes.get(cursor) == Some(&b'b') && bytes.get(cursor + 1) == Some(&b'r'))
    {
        let prefix = if bytes[cursor] == b'b' {
            cursor + 2
        } else {
            cursor + 1
        };
        let mut quote = prefix;
        while bytes.get(quote) == Some(&b'#') {
            quote += 1;
        }
        (bytes.get(quote) == Some(&b'"')).then_some((quote, quote - prefix))?
    } else if bytes.get(cursor) == Some(&b'"') {
        (cursor, 0)
    } else if bytes.get(cursor) == Some(&b'b') && bytes.get(cursor + 1) == Some(&b'"') {
        (cursor + 1, 0)
    } else if bytes.get(cursor) == Some(&b'\'') {
        let end = rust_route_char_end(bytes, cursor)?;
        return Some(end);
    } else if bytes.get(cursor) == Some(&b'b') && bytes.get(cursor + 1) == Some(&b'\'') {
        let end = rust_route_char_end(bytes, cursor + 1)?;
        return Some(end);
    } else {
        return None;
    };

    if raw_hashes != 0 || bytes.get(quote) == Some(&b'"') && cursor != quote {
        let mut probe = quote + 1;
        while probe < bytes.len() {
            if bytes[probe] == b'"'
                && bytes
                    .get(probe + 1..probe + 1 + raw_hashes)
                    .is_some_and(|tail| tail.iter().all(|byte| *byte == b'#'))
            {
                return Some(probe + 1 + raw_hashes);
            }
            probe += 1;
        }
        return Some(bytes.len());
    }

    let mut probe = quote + 1;
    while probe < bytes.len() {
        if bytes[probe] == b'\\' {
            probe = probe.saturating_add(2);
        } else if bytes[probe] == b'"' {
            return Some(probe + 1);
        } else {
            probe += 1;
        }
    }
    Some(bytes.len())
}

fn rust_route_char_end(bytes: &[u8], quote: usize) -> Option<usize> {
    let first = *bytes.get(quote + 1)?;
    if (first.is_ascii_alphanumeric() || first == b'_') && bytes.get(quote + 2) != Some(&b'\'') {
        return None;
    }

    let mut probe = quote + 1;
    while probe < bytes.len() {
        if bytes[probe] == b'\n' || bytes[probe] == b'\r' {
            return None;
        }
        if bytes[probe] == b'\\' {
            probe = probe.saturating_add(2);
        } else if bytes[probe] == b'\'' {
            return Some(probe + 1);
        } else {
            probe += 1;
        }
    }
    None
}
