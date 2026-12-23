//! Shared source ratchet for focused codec production boundaries.

use std::borrow::Cow;

/// Focused codecs may only use owned message helpers in tests. The
/// archive-header encoder uses caller-buffered bounded encoding.
pub(crate) const FORBIDDEN_MESSAGE_MARKERS: &[&str] = &[
    "prost::",
    "prost ::",
    "prost as",
    "Message::decode",
    "Message :: decode",
    "Message::merge",
    "Message :: merge",
    "decode_length_delimited",
    "encode_to_vec",
    "try_encode_to_vec",
    "encode_length_delimited",
    "Message::encode",
    "Message :: encode",
    // These are lower-level Prost trait operations. They are not used by
    // the focused codecs today, but keeping their qualified forms here
    // prevents a production call from hiding behind an otherwise innocuous
    // helper name.
    "Message::encode_raw",
    "Message :: encode_raw",
    "Message::encoded_len",
    "Message :: encoded_len",
    "Message::merge_field",
    "Message :: merge_field",
    "Message::merge_length_delimited",
    "Message :: merge_length_delimited",
    "merge_length_delimited",
];

/// Generated Buffa's owned-view surface is not an ingress boundary. The
/// focused codecs may force a borrowed lazy or eager view after their own
/// strict preflight, but they must not retain a
/// `Bytes`-backed `OwnedView`, convert it into an owned generated message, or
/// ask a generated view to allocate an encoded byte container. Keep these
/// markers specific to Buffa's ownership helpers instead of banning every
/// `encode` call: `try_encode_bounded` is the archive-header codec's private,
/// caller-buffered encoder and remains production-authorized.
pub(crate) const FORBIDDEN_BUFFA_OWNERSHIP_MARKERS: &[&str] = &[
    "OwnedView",
    "from_owned",
    "to_owned_message",
    "to_owned_from_source",
    "decode_view_handle",
    "encode_to_bytes",
    "try_encode_to_bytes",
    // Owned-message/eager convenience entry points are not an ingress
    // boundary. A focused codec may force a borrowed `decode_view` only after
    // strict preflight; it must not materialize an owned message or bypass
    // explicit view validation through one of these helpers.
    "decode_from_slice",
    "merge_from_slice",
    "decode_reader",
    "decode_length_delimited_reader",
    "decode_view_with_options",
    "decode_with_options",
    // Keep the generic eager message merge/decode entry points covered too;
    // the existing `decode_length_delimited` marker covers that companion
    // API while these two methods have distinct names. Direct view decoding
    // remains separately audited by the archive ingress test because the
    // private encoder's source validation may use a view without owning it.
    "decode::<",
    "merge::<",
    // Focused codecs consistently construct Buffa options through their
    // private `buffa()` adapter; keep inferred generic calls covered even
    // when the caller omits a turbofish.
    "buffa().decode(",
    "buffa().merge(",
];

/// Scan every Rust item for the retired runtime, including test oracles.
pub(crate) fn uses_retired_runtime(source: &str) -> bool {
    rust_code_only(source)
        .split(|byte| !byte.is_ascii_alphanumeric() && *byte != b'_')
        .any(|word| {
            matches!(
                word,
                b"prost" | b"prost_build" | b"prost_derive" | b"prost_types"
            )
        })
}

/// Return whether the production portion of a codec contains a forbidden
/// generated-code ingress marker.
///
/// Search code bytes only.  A marker in a documentation comment or a fixture
/// string must not turn an otherwise valid production codec into a false
/// positive, while comments/strings are replaced with spaces so a marker
/// cannot be assembled across a removed span.  The build script uses this
/// same predicate for the focused Pages hidden-state boundary.
pub(crate) fn has_forbidden_codec_marker(source: &str) -> bool {
    if uses_retired_runtime(source) {
        return true;
    }
    let production = production_codec_source(source);
    let code = rust_code_only(production.as_ref());
    FORBIDDEN_MESSAGE_MARKERS
        .iter()
        .chain(FORBIDDEN_BUFFA_OWNERSHIP_MARKERS)
        .any(|marker| {
            code.windows(marker.len())
                .any(|window| window == marker.as_bytes())
        })
}

/// Replace Rust comments and literals with spaces while preserving all code
/// bytes.  This is intentionally a small lexical filter rather than a line
/// or declaration-order heuristic: the ratchet only needs to know whether a
/// marker occurs in executable/source code, and must remain stable when items
/// are reordered or reformatted.
fn rust_code_only(source: &str) -> Vec<u8> {
    let bytes = source.as_bytes();
    let mut code = bytes.to_vec();
    let mut cursor = 0usize;
    while cursor < bytes.len() {
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'/') {
            let start = cursor;
            cursor += 2;
            while cursor < bytes.len() && bytes[cursor] != b'\n' {
                cursor += 1;
            }
            blank_bytes(&mut code, start..cursor);
            continue;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            let start = cursor;
            cursor = skip_block_comment(bytes, cursor);
            blank_bytes(&mut code, start..cursor);
            continue;
        }
        if let Some(end) = rust_literal_end(bytes, cursor) {
            blank_bytes(&mut code, cursor..end);
            cursor = end;
            continue;
        }
        cursor += 1;
    }
    code
}

fn blank_bytes(bytes: &mut [u8], range: std::ops::Range<usize>) {
    for byte in bytes.get_mut(range).into_iter().flatten() {
        if *byte != b'\n' && *byte != b'\r' {
            *byte = b' ';
        }
    }
}

fn skip_block_comment(bytes: &[u8], mut cursor: usize) -> usize {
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

/// Return the end of a Rust literal beginning at `cursor`.
fn rust_literal_end(bytes: &[u8], cursor: usize) -> Option<usize> {
    let (quote, hashes) = if bytes.get(cursor) == Some(&b'r')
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
        let end = char_literal_end(bytes, cursor)?;
        return Some(end + 1);
    } else if bytes.get(cursor) == Some(&b'b') && bytes.get(cursor + 1) == Some(&b'\'') {
        let end = char_literal_end(bytes, cursor + 1)?;
        return Some(end + 2);
    } else {
        return None;
    };

    if hashes != 0 || bytes.get(quote) == Some(&b'"') && cursor != quote {
        let mut probe = quote + 1;
        while probe < bytes.len() {
            if bytes[probe] == b'"'
                && bytes
                    .get(probe + 1..probe + 1 + hashes)
                    .is_some_and(|tail| tail.iter().all(|byte| *byte == b'#'))
            {
                return Some(probe + 1 + hashes);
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

/// Return the first byte of the item controlled by a test-only `cfg`
/// attribute that starts on `cursor`'s source line.
///
/// The matcher accepts equivalent token spacing and predicates such as
/// `cfg(any(test))` or `cfg(all(test, feature = "..."))`, but deliberately
/// keeps `cfg(any(test, feature = "..."))` in production because that item can
/// be active outside tests. Attribute and comment scanning is lexical, so a
/// bracket in a string or comment cannot terminate the attribute early.
fn cfg_test_attribute_item_start(source: &str, cursor: usize) -> Option<usize> {
    let bytes = source.as_bytes();
    let mut attribute_start = cursor;
    while bytes
        .get(attribute_start)
        .is_some_and(|byte| matches!(byte, b' ' | b'\t' | b'\r'))
    {
        attribute_start += 1;
    }
    if bytes
        .get(attribute_start..attribute_start.saturating_add(2))
        .is_none_or(|prefix| prefix != b"#[")
    {
        return None;
    }
    let attribute_end = rust_attribute_end(bytes, attribute_start)?;
    if !cfg_attribute_is_test_only(&source[attribute_start..attribute_end]) {
        return None;
    }
    Some(skip_rust_trivia(source, attribute_end))
}

fn rust_attribute_end(bytes: &[u8], opening: usize) -> Option<usize> {
    let mut depth = 1usize;
    let mut cursor = opening.saturating_add(2);
    while cursor < bytes.len() {
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'/') {
            return None;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            cursor = rust_block_comment_end(bytes, cursor);
            if cursor >= bytes.len() {
                return None;
            }
            continue;
        }
        if let Some(end) = rust_literal_end(bytes, cursor) {
            cursor = end;
            continue;
        }
        match bytes[cursor] {
            b'[' => depth = depth.checked_add(1)?,
            b']' => {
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

fn cfg_attribute_is_test_only(attribute: &str) -> bool {
    let Some(compact) = compact_cfg_attribute(attribute) else {
        return false;
    };
    let Some(expression) = compact
        .strip_prefix(b"#[cfg(")
        .and_then(|value| value.strip_suffix(b")]"))
    else {
        return false;
    };
    cfg_expression_requires_test(expression)
}

fn compact_cfg_attribute(attribute: &str) -> Option<Vec<u8>> {
    let bytes = attribute.as_bytes();
    let mut compact = Vec::with_capacity(bytes.len());
    let mut cursor = 0usize;
    while cursor < bytes.len() {
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'/') {
            return None;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            cursor = rust_block_comment_end(bytes, cursor);
            if cursor >= bytes.len() {
                return None;
            }
            continue;
        }
        if let Some(end) = rust_literal_end(bytes, cursor) {
            compact.extend_from_slice(&bytes[cursor..end]);
            cursor = end;
            continue;
        }
        if !bytes[cursor].is_ascii_whitespace() {
            compact.push(bytes[cursor]);
        }
        cursor += 1;
    }
    Some(compact)
}

/// Return whether a cfg expression necessarily implies the `test` cfg.
/// Unknown predicates are treated as ordinary production conditions. This
/// gives `all(test, ...)` the useful test-only behavior while preventing an
/// `any(test, feature = ...)` oracle from being masked.
fn cfg_expression_requires_test(expression: &[u8]) -> bool {
    let mut parser = CfgExpressionParser {
        bytes: expression,
        cursor: 0,
    };
    parser
        .parse_expression()
        .filter(|_| parser.cursor == expression.len())
        .unwrap_or(false)
}

struct CfgExpressionParser<'source> {
    bytes: &'source [u8],
    cursor: usize,
}

impl CfgExpressionParser<'_> {
    fn parse_expression(&mut self) -> Option<bool> {
        let start = self.cursor;
        while self
            .bytes
            .get(self.cursor)
            .is_some_and(|byte| byte.is_ascii_alphanumeric() || *byte == b'_')
        {
            self.cursor += 1;
        }
        if start == self.cursor {
            return None;
        }
        let name = &self.bytes[start..self.cursor];
        if self.bytes.get(self.cursor) == Some(&b'=') {
            self.cursor += 1;
            self.skip_cfg_value()?;
            return Some(false);
        }
        if self.bytes.get(self.cursor) != Some(&b'(') {
            return Some(name == b"test");
        }

        self.cursor += 1;
        let mut saw_argument = false;
        let mut any_requires_test = true;
        let mut all_requires_test = false;
        loop {
            if self.bytes.get(self.cursor) == Some(&b')') {
                self.cursor += 1;
                break;
            }
            let requires_test = self.parse_expression()?;
            saw_argument = true;
            any_requires_test &= requires_test;
            all_requires_test |= requires_test;
            if self.bytes.get(self.cursor) == Some(&b',') {
                self.cursor += 1;
                if self.bytes.get(self.cursor) == Some(&b')') {
                    self.cursor += 1;
                    break;
                }
                continue;
            }
            if self.bytes.get(self.cursor) == Some(&b')') {
                self.cursor += 1;
                break;
            }
            return None;
        }

        match name {
            b"any" => Some(saw_argument && any_requires_test),
            b"all" => Some(saw_argument && all_requires_test),
            b"not" => Some(false),
            _ => Some(false),
        }
    }

    fn skip_cfg_value(&mut self) -> Option<()> {
        let mut nesting = 0usize;
        while let Some(byte) = self.bytes.get(self.cursor).copied() {
            if let Some(end) = rust_literal_end(self.bytes, self.cursor) {
                self.cursor = end;
                continue;
            }
            match byte {
                b'(' | b'[' | b'{' => {
                    nesting = nesting.checked_add(1)?;
                    self.cursor += 1;
                },
                b')' | b',' if nesting == 0 => return Some(()),
                b')' | b']' | b'}' => {
                    nesting = nesting.checked_sub(1)?;
                    self.cursor += 1;
                },
                _ => self.cursor += 1,
            }
        }
        Some(())
    }
}

fn skip_rust_trivia(source: &str, mut cursor: usize) -> usize {
    let bytes = source.as_bytes();
    loop {
        while bytes.get(cursor).is_some_and(u8::is_ascii_whitespace) {
            cursor += 1;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'/') {
            cursor = bytes[cursor..]
                .iter()
                .position(|byte| *byte == b'\n')
                .map_or(bytes.len(), |offset| cursor + offset + 1);
            continue;
        }
        if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
            let next = rust_block_comment_end(bytes, cursor);
            if next == cursor {
                return cursor;
            }
            cursor = next;
            continue;
        }
        return cursor;
    }
}

fn rust_block_comment_end(bytes: &[u8], mut cursor: usize) -> usize {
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

/// Return the production portion of a focused codec source file.
///
/// The generated-Prost builders and differential oracles intentionally live
/// below test-only `cfg` items. Keep those fixtures out of the production
/// ratchet while preserving every production item, including the small
/// test-only allocation probes that a few codecs place near their imports.
pub(crate) fn production_codec_source(source: &str) -> Cow<'_, str> {
    let mut production = String::with_capacity(source.len());
    let mut cursor = 0;
    let mut removed_test_item = false;

    while cursor < source.len() {
        if let Some(item_start) = cfg_test_attribute_item_start(source, cursor) {
            removed_test_item = true;
            cursor = skip_cfg_test_item(source, item_start);
            continue;
        }
        let line_end = source[cursor..]
            .find('\n')
            .map_or(source.len(), |offset| cursor + offset + 1);
        let line = &source[cursor..line_end];
        production.push_str(line);
        cursor = line_end;
    }

    if removed_test_item {
        Cow::Owned(production)
    } else {
        Cow::Borrowed(source)
    }
}

/// Skip one Rust item immediately following a standalone test-only `cfg`
/// attribute. This intentionally handles the item forms used by the codecs:
/// functions, modules, constants, and `thread_local!` blocks. Strings and
/// comments are tokenized so fixture braces do not terminate the item early.
fn skip_cfg_test_item(source: &str, mut cursor: usize) -> usize {
    let bytes = source.as_bytes();
    while cursor < bytes.len() && bytes[cursor].is_ascii_whitespace() {
        cursor += 1;
    }

    let mut braces = 0usize;
    let mut parentheses = 0usize;
    let mut brackets = 0usize;
    let mut saw_brace = false;
    let mut mode = LexMode::Normal;
    while cursor < bytes.len() {
        match mode {
            LexMode::Normal => match bytes[cursor] {
                b'/' if bytes.get(cursor + 1) == Some(&b'/') => {
                    mode = LexMode::LineComment;
                    cursor += 2;
                },
                b'/' if bytes.get(cursor + 1) == Some(&b'*') => {
                    mode = LexMode::BlockComment(1);
                    cursor += 2;
                },
                b'b' if bytes.get(cursor + 1) == Some(&b'"') => {
                    mode = LexMode::String;
                    cursor += 2;
                },
                b'r' | b'b' if raw_string_hashes(bytes, cursor).is_some() => {
                    let hashes = raw_string_hashes(bytes, cursor).expect("checked above");
                    mode = LexMode::RawString(hashes);
                    cursor += if bytes[cursor] == b'b' {
                        3 + hashes
                    } else {
                        2 + hashes
                    };
                },
                b'"' => {
                    mode = LexMode::String;
                    cursor += 1;
                },
                b'\'' => {
                    if let Some(end) = char_literal_end(bytes, cursor) {
                        cursor = end + 1;
                    } else {
                        // A lifetime or label is not a character literal.
                        cursor += 1;
                    }
                },
                b'{' => {
                    saw_brace = true;
                    braces += 1;
                    cursor += 1;
                },
                b'}' if saw_brace => {
                    braces = braces.saturating_sub(1);
                    cursor += 1;
                    if braces == 0 {
                        while bytes.get(cursor).is_some_and(u8::is_ascii_whitespace) {
                            cursor += 1;
                        }
                        if bytes.get(cursor) == Some(&b';') {
                            cursor += 1;
                        }
                        return cursor;
                    }
                },
                b'(' => {
                    parentheses += 1;
                    cursor += 1;
                },
                b')' => {
                    parentheses = parentheses.saturating_sub(1);
                    cursor += 1;
                },
                b'[' => {
                    brackets += 1;
                    cursor += 1;
                },
                b']' => {
                    brackets = brackets.saturating_sub(1);
                    cursor += 1;
                },
                b';' if !saw_brace && parentheses == 0 && brackets == 0 => {
                    return cursor + 1;
                },
                _ => cursor += 1,
            },
            LexMode::LineComment => {
                cursor += 1;
                if bytes.get(cursor.wrapping_sub(1)) == Some(&b'\n') {
                    mode = LexMode::Normal;
                }
            },
            LexMode::BlockComment(mut depth) => {
                if bytes.get(cursor) == Some(&b'/') && bytes.get(cursor + 1) == Some(&b'*') {
                    depth += 1;
                    cursor += 2;
                    mode = LexMode::BlockComment(depth);
                } else if bytes.get(cursor) == Some(&b'*') && bytes.get(cursor + 1) == Some(&b'/') {
                    depth -= 1;
                    cursor += 2;
                    mode = if depth == 0 {
                        LexMode::Normal
                    } else {
                        LexMode::BlockComment(depth)
                    };
                } else {
                    cursor += 1;
                }
            },
            LexMode::String => {
                if bytes[cursor] == b'\\' {
                    cursor = cursor.saturating_add(2);
                } else {
                    let terminator = bytes[cursor] == b'"';
                    cursor += 1;
                    if terminator {
                        mode = LexMode::Normal;
                    }
                }
            },
            LexMode::RawString(hashes) => {
                if bytes[cursor] == b'"'
                    && bytes
                        .get(cursor + 1..cursor + 1 + hashes)
                        .is_some_and(|tail| tail.iter().all(|byte| *byte == b'#'))
                {
                    cursor += 1 + hashes;
                    mode = LexMode::Normal;
                } else {
                    cursor += 1;
                }
            },
        }
    }
    cursor
}

#[derive(Clone, Copy)]
enum LexMode {
    Normal,
    LineComment,
    BlockComment(usize),
    String,
    RawString(usize),
}

fn raw_string_hashes(bytes: &[u8], cursor: usize) -> Option<usize> {
    let prefix = match bytes.get(cursor) {
        Some(b'r') => cursor + 1,
        Some(b'b') if bytes.get(cursor + 1) == Some(&b'r') => cursor + 2,
        _ => return None,
    };
    let mut quote = prefix;
    while bytes.get(quote) == Some(&b'#') {
        quote += 1;
    }
    (bytes.get(quote) == Some(&b'"')).then_some(quote - prefix)
}

/// Return the closing quote for a Rust character literal that starts at
/// `cursor`, if the token is a character literal rather than a lifetime or
/// label.
///
/// The source slicer is intentionally a tiny lexer rather than a Rust parser,
/// but it still needs to distinguish `'{'` and `b'{'` from `'label:`.  A
/// lifetime starts with an identifier and has no immediate closing quote;
/// escaped and punctuation character literals can be scanned until their
/// unescaped quote.  Newlines terminate the scan because they are not valid
/// in Rust character literals.
fn char_literal_end(bytes: &[u8], cursor: usize) -> Option<usize> {
    let first = *bytes.get(cursor + 1)?;
    if first.is_ascii_alphanumeric() || first == b'_' {
        return (bytes.get(cursor + 2) == Some(&b'\'')).then_some(cursor + 2);
    }

    let mut escaped = false;
    let mut probe = cursor + 1;
    while let Some(byte) = bytes.get(probe).copied() {
        if byte == b'\n' || byte == b'\r' {
            return None;
        }
        if escaped {
            escaped = false;
        } else if byte == b'\\' {
            escaped = true;
        } else if byte == b'\'' {
            return Some(probe);
        }
        probe += 1;
    }
    None
}
