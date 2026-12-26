use sha2::{Digest, Sha256};

fn proto_identifier_byte(byte: u8) -> bool {
    byte.is_ascii_alphanumeric() || byte == b'_'
}

fn skip_proto_space(bytes: &[u8], mut index: usize) -> usize {
    loop {
        while bytes
            .get(index)
            .is_some_and(|byte| byte.is_ascii_whitespace())
        {
            index += 1;
        }
        let Some(next) = skip_proto_comment(bytes, index) else {
            break;
        };
        index = next;
    }
    index
}

fn skip_proto_comment(bytes: &[u8], index: usize) -> Option<usize> {
    if bytes.get(index) == Some(&b'/') && bytes.get(index.saturating_add(1)) == Some(&b'/') {
        let mut cursor = index.saturating_add(2);
        while cursor < bytes.len() && bytes[cursor] != b'\n' {
            cursor += 1;
        }
        return Some(cursor);
    }
    if bytes.get(index) == Some(&b'/') && bytes.get(index.saturating_add(1)) == Some(&b'*') {
        let mut cursor = index.saturating_add(2);
        while cursor.saturating_add(1) < bytes.len() {
            if bytes[cursor] == b'*' && bytes[cursor.saturating_add(1)] == b'/' {
                return Some(cursor.saturating_add(2));
            }
            cursor += 1;
        }
        return None;
    }
    None
}

fn skip_proto_string(bytes: &[u8], index: usize) -> Option<usize> {
    let quote = *bytes.get(index)?;
    if quote != b'"' && quote != b'\'' {
        return None;
    }
    let mut cursor = index.saturating_add(1);
    while cursor < bytes.len() {
        if bytes[cursor] == b'\\' {
            cursor = cursor.saturating_add(2);
        } else if bytes[cursor] == quote {
            return Some(cursor.saturating_add(1));
        } else {
            cursor += 1;
        }
    }
    None
}

fn proto_keyword_at(bytes: &[u8], index: usize, keyword: &[u8]) -> bool {
    bytes
        .get(index..index.saturating_add(keyword.len()))
        .is_some_and(|tail| tail == keyword)
        && (index == 0 || !proto_identifier_byte(bytes[index - 1]))
        && bytes
            .get(index.saturating_add(keyword.len()))
            .is_none_or(|byte| !proto_identifier_byte(*byte))
}

fn proto_balanced_end(bytes: &[u8], opening_brace: usize) -> Option<usize> {
    let mut depth = 0usize;
    let mut index = opening_brace;
    while index < bytes.len() {
        if let Some(next) = skip_proto_comment(bytes, index) {
            index = next;
            continue;
        }
        if let Some(next) = skip_proto_string(bytes, index) {
            index = next;
            continue;
        }
        match bytes[index] {
            b'{' => depth = depth.checked_add(1)?,
            b'}' => {
                depth = depth.checked_sub(1)?;
                if depth == 0 {
                    return index.checked_add(1);
                }
            },
            _ => {},
        }
        index += 1;
    }
    None
}

/// Return one complete proto message at exactly `target_depth`, including
/// nested declarations. Comments, strings, and messages at another nesting
/// depth are lexical context rather than declarations for this lookup; this
/// prevents a commented or unrelated nested message from satisfying a
/// provenance ratchet.
fn proto_message_block_at_depth<'source>(
    source: &'source str,
    name: &str,
    target_depth: usize,
) -> Option<&'source str> {
    let bytes = source.as_bytes();
    let name_bytes = name.as_bytes();
    let mut depth = 0usize;
    let mut index = 0usize;
    let mut found = None;
    while index < bytes.len() {
        if let Some(next) = skip_proto_comment(bytes, index) {
            index = next;
            continue;
        }
        if let Some(next) = skip_proto_string(bytes, index) {
            index = next;
            continue;
        }
        if depth == target_depth && proto_keyword_at(bytes, index, b"message") {
            let mut cursor = skip_proto_space(bytes, index.saturating_add(b"message".len()));
            if bytes
                .get(cursor..cursor.saturating_add(name_bytes.len()))
                .is_some_and(|candidate| candidate == name_bytes)
                && (cursor == 0 || !proto_identifier_byte(bytes[cursor - 1]))
                && bytes
                    .get(cursor.saturating_add(name_bytes.len()))
                    .is_none_or(|byte| !proto_identifier_byte(*byte))
            {
                cursor = skip_proto_space(bytes, cursor.saturating_add(name_bytes.len()));
                if bytes.get(cursor) == Some(&b'{') {
                    let end = proto_balanced_end(bytes, cursor)?;
                    if found.is_some() {
                        return None;
                    }
                    found = Some((index, end));
                    index = end;
                    continue;
                }
            }
        }
        match bytes[index] {
            b'{' => depth = depth.checked_add(1)?,
            b'}' => depth = depth.checked_sub(1)?,
            _ => {},
        }
        index += 1;
    }
    found.and_then(|(start, end)| source.get(start..end))
}

pub(super) fn proto_message_block<'source>(
    source: &'source str,
    name: &str,
) -> Option<&'source str> {
    proto_message_block_at_depth(source, name, 0)
}

pub(super) fn proto_nested_message_block<'source>(
    source: &'source str,
    name: &str,
) -> Option<&'source str> {
    proto_message_block_at_depth(source, name, 1)
}

/// Count one direct field declaration in a message block.
///
/// The search ignores comments and strings and only accepts declarations at
/// the message body's own brace depth. Nested enums/messages and similarly
/// named fields elsewhere therefore cannot satisfy the check.
pub(super) fn proto_field(message_block: &str, declaration: &str) -> usize {
    let bytes = message_block.as_bytes();
    let declaration_bytes = declaration.as_bytes();
    let mut opening_brace = None;
    let mut index = 0usize;
    while index < bytes.len() {
        if let Some(next) = skip_proto_comment(bytes, index) {
            index = next;
            continue;
        }
        if let Some(next) = skip_proto_string(bytes, index) {
            index = next;
            continue;
        }
        if bytes[index] == b'{' {
            opening_brace = Some(index);
            break;
        }
        index += 1;
    }
    let Some(opening_brace) = opening_brace else {
        return 0;
    };

    let mut nested_depth = 0usize;
    let mut matches = 0usize;
    index = opening_brace.saturating_add(1);
    while index < bytes.len() {
        if let Some(next) = skip_proto_comment(bytes, index) {
            index = next;
            continue;
        }
        if let Some(next) = skip_proto_string(bytes, index) {
            index = next;
            continue;
        }
        match bytes[index] {
            b'{' => {
                nested_depth = match nested_depth.checked_add(1) {
                    Some(depth) => depth,
                    None => return matches,
                };
                index += 1;
                continue;
            },
            b'}' => {
                if nested_depth == 0 {
                    break;
                }
                nested_depth -= 1;
                index += 1;
                continue;
            },
            _ => {},
        }
        if nested_depth == 0
            && bytes
                .get(index..index.saturating_add(declaration_bytes.len()))
                .is_some_and(|candidate| candidate == declaration_bytes)
            && (index == 0 || !proto_identifier_byte(bytes[index - 1]))
            && bytes
                .get(index.saturating_add(declaration_bytes.len()))
                .is_none_or(|byte| !proto_identifier_byte(*byte))
        {
            matches = matches.saturating_add(1);
        }
        index += 1;
    }
    matches
}

pub(super) fn sha256_hex(source: &str) -> String {
    Sha256::digest(source.as_bytes())
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect()
}
