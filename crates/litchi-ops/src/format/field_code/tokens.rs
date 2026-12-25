//! Word field operands. Retain offsets so edits can leave unselected tokens,
//! switches and whitespace in the original instruction.

use std::borrow::Cow;

#[cfg(any(feature = "doc", feature = "docx"))]
pub(in crate::format) type Token<'a> = (usize, &'a str);

fn close(c: char) -> Option<char> {
    match c {
        '"' => Some('"'),
        '“' => Some('”'),
        _ => None,
    }
}

fn quoted_end(s: &str, delimiter: char) -> Option<usize> {
    let mut iter = s.char_indices();
    while let Some((i, c)) = iter.next() {
        if c == delimiter {
            return Some(i + c.len_utf8());
        }
        if c == '\\' {
            iter.next();
        }
    }
    None
}

#[cfg(any(feature = "doc", feature = "docx"))]
pub(in crate::format) fn unclosed(tokens: &[Token<'_>]) -> bool {
    let Some((_, last)) = tokens.last() else {
        return false;
    };
    let mut chars = last.chars();
    chars
        .next()
        .and_then(close)
        .is_some_and(|end| quoted_end(chars.as_str(), end).is_none())
}

/// A switch occupies two characters even when either space is omitted.
/// Only IF comparisons split bare words at an operator. Literal braces are
/// kept as a single operand, including switches and quotes inside them.
#[cfg(any(feature = "doc", feature = "docx"))]
pub(in crate::format) fn words(code: &str) -> impl Iterator<Item = Token<'_>> {
    let mut rest = code;
    let mut comparison = false;
    let mut first = true;
    std::iter::from_fn(move || {
        rest = rest.trim_start();
        let at = code.len() - rest.len();
        let c = rest.chars().next()?;
        let len = if let Some(delimiter) = close(c) {
            quoted_end(&rest[c.len_utf8()..], delimiter).map_or(rest.len(), |n| n + c.len_utf8())
        } else if c == '\\' {
            rest.chars().nth(1).map_or(1, |next| 1 + next.len_utf8())
        } else if c == '{' {
            let mut depth = 1usize;
            let mut end = 1;
            while let Some(ch) = rest[end..].chars().next() {
                end += ch.len_utf8();
                if let Some(q) = close(ch) {
                    end += quoted_end(&rest[end..], q).unwrap_or(rest.len() - end);
                } else if ch == '{' {
                    depth += 1;
                } else if ch == '}' {
                    depth -= 1;
                    if depth == 0 {
                        break;
                    }
                }
            }
            end
        } else if comparison && matches!(c, '<' | '>' | '=') {
            comparison = false;
            if ["<=", ">=", "<>"].iter().any(|s| rest.starts_with(s)) {
                2
            } else {
                1
            }
        } else {
            rest.find(|ch: char| {
                ch.is_whitespace()
                    || matches!(ch, '\\' | '"' | '“' | '{')
                    || comparison && matches!(ch, '<' | '>' | '=')
            })
            .unwrap_or(rest.len())
        };
        let (token, tail) = rest.split_at(len);
        rest = tail;
        if first {
            first = false;
            comparison = token.eq_ignore_ascii_case("IF");
        }
        Some((at, token))
    })
}

pub(in crate::format) fn decoded(text: &str) -> Cow<'_, str> {
    let Some(c) = text.chars().next() else {
        return Cow::Borrowed(text);
    };
    let Some(end) = close(c) else {
        return Cow::Borrowed(text);
    };
    let rest = &text[c.len_utf8()..];
    if quoted_end(rest, end) != Some(rest.len()) {
        return Cow::Borrowed(text);
    }
    let body = &rest[..rest.len() - end.len_utf8()];
    if !body.contains('\\') {
        return Cow::Borrowed(body);
    }
    let mut chars = body.chars().peekable();
    let mut out = String::with_capacity(body.len());
    while let Some(ch) = chars.next() {
        if ch == '\\'
            && chars
                .peek()
                .is_some_and(|c| matches!(c, '\\' | '"') || *c == end)
        {
            out.push(chars.next().unwrap_or(ch));
        } else {
            out.push(ch);
        }
    }
    Cow::Owned(out)
}

pub(in crate::format) fn quoted(text: &str) -> String {
    let mut out = String::with_capacity(text.len() + 2);
    out.push('"');
    for c in text.chars() {
        if matches!(c, '\\' | '"') {
            out.push('\\');
        }
        out.push(c);
    }
    out.push('"');
    out
}

pub(in crate::format) fn named(name: &str, quote: bool) -> String {
    if quote || name.contains(['"', '\\', '“', '{']) || name.contains(char::is_whitespace) {
        quoted(name)
    } else {
        name.to_owned()
    }
}
