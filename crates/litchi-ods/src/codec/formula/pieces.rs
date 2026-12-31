//! Formula text in pieces, for work that has to leave strings, quoted names,
//! references in brackets and arrays alone. Reads the syntax of OpenFormula
//! and that of Excel.

/// A part of a formula: a string, a quoted name, a reference in brackets, a
/// run of characters of a name, number or address, or any other character.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Piece<'a> {
    pub text: &'a str,
    /// Whether it stands between the braces of an array.
    pub in_array: bool,
}

/// Split `formula`. The pieces joined again are the formula.
#[must_use]
pub fn pieces(formula: &str) -> Pieces<'_> {
    Pieces {
        rest: formula,
        in_array: false,
    }
}

/// The pieces that are left of a formula.
#[derive(Debug, Clone)]
pub struct Pieces<'a> {
    rest: &'a str,
    in_array: bool,
}

impl<'a> Iterator for Pieces<'a> {
    type Item = Piece<'a>;

    #[inline(never)]
    fn next(&mut self) -> Option<Piece<'a>> {
        let first = *self.rest.as_bytes().first()?;
        let (text, rest) = self.rest.split_at(first_length(self.rest));
        self.rest = rest;
        if matches!(first, b'{' | b'}') {
            self.in_array = first == b'{';
        }
        Some(Piece {
            text,
            in_array: self.in_array,
        })
    }
}

/// The length of the first piece of `text`.
#[must_use]
#[inline(never)]
pub fn first_length(text: &str) -> usize {
    match word(text) {
        // A character beyond ASCII is part of a word.
        0 => enclosed(text).unwrap_or_else(|| text.len().min(1)),
        length => length,
    }
}

/// The length of the characters of a name, number or address at the start.
#[must_use]
#[inline(never)]
pub fn word(text: &str) -> usize {
    text.bytes()
        .position(|b| {
            !(b.is_ascii_alphanumeric() || matches!(b, b'_' | b'.' | b'$') || !b.is_ascii())
        })
        .unwrap_or(text.len())
}

/// The length of the string, quoted name or reference in brackets at the
/// start. One that does not end takes the rest of the text.
#[must_use]
#[inline(never)]
pub fn enclosed(text: &str) -> Option<usize> {
    let bytes = text.as_bytes();
    let first = *bytes.first()?;
    if matches!(first, b'"' | b'\'') {
        return Some(closing_quote(bytes, 0));
    }
    if first != b'[' {
        return None;
    }
    let (mut at, mut depth) = (0, 0usize);
    while let Some(byte) = bytes.get(at) {
        match byte {
            b'\'' => {
                at = closing_quote(bytes, at);
                continue;
            },
            b'[' => depth += 1,
            b']' => depth -= 1,
            _ => {},
        }
        at += 1;
        if depth == 0 {
            break;
        }
    }
    Some(at)
}

/// The position after the quote that ends the one at `at`; two quotes stand
/// for one of the text.
#[inline(never)]
fn closing_quote(bytes: &[u8], at: usize) -> usize {
    let mark = bytes[at];
    let mut at = at + 1;
    while let Some(byte) = bytes.get(at) {
        at += 1;
        if *byte == mark {
            if bytes.get(at) != Some(&mark) {
                return at;
            }
            at += 1;
        }
    }
    bytes.len()
}

/// Check that the input has closed strings and matching delimiters and
/// does not end in an unfinished operation. This accepts producer functions
/// and missing function arguments without trying to evaluate the expression.
#[must_use]
pub fn complete(text: &str) -> bool {
    let mut stack = Vec::new();
    let mut quote = 0;
    let mut last = 0;
    for c in text.bytes() {
        if quote != 0 {
            // A doubled quote closes and immediately opens the same string.
            if c == quote {
                quote = 0;
            }
            continue;
        }
        match c {
            b'"' | b'\'' => quote = c,
            b'(' => stack.push(b')'),
            b'{' => stack.push(b'}'),
            b'[' => stack.push(b']'),
            b')' | b'}' | b']' => {
                if stack.pop() != Some(c) || b"+-*/^&<>=:~".contains(&last) {
                    return false;
                }
            },
            _ if c.is_ascii_whitespace() => continue,
            _ => {},
        }
        last = c;
    }
    quote == 0 && stack.is_empty() && last != 0 && !b"+-*/^&<>=:~;,|".contains(&last)
}

#[cfg(test)]
mod tests {
    use super::pieces;

    #[test]
    fn strings_names_brackets_and_arrays_are_whole() {
        let text = r#"SUM('It''s'!$A1;{1;"}"|2};[$'a]''b'.A1]&"it's ""x""";T[[#All],[x]])"#;
        let all: Vec<_> = pieces(text).collect();
        assert_eq!(all.iter().map(|p| p.text).collect::<String>(), text);
        for whole in [
            "'It''s'",
            "$A1",
            "[$'a]''b'.A1]",
            r#""it's ""x""""#,
            "[[#All],[x]]",
        ] {
            assert!(all.iter().any(|p| p.text == whole), "{whole} in {all:?}");
        }
        let array: String = all.iter().filter(|p| p.in_array).map(|p| p.text).collect();
        assert_eq!(array, r#"{1;"}"|2"#);
        for open in ["'a;b", "\"a", "[a;'b]", "é'"] {
            assert_eq!(pieces(open).map(|p| p.text).collect::<String>(), open);
        }
    }
}
