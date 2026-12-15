//! Context-aware escaping for literal text embedded in Markdown output.

use std::borrow::Cow;

/// Escape literal inline or block text for the CommonMark/GFM-compatible
/// dialect emitted by Litchi.
///
/// Renderer-owned delimiters, HTML tags, and equation delimiters must be added
/// after this function is called. The input is borrowed when no escaping is
/// required.
#[must_use]
pub fn text(input: &str) -> Cow<'_, str> {
    // All syntax characters are ASCII. Copy untouched spans together,
    // including any multibyte scalars, and allocate only at the first escape.
    let mut line_start = 0;
    let mut literal_start = 0;
    let mut output = String::new();
    for (index, byte) in input.bytes().enumerate() {
        if byte == b'\n' {
            line_start = index + 1;
        } else if needs_backslash(input, line_start, index, char::from(byte)) {
            if literal_start == 0 {
                output.reserve(input.len().saturating_add(8));
            }
            output.push_str(&input[literal_start..index]);
            output.push('\\');
            output.push(char::from(byte));
            literal_start = index + 1;
        }
    }
    if literal_start == 0 {
        Cow::Borrowed(input)
    } else {
        output.push_str(&input[literal_start..]);
        Cow::Owned(output)
    }
}

/// Remove manual breaks outside the visible content of a complete block.
/// Horizontal whitespace on a content line is retained.
#[must_use]
pub fn trim_block_breaks(input: &str) -> &str {
    let is_break = |c| matches!(c, '\r' | '\n' | '\x0b' | '\u{2028}');
    let leading = input.len() - input.trim_start().len();
    let trailing = input.trim_end().len();
    if leading > trailing {
        return if input.contains(is_break) { "" } else { input };
    }
    let start = input[..leading]
        .rmatch_indices(is_break)
        .next()
        .map_or(0, |(at, c)| at + c.len());
    let end = input[trailing..]
        .find(is_break)
        .map_or(input.len(), |at| trailing + at);
    &input[start..end]
}

/// Escape a complete literal paragraph. Only manual breaks between its
/// contents receive the selected Markdown spelling.
#[must_use]
pub fn paragraph(input: &str, style: crate::LineBreakStyle) -> Cow<'_, str> {
    let input = trim_block_breaks(input);
    let marks = ['\r', '\n', '\x0b', '\u{2028}'];
    if !input.contains(marks) {
        return text(input);
    }
    let separator = match style {
        crate::LineBreakStyle::Soft => "\n",
        crate::LineBreakStyle::Hard => "\\\n",
    };
    let mut output = String::with_capacity(input.len());
    let mut start = 0;
    for (at, c) in input.match_indices(marks) {
        if at < start {
            continue;
        }
        output.push_str(&text(&input[start..at]));
        output.push_str(separator);
        start = at + c.len();
        if c == "\r" && input.as_bytes().get(start) == Some(&b'\n') {
            start += 1;
        }
    }
    output.push_str(&text(&input[start..]));
    Cow::Owned(output)
}

/// Escape the literal text of an ATX heading. A manual break is a space in
/// soft mode and an inline HTML break in hard mode.
#[must_use]
pub fn heading(input: &str, style: crate::LineBreakStyle) -> Cow<'_, str> {
    let Some(first) = input.find(['\r', '\n', '\x0b', '\u{2028}']) else {
        return text(input);
    };
    let mut output = text(&input[..first]).into_owned();
    let mut chars = input[first..].chars().peekable();
    while let Some(c) = chars.next() {
        if matches!(c, '\r' | '\n' | '\x0b' | '\u{2028}') {
            if c == '\r' {
                chars.next_if_eq(&'\n');
            }
            output.push_str(match style {
                crate::LineBreakStyle::Soft => " ",
                crate::LineBreakStyle::Hard => "<br>",
            });
        } else {
            if is_markup(c) {
                output.push('\\');
            }
            output.push(c);
        }
    }
    Cow::Owned(output)
}

/// Encode a URI for use in an angle-bracket Markdown link destination.
///
/// `CommonMark` permits balanced parentheses in this form, but whitespace,
/// control characters, angle brackets, and backslashes would terminate or
/// alter the destination. Those bytes are percent-encoded. Existing URI
/// punctuation and UTF-8 text are otherwise retained.
#[must_use]
pub fn link_destination(input: &str) -> Cow<'_, str> {
    const HEX: &[u8; 16] = b"0123456789ABCDEF";

    let special_index = input.as_bytes().iter().position(|byte| {
        byte.is_ascii_control()
            || byte.is_ascii_whitespace()
            || matches!(*byte, b'<' | b'>' | b'\\')
    });
    let Some(first_special) = special_index else {
        return Cow::Borrowed(input);
    };

    let mut output = String::with_capacity(input.len().saturating_add(8));
    output.push_str(&input[..first_special]);
    let mut literal_start = first_special;
    for (index, &byte) in input.as_bytes().iter().enumerate().skip(first_special) {
        if byte.is_ascii_control()
            || byte.is_ascii_whitespace()
            || matches!(byte, b'<' | b'>' | b'\\')
        {
            output.push_str(&input[literal_start..index]);
            output.push('%');
            output.push(char::from(HEX[usize::from(byte >> 4)]));
            output.push(char::from(HEX[usize::from(byte & 0x0f)]));
            literal_start = index.saturating_add(1);
        }
    }
    output.push_str(&input[literal_start..]);
    Cow::Owned(output)
}

/// Escape a Markdown link title placed between double quotes.
///
/// Line endings are normalized to spaces because a title cannot span a
/// source line. Quotes and backslashes are escaped with a backslash.
#[must_use]
pub fn link_title(input: &str) -> Cow<'_, str> {
    if !input
        .bytes()
        .any(|byte| matches!(byte, b'"' | b'\\' | b'\r' | b'\n'))
    {
        return Cow::Borrowed(input);
    }
    let mut output = String::with_capacity(input.len().saturating_add(4));
    let mut characters = input.chars().peekable();
    while let Some(character) = characters.next() {
        match character {
            '"' | '\\' => {
                output.push('\\');
                output.push(character);
            },
            '\r' => {
                if characters.peek() == Some(&'\n') {
                    characters.next();
                }
                output.push(' ');
            },
            '\n' => output.push(' '),
            other => output.push(other),
        }
    }
    Cow::Owned(output)
}

fn needs_backslash(input: &str, line_start: usize, index: usize, character: char) -> bool {
    is_markup(character)
        || (matches!(character, '.' | ')') && is_ordered_list_delimiter(input, line_start, index))
}

fn is_markup(character: char) -> bool {
    matches!(
        character,
        '\\' | '`'
            | '*'
            | '_'
            | '{'
            | '}'
            | '['
            | ']'
            | '<'
            | '>'
            | '&'
            | '#'
            | '+'
            | '-'
            | '!'
            | '|'
            | '~'
            | '='
            | '$'
    )
}

fn is_ordered_list_delimiter(input: &str, line_start: usize, index: usize) -> bool {
    // At most three spaces and nine digits can precede a delimiter.
    if index - line_start > 12 {
        return false;
    }
    let prefix = &input[line_start..index];
    let indent = prefix.bytes().take_while(|byte| *byte == b' ').count();
    if indent > 3 {
        return false;
    }
    let digits = &prefix[indent..];
    (1..=9).contains(&digits.len())
        && digits.bytes().all(|byte| byte.is_ascii_digit())
        && input[index + 1..]
            .chars()
            .next()
            .is_none_or(char::is_whitespace)
}

#[cfg(test)]
mod tests {
    use super::{link_destination, link_title, text};
    use std::borrow::Cow;

    #[test]
    fn escapes_ascii_syntax_at_unicode_boundaries_and_literal_list_markers() {
        assert_eq!(
            text("α*β\n  123. 中\n1) 👋!"),
            "α\\*β\n  123\\. 中\n1\\) 👋\\!"
        );
        assert!(matches!(text("ä.β\n    123. 紙"), Cow::Borrowed(_)));
    }

    #[test]
    fn hard_breaks_have_text_on_both_sides() {
        let hard = crate::LineBreakStyle::Hard;
        assert_eq!(super::paragraph("End\n", hard), "End");
        assert_eq!(super::paragraph("\n", hard), "");
        assert_eq!(super::paragraph("\r\nA\nB\n \t", hard), "A\\\nB");
        assert_eq!(super::paragraph("End\\\n", hard), r"End\\");
    }

    #[test]
    fn borrows_plain_text() {
        assert!(matches!(text("plain text."), Cow::Borrowed(_)));
    }

    #[test]
    fn escapes_inline_and_block_syntax_without_changing_line_breaks() {
        assert_eq!(
            text("# title\n1. item\n> quote\n[a] *b* <tag> \\ | $x$"),
            "\\# title\n1\\. item\n\\> quote\n\\[a\\] \\*b\\* \\<tag\\> \\\\ \\| \\$x\\$"
        );
    }

    #[test]
    fn does_not_escape_periods_outside_ordered_list_starts() {
        assert_eq!(text("Version 1.2\nA 1. item"), "Version 1.2\nA 1. item");
    }

    #[test]
    fn escapes_commonmark_ordered_markers_with_zero_to_three_spaces() {
        assert_eq!(
            text("1. zero\n 2) one\n  003. two\n   42) three"),
            "1\\. zero\n 2\\) one\n  003\\. two\n   42\\) three"
        );
    }

    #[test]
    fn handles_commonmark_digit_limits_and_end_of_line_markers() {
        assert_eq!(
            text("999999999. valid\n999999999)\n1000000000. ordinary\n1000000000) ordinary"),
            "999999999\\. valid\n999999999\\)\n1000000000. ordinary\n1000000000) ordinary"
        );
    }

    #[test]
    fn leaves_nonmarkers_unchanged_without_corrupting_digits() {
        assert_eq!(
            text("    1. code\nA1. embedded\n1.nospace\n1)nospace\n１２. unicode digits"),
            "    1. code\nA1. embedded\n1.nospace\n1)nospace\n１２. unicode digits"
        );
    }

    #[test]
    fn escapes_marker_and_unicode_literal_content_independently() {
        assert_eq!(
            text("  7) 漢字 *literal* [連結]"),
            "  7\\) 漢字 \\*literal\\* \\[連結\\]"
        );
    }

    #[test]
    fn escapes_ampersands_that_could_become_character_references() {
        assert_eq!(text("AT&T &copy; &#169;"), "AT\\&T \\&copy; \\&\\#169;");
    }

    #[test]
    fn link_contexts_preserve_uri_punctuation_and_block_delimiter_injection() {
        assert_eq!(
            link_destination("https://example.test/a (b)<c>\\d\n"),
            "https://example.test/a%20(b)%3Cc%3E%5Cd%0A"
        );
        assert_eq!(
            link_title("say \"hi\"\\now\r\nnext"),
            "say \\\"hi\\\"\\\\now next"
        );
    }

    #[test]
    fn link_contexts_borrow_safe_input() {
        assert!(matches!(
            link_destination("https://例.example/a_(b)?x=1&y=2"),
            Cow::Borrowed(_)
        ));
        assert!(matches!(link_title("safe title"), Cow::Borrowed(_)));
    }
}
