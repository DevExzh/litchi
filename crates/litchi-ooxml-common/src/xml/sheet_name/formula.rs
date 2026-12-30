//! Local sheet prefixes in SpreadsheetML and DrawingML formulas.

use super::{Mapping, Rename, order::Span};
use litchi_core::selector::sheet_name_needs_quotes;

/// Result of scanning one formula-like value. The allocation is deferred
/// until a local prefix actually changes; `matched` still records a
/// case-preserving or identity-equivalent match for conservative carriers.
#[derive(Debug)]
pub(super) struct FormulaRenameResult {
    pub(super) text: Option<String>,
    pub(super) matched: bool,
}

/// Rewrite local single-sheet and 3-D prefixes in one pass.
///
/// String constants, structured-reference brackets, and nonzero/external
/// workbook prefixes remain exact. All mappings observe the source formula,
/// so swaps such as `One <-> Two` do not cascade.
pub(super) fn rename_formula_sheets(
    formula: &str,
    mapping: &Mapping<'_>,
    rule: bool,
) -> FormulaRenameResult {
    if !formula.contains('!') || (mapping.renames.is_empty() && !formula.contains(':')) {
        return FormulaRenameResult {
            text: None,
            matched: false,
        };
    }
    let bytes = formula.as_bytes();
    let mut output = None::<String>;
    let mut copied = 0usize;
    let mut index = 0usize;
    let mut matched = false;

    while index < bytes.len() {
        if bytes[index] == b'"' {
            index = quoted_string_end(bytes, index);
            continue;
        }

        let candidate = if bytes[index] == b'\'' {
            quoted_sheet_prefix_end(bytes, index).map(|end| (end, true))
        } else if is_prefix_start(bytes, index) {
            unquoted_sheet_prefix_end(bytes, index).map(|end| (end, false))
        } else {
            None
        };
        if let Some((end, quoted)) = candidate {
            let prefix_end = end - 1;
            let raw = &formula[index..prefix_end];
            if let Some(rewritten) = rewrite_sheet_prefix(raw, quoted, mapping, rule) {
                matched = true;
                if rewritten != raw {
                    let target = output.get_or_insert_with(|| {
                        let mut value = String::with_capacity(formula.len());
                        value.push_str(&formula[..index]);
                        value
                    });
                    if copied != 0 {
                        target.push_str(&formula[copied..index]);
                    }
                    target.push_str(&rewritten);
                    target.push('!');
                    copied = end;
                }
            }
            index = end;
            continue;
        }

        // An indexed workbook prefix has already been consumed above.
        // A table column can itself contain formula-like text.
        if bytes[index] == b'[' {
            let mut depth = 1usize;
            index += 1;
            while index < bytes.len() && depth != 0 {
                match bytes[index] {
                    b'[' => depth += 1,
                    b']' => depth -= 1,
                    b'\'' if matches!(bytes.get(index + 1), Some(b'[' | b']' | b'\'')) => {
                        index += 1;
                    },
                    _ => {},
                }
                index += 1;
            }
            continue;
        }
        let Some(character) = formula[index..].chars().next() else {
            break;
        };
        index += character.len_utf8();
    }

    if let Some(output) = output.as_mut() {
        output.push_str(&formula[copied..]);
    }
    FormulaRenameResult {
        text: output,
        matched,
    }
}

fn quoted_sheet_prefix_end(bytes: &[u8], start: usize) -> Option<usize> {
    let mut index = start + 1;
    while index < bytes.len() {
        if bytes[index] == b'\'' {
            if bytes.get(index + 1) == Some(&b'\'') {
                index += 2;
                continue;
            }
            return (bytes.get(index + 1) == Some(&b'!')).then_some(index + 2);
        }
        index += 1;
    }
    None
}

fn unquoted_sheet_prefix_end(bytes: &[u8], start: usize) -> Option<usize> {
    let mut index = start;
    while bytes.get(index).is_some_and(|byte| is_prefix_byte(*byte)) {
        index += 1;
    }
    (index != start && bytes.get(index) == Some(&b'!')).then_some(index + 1)
}

fn is_prefix_start(bytes: &[u8], start: usize) -> bool {
    is_prefix_byte(bytes[start]) && (start == 0 || !is_prefix_byte(bytes[start - 1]))
}

fn is_prefix_byte(byte: u8) -> bool {
    !byte.is_ascii()
        || byte.is_ascii_alphanumeric()
        || matches!(byte, b'_' | b'.' | b':' | b'$' | b'[' | b']')
}

fn rewrite_sheet_prefix(
    raw: &str,
    quoted: bool,
    mapping: &Mapping<'_>,
    rule: bool,
) -> Option<String> {
    let decoded;
    let prefix = if quoted {
        let inner = raw.strip_prefix('\'')?.strip_suffix('\'')?;
        decoded = if inner.contains("''") {
            std::borrow::Cow::Owned(inner.replace("''", "'"))
        } else {
            std::borrow::Cow::Borrowed(inner)
        };
        decoded.as_ref()
    } else {
        raw
    };
    let (book, sheets) = local_workbook_prefix(prefix)?;
    let (first, last) = sheets
        .split_once(':')
        .map_or((sheets, None), |(first, last)| (first, Some(last)));
    if first.is_empty()
        || last.is_some_and(str::is_empty)
        || last.is_some_and(|last| last.contains(':'))
    {
        return None;
    }

    let mut matched = false;
    let (first, last) = match (mapping.order, last) {
        (Some(order), Some(end)) => match order.adjust(first, end) {
            Span::Deleted => return Some("#REF".into()),
            Span::Changed(a, b) => {
                // Excel reads relative 3-D operands in rules from A1, but
                // single-sheet ones from the start of sqref. An equal pair
                // retains the original base and Excel displays one tab.
                matched = true;
                (a, b.or_else(|| rule.then_some(a)))
            },
            Span::Unchanged => (first, last),
        },
        _ => (first, last),
    };
    let first = mapped_name(first, mapping.renames, &mut matched, mapping.equivalent);
    let last =
        last.map(|last| mapped_name(last, mapping.renames, &mut matched, mapping.equivalent));
    if !matched {
        return None;
    }

    let quote =
        quoted || sheet_name_needs_quotes(first) || last.is_some_and(sheet_name_needs_quotes);
    let mut output = String::with_capacity(raw.len());
    if quote {
        output.push('\'');
    }
    output.push_str(book);
    push_formula_name(&mut output, first, quote);
    if let Some(last) = last {
        output.push(':');
        push_formula_name(&mut output, last, quote);
    }
    if quote {
        output.push('\'');
    }
    Some(output)
}

fn local_workbook_prefix(prefix: &str) -> Option<(&str, &str)> {
    if let Some(rest) = prefix.strip_prefix('[') {
        let close = rest.find(']')?;
        let workbook = &rest[..close];
        if workbook.parse::<u32>().ok()? != 0 {
            return None;
        }
        let book_end = close + 2;
        return Some((&prefix[..book_end], &prefix[book_end..]));
    }
    // Local sheet names cannot contain these characters. Their presence here
    // denotes an external path/book prefix rather than a local sheet.
    if prefix.contains(['[', ']', '\\', '/']) {
        return None;
    }
    Some(("", prefix))
}

fn mapped_name<'a>(
    name: &'a str,
    renames: &'a [Rename<'a>],
    matched: &mut bool,
    equivalent: &dyn Fn(&str, &str) -> bool,
) -> &'a str {
    for rename in renames {
        if equivalent(name, rename.before) {
            *matched = true;
            return rename.after;
        }
    }
    name
}

fn push_formula_name(output: &mut String, name: &str, quoted: bool) {
    if quoted {
        for character in name.chars() {
            output.push(character);
            if character == '\'' {
                output.push('\'');
            }
        }
    } else {
        output.push_str(name);
    }
}

fn quoted_string_end(bytes: &[u8], start: usize) -> usize {
    let mut index = start + 1;
    while index < bytes.len() {
        if bytes[index] == b'"' {
            if bytes.get(index + 1) == Some(&b'"') {
                index += 2;
            } else {
                return index + 1;
            }
        } else {
            index += 1;
        }
    }
    bytes.len()
}
