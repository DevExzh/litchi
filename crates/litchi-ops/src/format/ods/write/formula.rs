//! The formula text of a cell as ODF stores it.

use crate::error::{Code, Result};

/// The stored OpenFormula token of an authored formula: `of:=` is added to
/// a bare expression or one with a leading `=`; a namespaced token
/// (`of:=…`, `oooc:=…`) is kept as written. A reference such as
/// `Sheet1!A2:B3`, which OpenFormula does not have, becomes
/// `[$Sheet1.A2:.B3]`.
///
/// # Errors
///
/// Refuses `!` after a sheet name when no cell or range of cells follows.
pub(super) fn token(text: &str) -> Result<String> {
    let namespaced = text.split_once(":=").is_some_and(|(prefix, _)| {
        !prefix.is_empty() && prefix.bytes().all(|b| b.is_ascii_alphanumeric())
    });
    if namespaced {
        return Ok(text.to_owned());
    }
    let text = text.strip_prefix('=').unwrap_or(text);
    let mut out = String::with_capacity(text.len() + 4);
    out.push_str("of:=");
    if text.contains('!') {
        sheet_references(&mut out, text)?;
    } else {
        out.push_str(text);
    }
    Ok(out)
}

/// Whether a byte can be part of an unquoted name. Letters beyond ASCII can.
fn is_name(b: u8) -> bool {
    b.is_ascii_alphanumeric() || matches!(b, b'_' | b'.') || !b.is_ascii()
}

/// The length of the start of `text` that holds only names and `others`.
fn run(text: &str, others: &[u8]) -> usize {
    let mut bytes = text.bytes();
    bytes
        .position(|b| !is_name(b) && !others.contains(&b))
        .unwrap_or(text.len())
}

#[cold]
fn sheet_references(out: &mut String, text: &str) -> Result<()> {
    let mut rest = text;
    while let Some(&c) = rest.as_bytes().first() {
        // Strings and bracketed references stay; a quoted sheet name or a
        // word can be the start of a reference.
        let end = match c {
            b'"' | b'\'' => closing(rest, c, true),
            b'[' => closing(rest, b']', false),
            b'#' => (1 + run(&rest[1..], b"/") + 1).min(rest.len()),
            c if is_name(c) => run(rest, b""),
            _ => 1,
        };
        let (word, after) = rest.split_at(end);
        // The end of a range before `!` is an intersection.
        let sheet = (c == b'\'' || is_name(c)) && !out.ends_with(':');
        rest = after;
        let Some(area) = after.strip_prefix('!').filter(|_| sheet) else {
            out.push_str(word);
            continue;
        };
        let (area, after) = area.split_at(run(area, b"$:"));
        let (first, last) = match area.split_once(':') {
            Some((first, last)) => (first, last),
            None => (area, ""),
        };
        let mut cells = [first, last]
            .into_iter()
            .take(if area.contains(':') { 2 } else { 1 });
        if after.starts_with('(')
            || !cells.all(|cell| litchi_sheet::Cell::from_a1(&cell.replace('$', "")).is_ok())
        {
            return Err(super::refusal(
                Code::UnsupportedProperty,
                "write a reference to another sheet as [$Sheet1.A2] or [$Sheet1.A2:.B3]",
            ));
        }
        let plain = c == b'\'' || !c.is_ascii_digit() && c != b'_' && !word.contains('.');
        let quote = if plain { "" } else { "'" };
        let corner = if last.is_empty() { "" } else { ":." };
        for part in ["[$", quote, word, quote, ".", first, corner, last, "]"] {
            out.push_str(part);
        }
        rest = after;
    }
    Ok(())
}

/// The length of a string, quoted name or bracketed reference at the start
/// of `text`; a doubled quote stands for one.
fn closing(text: &str, mark: u8, doubled: bool) -> usize {
    let bytes = text.as_bytes();
    let mut at = 1;
    while at < bytes.len() {
        if bytes[at] == mark {
            at += 1;
            if !doubled || bytes.get(at) != Some(&mark) {
                return at;
            }
        }
        at += 1;
    }
    text.len()
}

#[cfg(test)]
mod tests {
    use super::{Code, token};

    #[test]
    fn an_authored_formula_becomes_open_formula() {
        for (text, stored) in [
            ("SUM([.A1:.A2])", "of:=SUM([.A1:.A2])"),
            ("=[.A1]*2", "of:=[.A1]*2"),
            ("of:=[.A1]", "of:=[.A1]"),
            ("oooc:=[.A1]", "oooc:=[.A1]"),
            ("of:=Sheet1!A2", "of:=Sheet1!A2"),
            ("Sheet1.A2", "of:=Sheet1.A2"),
            ("=Sheet1!A2+1", "of:=[$Sheet1.A2]+1"),
            ("SUM(Sheet1!$A2:B$3;1)", "of:=SUM([$Sheet1.$A2:.B$3];1)"),
            ("'It''s'!A1", "of:=[$'It''s'.A1]"),
            ("Q.1!A1&\"Q!A1\"", "of:=[$'Q.1'.A1]&\"Q!A1\""),
            ("ISERROR(#REF!)", "of:=ISERROR(#REF!)"),
            ("[.A1:.B2]![.B1:.C2]", "of:=[.A1:.B2]![.B1:.C2]"),
            ("A1:B2!B1:C2", "of:=A1:B2!B1:C2"),
            ("Q1!A1", "of:=[$Q1.A1]"),
            ("Übersicht!A1", "of:=[$Übersicht.A1]"),
        ] {
            assert_eq!(token(text).unwrap(), stored, "{text}");
        }
        for text in ["Sheet1!Total", "Sheet1!A:A", "Sheet1!", "'a'!F1("] {
            let error = token(text).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{text}");
        }
    }
}
