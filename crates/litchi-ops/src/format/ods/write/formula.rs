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

fn is_name(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.')
}

#[cold]
fn sheet_references(out: &mut String, text: &str) -> Result<()> {
    let mut rest = text;
    while let Some(c) = rest.chars().next() {
        // Strings and bracketed references stay; a quoted sheet name or a
        // word can be the start of a reference.
        let end = match c {
            '"' | '\'' => quoted(rest, c),
            '[' => rest.find(']').map_or(rest.len(), |i| i + 1),
            '#' => rest.find(['!', '?', '/']).map_or(rest.len(), |i| i + 1),
            c if is_name(c) => rest.find(|c| !is_name(c)).unwrap_or(rest.len()),
            c => c.len_utf8(),
        };
        let (word, after) = rest.split_at(end);
        // The end of a range before `!` is an intersection.
        let sheet = (c == '\'' || is_name(c)) && !out.ends_with(':');
        rest = after;
        let Some(area) = after.strip_prefix('!').filter(|_| sheet) else {
            out.push_str(word);
            continue;
        };
        let end = area
            .find(|c: char| !(is_name(c) || matches!(c, '$' | ':')))
            .unwrap_or(area.len());
        let (area, after) = area.split_at(end);
        let mut corners = area.splitn(2, ':');
        let first = corners.next().unwrap_or_default();
        let last = corners.next();
        let cell = |text: &str| litchi_sheet::Cell::from_a1(&text.replace('$', "")).is_ok();
        if after.starts_with('(') || !cell(first) || last.is_some_and(|last| !cell(last)) {
            return Err(super::refusal(
                Code::UnsupportedProperty,
                "write a reference to another sheet as [$Sheet1.A2] or [$Sheet1.A2:.B3]",
            ));
        }
        let plain =
            c == '\'' || c.is_alphabetic() && word.chars().all(|c| c.is_alphanumeric() || c == '_');
        let quote = if plain { "" } else { "'" };
        out.push_str("[$");
        for part in [quote, word, quote, ".", first] {
            out.push_str(part);
        }
        if let Some(last) = last {
            out.push_str(":.");
            out.push_str(last);
        }
        out.push(']');
        rest = after;
    }
    Ok(())
}

/// The end of a string or a quoted name; a doubled quote stands for one.
fn quoted(text: &str, quote: char) -> usize {
    let mut from = 1;
    while let Some(i) = text[from..].find(quote) {
        from += i + 1;
        if !text[from..].starts_with(quote) {
            return from;
        }
        from += 1;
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
