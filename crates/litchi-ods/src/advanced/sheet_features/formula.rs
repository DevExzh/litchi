//! References of formulas between the A1 and the OpenFormula syntax.

use super::quoted_sheet;
use crate::codec::formula::pieces::{first_length, pieces, word};

/// Convert the A1 references of a formula (`A1`, `$B$2:C3`, `Sheet2!A1`)
/// to OpenFormula references (`[.A1]`, `[.$B$2:.C3]`, `[Sheet2.A1]`).
/// Everything else is kept: strings, references in brackets, separators and
/// the names of functions.
#[must_use]
pub fn to_odff(formula: &str) -> String {
    let mut rest = without_prefix(formula);
    let mut out = String::with_capacity(rest.len() + 8);
    // After `Sheet1.A1`, which has no brackets, `:A3` stays as well.
    let mut dotted = false;
    while let Some(first) = rest.chars().next() {
        if (first.is_alphabetic() || matches!(first, '$' | '\''))
            && !dotted
            && !out.ends_with('#')
            && let Some((length, reference)) = reference_at(rest)
        {
            out.push_str(&reference);
            rest = &rest[length..];
            continue;
        }
        let (piece, after) = rest.split_at(first_length(rest));
        out.push_str(piece);
        dotted = (dotted && piece == ":") || (word(piece) > 0 && piece.contains('.'));
        rest = after;
    }
    out
}

/// A reference at the start of `text`: its length and OpenFormula text.
fn reference_at(text: &str) -> Option<(usize, String)> {
    let name = text.strip_prefix('$').unwrap_or(text);
    let quoted = name.starts_with('\'');
    let length = if quoted {
        first_length(name)
    } else {
        name.find(|c: char| !(c.is_alphanumeric() || c == '_'))
            .unwrap_or(name.len())
    };
    let (sheet, cells) = match name[length..].strip_prefix('!') {
        Some(cells) if length > 0 => (&name[..length], cells),
        _ if quoted => return None,
        _ => ("", text),
    };
    let (end, whole) = corner(cells)?;
    let first = &cells[..end];
    let last = cells[end..]
        .strip_prefix(':')
        .and_then(|rest| corner(rest).map(|(end, whole)| (&rest[..end], whole)))
        .and_then(|(last, column)| (column == whole).then_some(last));
    if whole && last.is_none() {
        return None;
    }
    let sheet = match sheet {
        "" => String::new(),
        sheet if quoted => sheet.to_owned(),
        sheet => quoted_sheet(sheet),
    };
    let fixed = if !sheet.is_empty() && text.starts_with('$') {
        "$"
    } else {
        ""
    };
    let colon = if last.is_some() { ":." } else { "" };
    let out = [
        "[",
        fixed,
        &sheet,
        ".",
        first,
        colon,
        last.unwrap_or_default(),
        "]",
    ]
    .concat();
    let end = end + last.map_or(0, |last| 1 + last.len());
    Some((text.len() - cells.len() + end, out))
}

/// The length of the address of a cell or of a whole column at the start of
/// `text`, and whether it is one of a column. The name of a function or a
/// longer name is none.
fn corner(text: &str) -> Option<(usize, bool)> {
    let bytes = text.as_bytes();
    let run = |from: usize, letters: bool| {
        let rest = bytes[from..].iter();
        rest.take_while(|b| {
            if letters {
                b.is_ascii_alphabetic()
            } else {
                b.is_ascii_digit()
            }
        })
        .count()
    };
    let fixed = |at: usize| usize::from(bytes.get(at) == Some(&b'$'));
    let start = fixed(0);
    let letters = run(start, true);
    let column = start + letters;
    let row = column + fixed(column);
    let digits = run(row, false);
    let end = row + digits;
    ((1..=3).contains(&letters)
        && (digits > 0 || row == column)
        && end == word(text)
        && !text[end..].trim_start().starts_with('('))
    .then_some((end, digits == 0))
}

fn without_prefix(formula: &str) -> &str {
    let formula = formula.strip_prefix("of:").unwrap_or(formula);
    formula.strip_prefix('=').unwrap_or(formula)
}

/// Convert OpenFormula references back to the A1 syntax. One that this syntax
/// cannot express keeps its brackets, so that [`to_odff`] writes it again.
#[must_use]
pub fn from_odff(formula: &str) -> String {
    let formula = without_prefix(formula);
    let mut out = String::with_capacity(formula.len());
    for piece in pieces(formula) {
        match piece
            .text
            .strip_prefix('[')
            .and_then(|text| text.strip_suffix(']'))
            .and_then(a1_reference)
        {
            Some(reference) => out.push_str(&reference),
            None => out.push_str(piece.text),
        }
    }
    out
}

fn a1_reference(inner: &str) -> Option<String> {
    if inner == "#REF!" {
        return Some(inner.to_owned());
    }
    let mut at = 0;
    let colon = pieces(inner).find(|piece| {
        at += piece.text.len();
        piece.text == ":"
    });
    let (first, last) = match colon {
        Some(_) => (&inner[..at - 1], &inner[at..]),
        None => (inner, ""),
    };
    let (sheet, cell) = sheet_and_cell(first)?;
    let mark = if sheet.is_empty() { "" } else { "!" };
    let mut out = [sheet, mark, cell].concat();
    if !last.is_empty() {
        let (other, cell) = sheet_and_cell(last)?;
        if !other.is_empty() && other != sheet {
            return None;
        }
        out.push(':');
        out.push_str(cell);
    }
    let (length, _) = reference_at(&out)?;
    (length == out.len()).then_some(out)
}

#[inline(never)]
fn sheet_and_cell(corner: &str) -> Option<(&str, &str)> {
    let (sheet, cell) = corner.rsplit_once('.')?;
    Some((sheet.strip_prefix('$').unwrap_or(sheet), cell))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn references_convert_between_a1_and_openformula() {
        for (a1, stored) in [
            ("A1>5", "[.A1]>5"),
            ("SUM($B$2:C3)>LOG10(4)", "SUM([.$B$2:.C3])>LOG10(4)"),
            ("Sheet2!A1+\"A1\"", "[Sheet2.A1]+\"A1\""),
            ("SUM(E10:E13)", "SUM([.E10:.E13])"),
            ("ISODD(A2)", "ISODD([.A2])"),
            ("SUM($A:$B;C:C)", "SUM([.$A:.$B];[.C:.C])"),
            ("AND(A1>1;B$1<2)", "AND([.A1]>1;[.B$1]<2)"),
            ("SUM('a,b'!A1;1)", "SUM(['a,b'.A1];1)"),
            ("'It''s'!$A$1&\"it's\"", "['It''s'.$A$1]&\"it's\""),
            ("'a.b]:'!A1:B2", "['a.b]:'.A1:.B2]"),
            ("MATCH(A1;{1;2|3;4};0)", "MATCH([.A1];{1;2|3;4};0)"),
            ("Q.1!A1", "Q.1![.A1]"),
        ] {
            assert_eq!(to_odff(a1), stored);
            assert_eq!(from_odff(stored), a1);
        }
        assert_eq!(to_odff("$Data!A1:B2"), "[$Data.A1:.B2]");
        assert_eq!(to_odff("of:=[.$A$1]>A2"), "[.$A$1]>[.A2]");
        assert_eq!(from_odff("[$'It''s'.A1:$'It''s'.B2]"), "'It''s'!A1:B2");
        assert_eq!(from_odff("ISERROR([#REF!])"), "ISERROR(#REF!)");
        for text in [
            "[$Sheet1.$A$1]>1",
            "SUM([$'a, ]b'.A1];$Total)",
            "'",
            "$",
            "SUM(Sheet1.A2:A4;'a b'.$A$1:$A$2)",
            "'no reference A1'+\"'B2\"",
            "Total1+ABCD12+LOG10(1)+#REF!",
        ] {
            assert_eq!(to_odff(text), text);
        }
        // The A1 syntax has no place for these.
        for text in ["[A.A1:B.B2]", "[.1:.3]", "['file:///x'#$S.A1]", "[.A1:.B]"] {
            assert_eq!(from_odff(text), text);
            assert_eq!(to_odff(text), text);
        }
    }
}
