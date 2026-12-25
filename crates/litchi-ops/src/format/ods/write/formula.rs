//! The formula text of a cell as ODF stores it.

mod excel;

use super::super::{Ods, sheet_names::SheetNames};
use crate::error::{Code, Result};

/// The stored OpenFormula token of an authored formula: `of:=` is added to
/// a bare expression or one with a leading `=`; a namespaced token
/// (`of:=…`, `oooc:=…`) is kept as written. A formula in the syntax of Excel
/// is translated, so that `SUM(A2,Sheet1!B3)` becomes
/// `SUM([.A2];[$Sheet1.B3])`; one that OpenFormula reads as well stays.
/// Without a sheet name before it, which `sheet_name` finds, `!` is the
/// intersection of OpenFormula and stays.
///
/// # Errors
///
/// Refuses `!` after a sheet name when no cell or range of cells follows.
pub(super) fn token<'f>(
    text: &str,
    sheet_name: &dyn Fn(&str) -> Option<&'f str>,
) -> Result<String> {
    let namespaced = text.split_once(":=").is_some_and(|(prefix, _)| {
        !prefix.is_empty() && prefix.bytes().all(|b| b.is_ascii_alphanumeric())
    });
    if namespaced {
        return Ok(text.to_owned());
    }
    let text = text.strip_prefix('=').unwrap_or(text);
    if let Some(token) = excel::token(text, sheet_name) {
        return Ok(token);
    }
    let mut out = String::with_capacity(text.len() + 4);
    out.push_str("of:=");
    if text.contains('!') {
        sheet_references(&mut out, text, sheet_name)?;
    } else {
        out.push_str(text);
    }
    Ok(out)
}

/// The sheet that `word` before `!` names in a formula on the sheet at
/// position `on`, as the workbook spells it. An unquoted name of a named
/// range means that range, as in LibreOffice, which then calculates the
/// intersection.
#[cold]
pub(super) fn sheet_name<'f>(file: &'f Ods, on: Option<u32>, word: &str) -> Option<&'f str> {
    let sheets = file.worksheets().ok()?;
    let names = file.cache().sheet_names.get_or_init(|| {
        // Without readable named ranges, only the sheets count.
        SheetNames::new(sheets, file.definitions().unwrap_or_default())
    });
    if let Some(quoted) = word.strip_prefix('\'') {
        let position = names.find(&quoted.strip_suffix('\'')?.replace("''", "'"))?;
        return sheets.get(position).map(|sheet| sheet.name.as_str());
    }
    let sheet = sheets.get(names.find(word)?)?.name.as_str();
    let on = on.and_then(|on| sheets.get(on as usize));
    (!names.is_range(word, sheet, on.map(|on| on.name.as_str()))).then_some(sheet)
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

/// Whether a sheet name needs no quotes.
fn is_plain(name: &str) -> bool {
    !name.starts_with(|c: char| c.is_ascii_digit() || c == '_')
        && name.bytes().all(|b| is_name(b) && b != b'.')
}

#[inline(never)]
fn is_cell(text: &str) -> bool {
    litchi_sheet::Cell::from_a1(&text.replace('$', "")).is_ok()
}

#[cold]
fn sheet_references<'f>(
    out: &mut String,
    text: &str,
    sheet_name: &dyn Fn(&str) -> Option<&'f str>,
) -> Result<()> {
    let mut rest = text;
    while !rest.is_empty() {
        // `$Sheet1!A2` names the sheet as `Sheet1!A2` does. After a column,
        // the sign belongs to the row.
        let word = rest.strip_prefix('$').unwrap_or(rest);
        let word = match word.bytes().next() {
            Some(c) if (is_name(c) || c == b'\'') && !out.bytes().last().is_some_and(is_name) => {
                word
            },
            _ => rest,
        };
        let c = word.as_bytes()[0];
        // Strings and bracketed references stay; a quoted sheet name or a
        // word can be the start of a reference.
        let end = match c {
            b'"' | b'\'' => closing(word, c, true),
            b'[' => closing(word, b']', false),
            b'#' => (1 + run(&word[1..], b"/") + 1).min(word.len()),
            c if is_name(c) => run(word, b""),
            _ => 1,
        };
        let (word, after) = word.split_at(end);
        // The end of a cell or range before `!` is an intersection.
        let quoted = c == b'\'';
        let area = after
            .strip_prefix('!')
            .filter(|_| !out.ends_with([':', '$']) && (quoted || is_name(c)));
        let name = area.and_then(|_| sheet_name(word));
        let Some(area) = area.filter(|_| quoted || name.is_some()) else {
            out.push_str(&rest[..rest.len() - after.len()]);
            rest = after;
            continue;
        };
        let (area, after) = area.split_at(run(area, b"$:"));
        let (first, last) = match area.split_once(':') {
            Some((first, last)) => (first, Some(last)),
            None => (area, None),
        };
        if after.starts_with('(') || !is_cell(first) || !last.is_none_or(is_cell) {
            return Err(super::refusal(
                Code::UnsupportedProperty,
                "write a reference to another sheet as [$Sheet1.A2] or [$Sheet1.A2:.B3]",
            ));
        }
        out.push_str("[$");
        match name {
            // A quoted name that no sheet has stays.
            None => out.push_str(word),
            Some(name) if quoted || !is_plain(name) => {
                out.push_str(&["'", &name.replace('\'', "''"), "'"].concat());
            },
            Some(name) => out.push_str(name),
        }
        // `A2:B3` becomes `.A2:.B3`.
        out.push('.');
        out.push_str(first);
        if let Some(last) = last {
            out.push_str(":.");
            out.push_str(last);
        }
        out.push(']');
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
        let sheets = ["Sheet1", "Q.1", "Q1", "2", "ColB", "Übersicht"];
        let sheet_name = |word: &str| sheets.into_iter().find(|name| *name == word);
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
            ("$Sheet1!A2", "of:=[$Sheet1.A2]"),
            ("SUM($Sheet1!$A$2:B3)", "of:=SUM([$Sheet1.$A$2:.B3])"),
            ("$'My Sheet'!A2", "of:=[$'My Sheet'.A2]"),
            // An intersection, not a sheet.
            ("RowTwo!ColB", "of:=RowTwo!ColB"),
            ("RowTwo!ColB!A1", "of:=RowTwo![$ColB.A1]"),
            ("SUM(RowTwo![.B1:.B3])", "of:=SUM(RowTwo![.B1:.B3])"),
            ("RowTwo!B1:B3", "of:=RowTwo!B1:B3"),
            ("$RowTwo!B1:B3", "of:=$RowTwo!B1:B3"),
            ("RowTwo!B1:B3+C1", "of:=RowTwo!B1:B3+C1"),
            ("B2!A1:C3", "of:=B2!A1:C3"),
            ("$B$2!A1:C3+B$2!A1", "of:=$B$2!A1:C3+B$2!A1"),
            ("Übersicht!A1", "of:=[$Übersicht.A1]"),
        ] {
            assert_eq!(token(text, &sheet_name).unwrap(), stored, "{text}");
        }
        for text in ["Sheet1!", "'a'!F1("] {
            let error = token(text, &sheet_name).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty, "{text}");
        }
    }

    #[test]
    fn a_formula_in_the_syntax_of_excel_is_translated() {
        let sheets = ["Data", "My Sheet"];
        let sheet_name = |word: &str| {
            let word = word.trim_matches('\'');
            sheets.into_iter().find(|name| *name == word)
        };
        for (text, stored) in [
            ("SUM(A2,A4)", "of:=SUM([.A2];[.A4])"),
            ("=A2*2", "of:=[.A2]*2"),
            ("SUM(B2:C2)", "of:=SUM([.B2:.C2])"),
            (
                "IF(A3,\"yes, sir\",\"no\")",
                "of:=IF([.A3];\"yes, sir\";\"no\")",
            ),
            (
                "SUM(Data!A1:A2,'My Sheet'!$B$2,Total)",
                "of:=SUM([$Data.A1:.A2];[$'My Sheet'.$B$2];Total)",
            ),
            ("'My Sheet'!A1+B1", "of:=[$'My Sheet'.A1]+[.B1]"),
            ("Data!Total", "of:=$'Data'.Total"),
            ("SUM(Data!A:A)", "of:=SUM([$Data.A:.A])"),
            (
                "VLOOKUP(1,A2:B4,2,FALSE)",
                "of:=VLOOKUP(1;[.A2:.B4];2;FALSE())",
            ),
            ("SUM(A1:B2 B1:C2)", "of:=SUM([.A1:.B2]![.B1:.C2])"),
            ("SUM({1,2;3,4})", "of:=SUM({1;2|3;4})"),
            ("CEILING(A1,2)", "of:=COM.MICROSOFT.CEILING([.A1];2)"),
            ("NORMSDIST(Total)", "of:=LEGACY.NORMSDIST(Total)"),
            ("MyFunction(A1,2)", "of:=MYFUNCTION([.A1];2)"),
            // Excel writes a semicolon in many countries.
            ("SUM(A2;A4)", "of:=SUM([.A2];[.A4])"),
            (
                "A1&\";\"&IF(B1;\"a;b\";2)",
                "of:=[.A1]&\";\"&IF([.B1];\"a;b\";2)",
            ),
            // OpenFormula reads these as they are.
            ("1 + 2", "of:=1 + 2"),
            ("SUM( Total )*2", "of:=SUM( Total )*2"),
            ("SUM(Total;Other;1E3)", "of:=SUM(Total;Other;1E3)"),
            ("SUM({1;2})", "of:=SUM({1;2})"),
            ("SUM({1;2|3;4};[.A1])", "of:=SUM({1;2|3;4};[.A1])"),
            ("\"A1,B2\"", "of:=\"A1,B2\""),
            ("SUM(Table1[Sales])", "of:=SUM(Table1[Sales])"),
        ] {
            assert_eq!(token(text, &sheet_name).unwrap(), stored, "{text}");
        }
    }
}
