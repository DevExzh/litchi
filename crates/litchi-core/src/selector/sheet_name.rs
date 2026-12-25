//! When a worksheet name needs quotes in a reference.

use std::borrow::Cow;

/// Whether a sheet name must be quoted in a reference prefix (`'My Sheet'!A1`):
/// it is empty, holds more than letters, digits, `_` and `.`, starts with
/// something else than a letter or `_`, or reads as a cell, an R1C1 reference
/// or a Boolean.
#[must_use]
pub fn sheet_name_needs_quotes(name: &str) -> bool {
    let first = name.chars().next();
    if !first.is_some_and(|c| c.is_alphabetic() || c == '_')
        || name
            .chars()
            .any(|c| !(c.is_alphanumeric() || c == '_' || c == '.'))
    {
        return true;
    }
    let letters = name.bytes().take_while(u8::is_ascii_alphabetic).count();
    let (column, row) = name.split_at(letters);
    // The last cell of a worksheet is XFD1048576.
    let column = match letters {
        1..=3 => column
            .bytes()
            .fold(0, |n, b| n * 26 + u32::from(b.to_ascii_uppercase() - b'@')),
        _ => 0,
    };
    let cell = (1..=16_384).contains(&column)
        && row
            .parse::<u32>()
            .is_ok_and(|row| (1..=1_048_576).contains(&row));
    let r1c1 = name
        .strip_prefix(['R', 'r'])
        .is_some_and(|rest| rest.chars().all(|c| matches!(c, '0'..='9' | 'C' | 'c')));
    cell || r1c1 || name.eq_ignore_ascii_case("TRUE") || name.eq_ignore_ascii_case("FALSE")
}

/// A sheet name as a reference prefix writes it, quoted when it must be.
#[must_use]
pub fn quoted_sheet_name(name: &str) -> Cow<'_, str> {
    if sheet_name_needs_quotes(name) {
        format!("'{}'", name.replace('\'', "''")).into()
    } else {
        name.into()
    }
}

#[cfg(test)]
mod tests {
    use super::{quoted_sheet_name, sheet_name_needs_quotes};

    #[test]
    fn names_that_read_as_references_need_quotes() {
        for name in [
            "",
            "My Sheet",
            "1abc",
            "2024",
            "it's",
            "A1",
            "Row1",
            "a01",
            "XFD1048576",
            "R1C1",
            "r2",
            "RC",
            "R",
            "True",
            "a-b",
            ".a",
        ] {
            assert!(sheet_name_needs_quotes(name), "{name}");
        }
        for name in [
            "Sheet1",
            "_a",
            "Übersicht",
            "a.b",
            "XFE1",
            "A1048577",
            "A0",
            "ABCD1",
            "Rate",
        ] {
            assert!(!sheet_name_needs_quotes(name), "{name}");
        }
        assert_eq!(quoted_sheet_name("it's"), "'it''s'");
        assert_eq!(quoted_sheet_name("Data"), "Data");
    }
}
