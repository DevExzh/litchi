#![allow(
    clippy::cast_possible_truncation,
    clippy::map_err_ignore,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation, normalization into the module's stable typed public error to this codec boundary"
)]

//! Utility functions for XLSB parsing

use crate::package::error::{Error, Result};
use std::borrow::Cow;

/// Convert column number to Excel column name (A, B, ..., Z, AA, AB, etc.)
///
/// Input is 1-based (1=A, 2=B, 26=Z, 27=AA, etc.)
pub fn column_index_to_name(mut col: u32) -> String {
    if col == 0 {
        return String::new(); // Invalid input
    }

    let mut name = String::new();

    while col > 0 {
        col -= 1; // Make 0-based for calculation
        let ch = (b'A' + (col % 26) as u8) as char;
        name.insert(0, ch);
        col /= 26;
    }

    name
}

/// Convert Excel column name to column index (A=0, B=1, ..., Z=25, AA=26, etc.)
pub fn column_name_to_index(name: &str) -> Option<u32> {
    let name = name.to_ascii_uppercase();
    let mut result: u32 = 0;

    for ch in name.chars() {
        if !ch.is_ascii_uppercase() {
            return None;
        }
        result = result
            .checked_mul(26)?
            .checked_add(ch as u32 - 'A' as u32 + 1)?;
    }

    result.checked_sub(1) // Make 0-based
}

/// Convert row and column to Excel cell reference (e.g., "A1", "B2")
pub fn cell_reference(row: u32, col: u32) -> String {
    let Some(column) = col.checked_add(1) else {
        return format!("R{row}C{col}");
    };
    let Some(row) = row.checked_add(1) else {
        return format!("R{row}C{col}");
    };
    format!("{}{}", column_index_to_name(column), row)
}

/// Parse Excel cell reference to row and column indices
///
/// Returns 0-based row and column indices
pub fn parse_cell_reference(ref_str: &str) -> Result<(u32, u32)> {
    let ref_str = ref_str.to_ascii_uppercase();
    let mut col_str = String::new();
    let mut row_str = String::new();
    let mut found_digit = false;

    for ch in ref_str.chars() {
        if ch.is_ascii_uppercase() {
            // Letters must come before digits
            if found_digit {
                return Err(Error::InvalidCellReference(
                    "the cell reference is not valid",
                ));
            }
            col_str.push(ch);
        } else if ch.is_ascii_digit() {
            found_digit = true;
            row_str.push(ch);
        } else {
            return Err(Error::InvalidCellReference(
                "the cell reference is not valid",
            ));
        }
    }

    if col_str.is_empty() || row_str.is_empty() {
        return Err(Error::InvalidCellReference(
            "the cell reference is not valid",
        ));
    }

    let col = column_name_to_index(&col_str).ok_or(Error::InvalidCellReference(
        "the cell reference is not valid",
    ))?;
    let row: u32 = row_str
        .parse()
        .map_err(|_| Error::InvalidCellReference("the cell reference is not valid"))?;
    if row == 0 {
        return Err(Error::InvalidCellReference(
            "the cell reference is not valid",
        ));
    }

    Ok((row - 1, col)) // Make 0-based
}

/// Convert serial date to datetime
#[allow(
    dead_code,
    reason = "retained for BIFF12 codec completeness and staged host integration"
)]
pub fn excel_date_to_datetime(serial: f64, is_1904: bool) -> Option<jiff::civil::DateTime> {
    let base = if is_1904 {
        jiff::civil::date(1904, 1, 1)
    } else {
        jiff::civil::date(1899, 12, 30)
    };
    let days = serial.trunc() as i64;
    let seconds = (serial.fract() * 86400.0).round() as i64;
    let total = days.checked_mul(86400)?.checked_add(seconds)?;
    base.at(0, 0, 0, 0)
        .checked_add(jiff::SignedDuration::from_secs(total))
        .ok()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_column_index_to_name() {
        assert_eq!(column_index_to_name(1), "A");
        assert_eq!(column_index_to_name(2), "B");
        assert_eq!(column_index_to_name(26), "Z");
        assert_eq!(column_index_to_name(27), "AA");
        assert_eq!(column_index_to_name(703), "AAA");
    }

    #[test]
    fn test_column_name_to_index() {
        assert_eq!(column_name_to_index("A"), Some(0));
        assert_eq!(column_name_to_index("B"), Some(1));
        assert_eq!(column_name_to_index("Z"), Some(25));
        assert_eq!(column_name_to_index("AA"), Some(26));
        assert_eq!(column_name_to_index("AAA"), Some(702));
        assert_eq!(column_name_to_index("a"), Some(0)); // case insensitive
        assert_eq!(column_name_to_index("1A"), None); // invalid
    }

    #[test]
    fn test_cell_reference() {
        assert_eq!(cell_reference(0, 0), "A1");
        assert_eq!(cell_reference(1, 1), "B2");
        assert_eq!(cell_reference(0, 26), "AA1");
    }

    #[test]
    fn test_parse_cell_reference() {
        assert!(matches!(parse_cell_reference("A1"), Ok((0, 0))));
        assert!(matches!(parse_cell_reference("B2"), Ok((1, 1))));
        assert!(matches!(parse_cell_reference("AA1"), Ok((0, 26))));
        assert!(matches!(parse_cell_reference("a1"), Ok((0, 0)))); // case insensitive
        assert!(parse_cell_reference("1A").is_err()); // invalid
        assert!(parse_cell_reference("A").is_err()); // no row
        assert!(parse_cell_reference("1").is_err()); // no column
        assert!(parse_cell_reference("A0").is_err()); // rows are 1-based in A1 notation
    }
}

/// Excel can store a Power Query DataMashup as UTF-16 custom XML. Only
/// the dependency scan needs UTF-8. The package keeps the original bytes.
pub(crate) fn xml_for_scan(data: &[u8]) -> Result<Cow<'_, [u8]>> {
    let units = match data {
        [0xff, 0xfe, rest @ ..] | [0xfe, 0xff, rest @ ..] => rest,
        _ => return Ok(Cow::Borrowed(data)),
    };
    let (pairs, tail) = units.as_chunks::<2>();
    if !tail.is_empty() {
        return Err(Error::Encoding("truncated UTF-16 XML"));
    }
    let mut text = String::new();
    text.try_reserve_exact(pairs.len().saturating_mul(3))
        .map_err(|source| Error::Allocation {
            resource: "XLSB sheet reference XML",
            source,
        })?;
    let words = pairs.iter().map(|&bytes| {
        if data[0] == 0xff {
            u16::from_le_bytes(bytes)
        } else {
            u16::from_be_bytes(bytes)
        }
    });
    for ch in char::decode_utf16(words) {
        text.push(ch.map_err(|_error| Error::Encoding("invalid UTF-16 XML"))?);
    }
    Ok(Cow::Owned(text.into_bytes()))
}
