//! The owned cell the ODS and Numbers worksheet adapters lend: their leaf
//! cells hold format-native values, which each read converts into a
//! [`CellValue`] the cell then owns.

use litchi_core::FileFormat;
use litchi_core::sheet::{Cell as CoreCell, CellValue};

use crate::{Code, Error, Result};

/// One cell with its one-based coordinates and converted value.
#[derive(Debug, Clone)]
pub(crate) struct OwnedCell {
    row: u32,
    column: u32,
    value: CellValue,
}

impl OwnedCell {
    /// A cell at one-based `(row, column)`.
    pub(crate) const fn new(row: u32, column: u32, value: CellValue) -> Self {
        Self { row, column, value }
    }
}

impl CoreCell for OwnedCell {
    fn column(&self) -> u32 {
        self.column
    }

    fn coordinate(&self) -> String {
        let mut coordinate = column_letters(self.column);
        coordinate.push_str(&self.row.to_string());
        coordinate
    }

    fn is_formula(&self) -> bool {
        matches!(self.value, CellValue::Formula { .. })
    }

    fn row(&self) -> u32 {
        self.row
    }

    fn value(&self) -> &CellValue {
        &self.value
    }
}

/// The letters of one-based column `column` (`1` is `A`, `27` is `AA`).
pub(crate) fn column_letters(column: u32) -> String {
    let mut letters = Vec::new();
    let mut rest = column;
    while rest > 0 {
        let digit = (rest - 1) % 26;
        letters.push(b'A' + digit as u8);
        rest = (rest - 1) / 26;
    }
    letters.reverse();
    String::from_utf8(letters).unwrap_or_default()
}

/// Check one-based `(row, column)` and return it zero-based.
pub(crate) fn zero_based(row: u32, column: u32, format: FileFormat) -> Result<(u32, u32)> {
    if row == 0 || column == 0 {
        return Err(Error::new(
            Code::OutOfRange,
            "worksheet cell coordinates are one-based",
        )
        .with_format(format));
    }
    Ok((row - 1, column - 1))
}

/// Parse an `A1` coordinate into one-based `(row, column)`.
pub(crate) fn parse_coordinate(coordinate: &str, format: FileFormat) -> Result<(u32, u32)> {
    let cell = litchi_core::selector::CellRef::parse(coordinate).ok_or_else(|| {
        Error::new(
            Code::InvalidArgument,
            format!("`{coordinate}` is not an A1 cell coordinate"),
        )
        .with_format(format)
    })?;
    Ok((cell.row() + 1, cell.column() + 1))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn column_letters_follow_the_bijective_base_26_names() {
        let cases = [(1, "A"), (26, "Z"), (27, "AA"), (52, "AZ"), (703, "AAA")];
        for (column, letters) in cases {
            assert_eq!(column_letters(column), letters);
        }
        assert_eq!(
            OwnedCell::new(12, 28, CellValue::Empty).coordinate(),
            "AB12"
        );
    }

    #[test]
    fn coordinates_are_checked() {
        assert_eq!(
            parse_coordinate("C7", FileFormat::Ods).unwrap(),
            (7, 3)
        );
        assert_eq!(
            parse_coordinate("7C", FileFormat::Ods).unwrap_err().code(),
            Code::InvalidArgument
        );
        assert_eq!(
            zero_based(0, 1, FileFormat::Numbers).unwrap_err().code(),
            Code::OutOfRange
        );
    }
}
