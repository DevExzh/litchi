//! Resolve authored column spans in worksheet order before emitting XML.

use super::ColumnInfo;
use crate::column::Assignments;
use crate::error::{Result, invalid};
use litchi_sheet::Column;
use std::borrow::Cow;

pub(super) fn ordered(columns: &[ColumnInfo]) -> Result<Cow<'_, [ColumnInfo]>> {
    if columns
        .iter()
        .all(|c| c.first <= c.last && c.last < litchi_sheet::COLUMNS)
        && columns.windows(2).all(|w| w[0].last < w[1].first)
    {
        return Ok(Cow::Borrowed(columns));
    }
    let mut owners = Assignments::new();
    for (i, col) in columns.iter().enumerate() {
        if col.first > col.last {
            return Err(invalid("reversed worksheet column span"));
        }
        owners.assign(Column::new(col.first)?, Column::new(col.last)?, i)?;
    }
    let ranges = owners.into_ranges()?;
    let mut result = Vec::with_capacity(ranges.len());
    for range in &ranges {
        result.push(ColumnInfo {
            first: range.first.get(),
            last: range.last.get(),
            ..columns[range.value]
        });
    }
    Ok(Cow::Owned(result))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn later_spans_override_only_the_covered_columns() {
        let span = |first, last, width| ColumnInfo {
            first,
            last,
            width: Some(width),
            hidden: false,
            outline: 1,
            collapsed: false,
            xf: Some(2),
        };
        let input = [span(7, 7, 20.), span(1, 5, 25.), span(2, 3, 10.)];
        let output = ordered(&input).unwrap();
        assert_eq!(
            output.as_ref(),
            [span(1, 1, 25.), input[2], span(4, 5, 25.), input[0]]
        );
        assert!(matches!(ordered(&output).unwrap(), Cow::Borrowed(_)));
    }
}
