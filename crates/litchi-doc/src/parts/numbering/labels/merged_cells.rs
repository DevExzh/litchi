//! CP ranges hidden by horizontal or vertical cell merges ([MS-DOC] 2.4.3).

use crate::CpRange;
use crate::parts::pap_bin_table::PapBinTable;
use crate::parts::tap::{CellMergeStatus, CellProperties, VerticalMergeStatus};
use crate::parts::text::TextExtractor;

fn covered(cell: &CellProperties) -> bool {
    cell.merge_status == CellMergeStatus::Merged
        || cell.vertical_merge_status == VerticalMergeStatus::Merged
}

/// The row mark follows the cells it describes. Reading backwards makes its
/// descriptors available before any cell paragraph, including a nested table.
struct Row<'a> {
    depth: u32,
    cells: &'a [CellProperties],
    next_column: usize,
    parent_covered: bool,
    covered: bool,
}

pub(super) fn ranges(
    text: &TextExtractor,
    pap: Option<&PapBinTable>,
    stories: &[(u32, u32)],
) -> Vec<CpRange> {
    let Some(pap) = pap else { return Vec::new() };
    if !pap.stored_runs().iter().any(|r| {
        r.properties
            .table_properties
            .as_ref()
            .is_some_and(|tap| tap.cell_properties.iter().any(covered))
    }) {
        return Vec::new();
    }
    let mut ranges: Vec<CpRange> = Vec::new();
    for &(start, end) in stories.iter().rev() {
        let mut rows: Vec<Row<'_>> = Vec::new();
        let mut limit = end;
        for paragraph in text
            .text_at_range(start, end)
            .split_inclusive(['\r', '\u{7}'])
            .rev()
        {
            let first = limit.saturating_sub(paragraph.encode_utf16().count() as u32);
            let range = CpRange {
                start: first,
                end: limit,
            };
            limit = first;
            let Some(run) = pap.paragraph_run(first, range.end()) else {
                rows.clear();
                continue;
            };
            let p = &run.properties;
            let depth = p.table_depth();
            let row_end = p.is_table_row_end || p.inner_table_row_end;
            while rows
                .last()
                .is_some_and(|row| row.depth > depth || (row.depth == depth && row_end))
            {
                rows.pop();
            }
            if row_end && depth > 0 {
                let parent_covered = rows.last().is_some_and(|row| row.covered);
                let tap = p.table_properties.as_ref();
                rows.push(Row {
                    depth,
                    cells: tap.map_or(&[], |tap| tap.cell_properties.as_slice()),
                    next_column: tap.map_or(0, |tap| tap.cell_count),
                    parent_covered,
                    covered: parent_covered,
                });
            } else if let Some(row) = rows.last_mut()
                && row.depth == depth
                && (paragraph.ends_with('\u{7}') || p.inner_table_cell)
            {
                let column = row.next_column.checked_sub(1);
                row.next_column = column.unwrap_or(0);
                row.covered = row.parent_covered
                    || column.and_then(|i| row.cells.get(i)).is_some_and(covered);
            }
            if rows.last().is_some_and(|row| row.covered) {
                if let Some(last) = ranges.last_mut().filter(|r| r.start() == range.end()) {
                    *last = last.cover(range);
                } else {
                    ranges.push(range);
                }
            }
        }
    }
    ranges.reverse();
    ranges
}
