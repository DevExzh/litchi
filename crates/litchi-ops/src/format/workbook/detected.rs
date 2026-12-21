//! Query-only header blocks shared by the Excel adapters.

use litchi_core::FileFormat;

use super::Label;
use super::spec::{DetectedKey, Kind};
use crate::error::{Code, Error, Result};
use crate::node::{PathStep, Project, Value};
use crate::path::report::{DETECTED_TABLE, DETECTED_TABLE_HELP};
use crate::query::inspect::Inspect;
use crate::target::TargetArg;
use crate::value::parse_numeric_text;
use crate::vocab::ElementKind;

/// Inclusive zero-based bounds in row-major order.
pub(crate) type Area = (u32, u32, u32, u32);

/// Find/replace and legacy XLS edits accept an empty selection. Ordinary
/// XLSX and XLSB mutations report it as a selector error.
#[derive(Clone, Copy, PartialEq, Eq)]
enum EmptySelection {
    Allowed,
    Error,
}

/// Keep native nodes in the adapter while sharing one filter across Excel formats.
struct WriteFilter {
    format: FileFormat,
    empty: EmptySelection,
    table_filter: bool,
    matched: bool,
    unsupported: Code,
}

impl WriteFilter {
    fn new(
        plan: &crate::query::Plan<'_>,
        unsupported: Code,
        empty: EmptySelection,
    ) -> Option<Self> {
        let detected = 1 << Kind::DetectedTable as u8;
        if plan.wanted & detected == 0 {
            return None;
        }
        // A zero binding means the key is absent on that kind. Only ordinary
        // table filters can ignore inferred blocks during a write.
        let table_filter = plan.wanted == detected | (1 << Kind::Table as u8)
            && !plan.conds.iter().any(|c| {
                c.by_kind[Kind::Table as usize] == 0 && c.by_kind[Kind::DetectedTable as usize] != 0
            });
        Some(Self {
            format: plan.format(),
            empty,
            table_filter,
            matched: false,
            unsupported,
        })
    }

    /// Advance past inferred blocks for ordinary table selectors.
    #[inline(never)]
    fn advance(&mut self, next_is_detected: &mut dyn FnMut() -> Option<bool>) -> Result<()> {
        let mut skipped = false;
        let code = loop {
            match next_is_detected() {
                Some(true) if self.table_filter => skipped = true,
                Some(true) => break self.unsupported,
                Some(false) => {
                    self.matched = true;
                    return Ok(());
                },
                None if skipped && !self.matched && self.empty == EmptySelection::Error => {
                    break Code::ZeroMatches;
                },
                None => return Ok(()),
            }
        };
        Err(Error::new(code, DETECTED_TABLE)
            .with_format(self.format)
            .with_suggestion(DETECTED_TABLE_HELP))
    }
}

impl<'f, N> crate::query::walk::Walk<'_, 'f, N>
where
    N: Inspect<'f, Kind = Kind>,
    N::Node: Clone + Project<'f>,
{
    pub(crate) fn write_targets(self, unsupported: Code) -> impl Iterator<Item = Result<N::Node>> {
        let empty = match N::FORMAT {
            FileFormat::Xls => EmptySelection::Allowed,
            _ => EmptySelection::Error,
        };
        self.filtered_targets(unsupported, empty)
    }

    fn filtered_targets(
        mut self,
        unsupported: Code,
        empty: EmptySelection,
    ) -> impl Iterator<Item = Result<N::Node>> {
        let mut filter = WriteFilter::new(self.plan(), unsupported, empty);
        std::iter::from_fn(move || {
            let Some(filter) = &mut filter else {
                return self.next();
            };
            let mut item = None;
            let result = filter.advance(&mut || {
                item = self.next();
                item.as_ref()
                    .map(|n| matches!(n, Ok(node) if node.kind() == ElementKind::DetectedTable))
            });
            match result {
                Ok(()) => item,
                Err(error) => Some(Err(error)),
            }
        })
    }
}

/// Resolve Excel find scopes. A table search that finds only inferred
/// blocks has no cells to search. Explicit synthetic targets still fail.
pub(crate) fn each_find_target<'f, N>(
    nav: N,
    target: &TargetArg<'_>,
    mut push: impl FnMut(N::Node) -> Result<()>,
) -> Result<()>
where
    N: Inspect<'f, Kind = Kind>,
    N::Node: Clone + Project<'f>,
{
    let Some(query) = target.query() else {
        return crate::find::surface::each_target(nav, target, push);
    };
    let walk = crate::query::run(nav, query)?;
    if !walk.plan().diagnostics().is_empty() {
        return Err(Error::new(
            Code::InvalidSelector,
            "the mutation selector contains an unsupported predicate",
        ));
    }
    for node in walk.filtered_targets(Code::UnsupportedCapability, EmptySelection::Allowed) {
        push(node?)?;
    }
    Ok(())
}

/// A sheet walk yields its usual children first. A limit reached while
/// visiting ListObjects therefore avoids scanning the grid altogether.
pub(crate) struct Walk<C, S> {
    pub(crate) children: C,
    pub(crate) sheet: S,
    /// Ranges from the preceding ListObject walk, if one was requested.
    pub(crate) tables: Option<Vec<Area>>,
    blocks: Option<std::vec::IntoIter<Area>>,
}

pub(crate) trait Source {
    fn detect(&self, tables: Option<Vec<Area>>) -> Result<Vec<Area>>;
    fn header(&self, row: u32, column: u32) -> Result<&str>;
}

impl<C, S: Source> Walk<C, S> {
    pub(crate) fn new(children: C, sheet: S, tables: Option<Vec<Area>>) -> Box<Self> {
        Box::new(Self {
            children,
            sheet,
            tables,
            blocks: None,
        })
    }

    pub(crate) fn pending(&self) -> bool {
        self.blocks.is_none()
    }

    /// Keep only coordinates for pending results. In particular, repeated
    /// references to a long shared string do not expand across the sheet.
    pub(crate) fn next_block(&mut self) -> Result<Option<Block>> {
        let blocks = match &mut self.blocks {
            Some(blocks) => blocks,
            slot => slot.insert(self.sheet.detect(self.tables.take())?.into_iter()),
        };
        let Some(area @ (row, left, _, right)) = blocks.next() else {
            return Ok(None);
        };
        let mut columns = String::new();
        let mut csv: Option<String> = None;
        for col in left..=right {
            if col != left {
                columns.push(',');
                if let Some(csv) = &mut csv {
                    csv.push(',');
                }
            }
            let name = self.sheet.header(row, col)?.trim();
            if name.contains([',', '"', '\r', '\n']) {
                let csv = csv.get_or_insert_with(|| columns.clone());
                csv.push('"');
                for ch in name.chars() {
                    if ch == '"' {
                        csv.push('"');
                    }
                    csv.push(ch);
                }
                csv.push('"');
            } else if let Some(csv) = &mut csv {
                csv.push_str(name);
            }
            columns.push_str(name);
        }
        Ok(Some(Block { area, columns, csv }))
    }
}

#[derive(Clone)]
pub(crate) struct Block {
    area: Area,
    /// The original display and search text.
    pub(crate) columns: String,
    /// Only needed when the wire value requires quoting.
    csv: Option<String>,
}

impl Block {
    pub(crate) fn step(&self) -> PathStep<'static> {
        let (top, left, bottom, right) = self.area;
        PathStep::range((left, top), (right, bottom))
    }

    pub(crate) fn value(&self, index: usize) -> Option<Value<'_>> {
        let (top, left, bottom, right) = self.area;
        let range = |row| {
            let label = Label::range((left, row), (right, bottom));
            Value::Text(label.as_str().to_owned().into())
        };
        Some(match DetectedKey::at(index)? {
            DetectedKey::Source => Value::Text("header-sniff".into()),
            DetectedKey::Stable => Value::Bool(false),
            DetectedKey::Ref => range(top),
            DetectedKey::Columns => {
                Value::Text(self.csv.as_deref().unwrap_or(&self.columns).into())
            },
            DetectedKey::DataRange => range(top + 1),
            DetectedKey::RowCount => Value::Int(i64::from(bottom - top + 1)),
            DetectedKey::ColumnCount => Value::Int(i64::from(right - left + 1)),
        })
    }
}

/// Only literal text can name a column. Every other value, including a
/// formula without a cache, still occupies its position in a data row.
#[derive(Clone, Copy)]
pub(crate) enum Cell<'a> {
    Blank,
    Data,
    Text(&'a str),
}

#[cfg(any(feature = "xls", feature = "xlsb"))]
impl<'a> From<&'a litchi_core::sheet::CellValue> for Cell<'a> {
    fn from(value: &'a litchi_core::sheet::CellValue) -> Self {
        use litchi_core::sheet::CellValue;
        match value {
            CellValue::Empty => Self::Blank,
            CellValue::String(text) => Self::Text(text),
            _ => Self::Data,
        }
    }
}

/// Walk stored cells in row-major order. Each active block consumes at least
/// one stored cell per row. Index disjoint spans by their right edge so a
/// wide sparse block never requires a scan across its missing body cells.
/// Only the current row, column state, declared ranges and results are kept.
pub(crate) fn detect<'a>(
    cells: &mut dyn Iterator<Item = ((u32, u32), Cell<'a>)>,
    mut tables: Vec<Area>,
) -> Vec<Area> {
    let mut cells = cells
        .filter_map(|((r, c), cell)| {
            let name = match cell {
                Cell::Blank => return None,
                Cell::Text(text) if text.trim().is_empty() => return None,
                Cell::Text(text) => Some(text.trim()),
                Cell::Data => None,
            };
            Some((r, c, name))
        })
        .peekable();
    tables.sort_unstable_by_key(|t| t.0);
    let mut tables = tables.into_iter().peekable();
    let mut active = Vec::<Area>::new();
    let mut blocks = Vec::new();
    let mut row = Vec::new();
    let mut above = Vec::new();
    let mut excluded: Vec<u32> = Vec::new();
    while let Some(&(r, _, _)) = cells.peek() {
        row.clear();
        while let Some((_, c, name)) = cells.next_if(|cell| cell.0 == r) {
            row.push((c, name));
        }
        let ended = active.extract_if(.., |block| {
            let (_, left, bottom, right) = *block;
            let i = row.partition_point(|&(c, _)| c < left);
            if r == bottom + 1 && row.get(i).is_some_and(|&(c, _)| c <= right) {
                block.2 = r;
                false
            } else {
                true
            }
        });
        blocks.extend(ended.filter(|b| b.0 < b.2));
        let continuing = active.len();
        for run in row.chunk_by(|a, b| a.0 + 1 == b.0) {
            let left = run[0].0;
            let right = run[run.len() - 1].0;
            if run.len() < 2
                || above.get(left as usize) == Some(&r)
                || spans_overlap(&active[..continuing], left, right)
                || !run
                    .iter()
                    .all(|(_, name)| name.is_some_and(|s| parse_numeric_text(s).is_none()))
            {
                continue;
            }
            active.push((r, left, r, right));
        }
        if active.len() != continuing {
            active.sort_unstable_by_key(|b| b.1);
        }
        for &(c, _) in &row {
            if above.len() <= c as usize {
                above.resize(c as usize + 1, 0);
            }
            above[c as usize] = r + 1;
        }
    }
    blocks.extend(active.into_iter().filter(|b| b.0 < b.2));
    // Blocks finish in bottom-row order. Sweep declared ranges in parallel,
    // indexing the last covered row (one-based) per column, including blanks.
    blocks.retain(|block| {
        let (top, left, bottom, right) = *block;
        while let Some((_, start, end, last)) = tables.next_if(|table| table.0 <= bottom) {
            for col in start..=last.min(16_383) {
                if excluded.len() <= col as usize {
                    excluded.resize(col as usize + 1, 0);
                }
                let row = &mut excluded[col as usize];
                *row = (*row).max(end.saturating_add(1));
            }
        }
        !(left..=right).any(|c| excluded.get(c as usize).is_some_and(|&end| end > top))
    });
    blocks.sort_unstable();
    blocks
}

fn spans_overlap(active: &[Area], left: u32, right: u32) -> bool {
    let i = active.partition_point(|b| b.3 < left);
    active.get(i).is_some_and(|b| b.1 <= right)
}

#[cfg(test)]
mod tests {
    use super::{Cell, detect};

    #[test]
    fn full_width_header_over_a_sparse_million_rows() {
        let mut cells = (0..16_384)
            .map(|c| ((0, c), Cell::Text("header")))
            .chain((1..1_048_576).map(|r| ((r, 16_383), Cell::Data)));
        let blocks = detect(&mut cells, Vec::new());
        assert_eq!(blocks.len(), 1);
        assert_eq!(blocks[0], (0, 0, 1_048_575, 16_383));
    }

    #[test]
    fn a_partial_overlap_in_the_body_excludes_the_whole_block() {
        let mut cells = [
            ((0, 0), Cell::Text("Name")),
            ((0, 1), Cell::Text("Qty")),
            ((1, 0), Cell::Data),
        ]
        .into_iter();
        assert!(detect(&mut cells, vec![(1, 1, 2, 2)]).is_empty());
    }
}
