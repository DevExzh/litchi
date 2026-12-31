//! Collect explicit overrides or update a selection in one pass per header bucket.

use std::sync::OnceLock;

use super::{
    Dimension, Headers, LockState, Package, Path, ProjectionBudget, SheetSelector, Size,
    TableSelector, TransactionError as Error, codec, directory, physical_source, positions,
    read_bucket, resolve_bucket, rewrite, root_previews, selected_payload, table_headers,
    verify_locality,
};
use crate::table::dimension::transaction::Refusal;

const BUCKET_ROWS: usize = 65_536;

fn slot(dimension: Dimension) -> usize {
    match dimension {
        Dimension::Row(row) => row / BUCKET_ROWS,
        Dimension::Column(_) => usize::MAX,
    }
}

pub(super) fn header_edit(index: u32, size: Size) -> codec::HeaderSizeEdit {
    match size {
        Size::Default => codec::HeaderSizeEdit::remove(index),
        Size::Points(points) => codec::HeaderSizeEdit::set(index, points.value().to_bits()),
    }
}

pub(super) fn bits(headers: &[u64], index: u32) -> u32 {
    headers
        .binary_search_by_key(&index, |entry| (entry >> 32) as u32)
        .map_or(0, |i| headers[i] as u32)
}

pub(super) struct Directory {
    pub(super) target: table_headers::Target,
    pub(super) budget: ProjectionBudget,
    pub(super) columns: u64,
    pub(super) rows: Vec<codec::ReferenceSnapshot>,
}

/// A snapshot of one table's sizes. Each header bucket is read on first use.
pub struct Sizes {
    source: Package,
    directory: Directory,
    buckets: Box<[OnceLock<Result<Headers, Error>>]>,
}

impl Sizes {
    /// Read a row height or column width, keeping default sizes distinct.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing dimension, malformed header or exhausted read limit.
    pub fn get(&self, dimension: Dimension) -> Result<Size, Error> {
        let target = self.directory.target;
        let (length, bucket) = match dimension {
            Dimension::Row(row) => (target.rows, row / BUCKET_ROWS),
            Dimension::Column(_) => (target.columns, self.directory.rows.len()),
        };
        if dimension.index() >= length as usize {
            return Err(Refusal::OutOfBounds {
                path: Path::Dimension {
                    sheet: target.sheet_position,
                    table: target.table_position,
                    dimension,
                },
                length,
            }
            .into());
        }
        let headers = self.buckets[bucket].get_or_init(|| {
            read_bucket(&self.source, &self.directory, dimension).map(|(_, headers)| headers)
        });
        super::size_from_bits(bits(
            headers.as_ref().map_err(|e| *e)?,
            dimension.index() as u32,
        ))
    }
}

impl Package {
    /// Select a table for repeated size reads without resolving its directory for each row.
    ///
    /// # Errors
    ///
    /// Returns a selector, source or resource error if the directory cannot be read.
    pub fn table_dimension_sizes(
        &self,
        sheet: SheetSelector<'_>,
        table: TableSelector<'_>,
    ) -> Result<Sizes, Error> {
        let (sheet, table) = positions(self, sheet, table)?;
        let directory = directory(self, sheet, table, Dimension::Row(0))?;
        let buckets = (0..=directory.rows.len())
            .map(|_| OnceLock::new())
            .collect();
        Ok(Sizes {
            source: self.snapshot(),
            directory,
            buckets,
        })
    }

    /// Resize selected rows and columns of one table, returning the changed snapshot.
    /// Pass dimensions in table order to group changes by header bucket.
    /// Returns `None` if all sizes already match. The original snapshot stays unchanged.
    ///
    /// # Errors
    ///
    /// Returns a selector, source, protection, verification or resource error.
    pub fn with_table_dimension_sizes(
        &self,
        sheet: SheetSelector<'_>,
        table: TableSelector<'_>,
        dimensions: &[Dimension],
        size: Size,
    ) -> Result<Option<Self>, Error> {
        let (sheet, table) = positions(self, sheet, table)?;
        let mut package = self.snapshot();
        for group in dimensions.chunk_by(|a, b| slot(*a) == slot(*b)) {
            let (selected, headers) = resolve_bucket(&package, sheet, table, group[0])?;
            let length = match group[0] {
                Dimension::Row(_) => selected.target.rows,
                Dimension::Column(_) => selected.target.columns,
            };
            let mut edits = Vec::new();
            for &dimension in group {
                let path = Path::Dimension {
                    sheet,
                    table,
                    dimension,
                };
                if dimension.index() >= length as usize {
                    return Err(Refusal::OutOfBounds { path, length }.into());
                }
                let index = dimension.index() as u32;
                let edit = header_edit(index, size);
                if bits(&headers, index) != edit.replacement_size_bits().unwrap_or_default() {
                    edits.try_reserve(1).map_err(|_| Error::Allocation {
                        amount: edits.len() + 1,
                        path,
                    })?;
                    edits.push(edit);
                }
            }
            if edits.is_empty() {
                continue;
            }
            if selected.target.locked == LockState::Locked {
                return Err(Refusal::TableLocked {
                    path: selected.budget.path,
                }
                .into());
            }
            let source = physical_source(&package)?;
            if !source.source_is_exact() {
                return Err(Refusal::UnsupportedSource.into());
            }
            let previews = root_previews(source)?;
            let next = rewrite(&package, selected, &edits, &previews)?;
            verify_locality(
                &package,
                &next,
                selected.evidence,
                previews.len(),
                0,
                selected_payload(&next, selected.evidence)?,
            )?;
            package = next;
        }
        Ok((!package.shares_snapshot(self)).then_some(package))
    }
}
