//! Row-major scalar projection of an XLSB worksheet, independent of the
//! optional binary index. Only the grid resolves cell formula tokens.

use std::io::Cursor;
use std::ops::ControlFlow;

use super::{CellValue, Error, Result, SourceInner, Tolerance, ToleranceReport, WorksheetData};
use crate::binary_index::{CellOffset, LimitKind, Limits, MAX_COLUMN_INDEX};
use crate::package::cells_reader::{
    CellContent, CellsReader, DataRecord, FormulaSite, GroupRole, Scalar, decode_cell,
    orphan_definition, parse_row_info, shared_value,
};
use crate::package::records::Stream;
use crate::raw::{self, kind};

enum Phase {
    Preamble,
    Rows,
    Features,
    Finished,
}

/// The grid consumes worksheet views and feature collections from a
/// contiguous stream. Retain only the sections outside the cell table.
/// Even misplaced cell and group records need only their kind here.
fn append_metadata(
    bytes: &mut Vec<u8>,
    record: raw::Record<'_>,
    limits: raw::Limits,
) -> Result<()> {
    let data = match DataRecord::classify(record.kind()) {
        DataRecord::Cell | DataRecord::Definition(_) | DataRecord::Row => &[][..],
        DataRecord::Other | DataRecord::End => record.payload(),
    };
    // At most two kind bytes and four length bytes per BIFF12 record.
    bytes
        .try_reserve(6 + data.len())
        .map_err(|source| Error::Allocation {
            resource: "worksheet metadata records",
            source,
        })?;
    raw::Encoder::new(bytes, limits).write_record(record.kind(), data)?;
    Ok(())
}

/// Defer SST expansion until delivery. Repeated references to a long string
/// must not multiply the memory held by a single row.
enum Value {
    Scalar(Scalar),
    Shared(u32),
}

#[derive(Default)]
struct Row {
    cells: Vec<(CellOffset, Value)>,
    unordered: bool,
}

impl Row {
    #[inline(always)]
    fn push(&mut self, offset: CellOffset, value: Value) -> Result<()> {
        // The checked view of the complete grid ends at XFD.
        if offset.column > MAX_COLUMN_INDEX {
            return Ok(());
        }
        if self
            .cells
            .last()
            .is_some_and(|(prev, _)| prev.column >= offset.column)
        {
            self.unordered = true;
        }
        self.cells
            .try_reserve(1)
            .map_err(|source| Error::Allocation {
                resource: "worksheet scalar row",
                source,
            })?;
        self.cells.push((offset, value));
        Ok(())
    }

    fn flush<B>(
        &mut self,
        visit: &mut impl FnMut(CellOffset, Value) -> Result<ControlFlow<B>>,
    ) -> Result<ControlFlow<B>> {
        if self.unordered {
            // The grid inserts into a coordinate map. For equal columns the
            // last record wins, including an explicit blank.
            self.cells
                .sort_unstable_by_key(|(at, _)| (at.column, std::cmp::Reverse(at.offset)));
            self.cells.dedup_by_key(|(at, _)| at.column);
            self.unordered = false;
        }
        for (offset, value) in self.cells.drain(..) {
            if let ControlFlow::Break(result) = visit(offset, value)? {
                return Ok(ControlFlow::Break(result));
            }
        }
        Ok(ControlFlow::Continue(()))
    }
}

impl SourceInner {
    pub(super) fn visit_sheet_values<B>(
        &self,
        worksheet: WorksheetData<'_>,
        sheet_index: usize,
        limits: Limits,
        mut visit: impl FnMut(CellOffset, CellValue) -> ControlFlow<B>,
    ) -> Result<(ControlFlow<B>, ToleranceReport)> {
        let mut report = ToleranceReport::default();
        let mut strings = None;
        let mut deliver = |offset, value| {
            let value = match value {
                Value::Scalar(value) => value.into(),
                Value::Shared(index) => {
                    let table = match &strings {
                        Some(table) => table,
                        None => strings.insert(self.shared_strings()?),
                    };
                    shared_value(table.as_slice(), index, limits.raw)?
                },
            };
            Ok(visit(offset, value))
        };
        let cell_xf_count = self.styles()?.cell_xfs.len();
        let context = self.formula_context.for_sheet(sheet_index);
        let mut phase = Phase::Preamble;
        let mut metadata = Vec::new();
        let mut reader = None;
        let mut previous_row = None;
        let mut formula: Option<FormulaSite> = None;
        let mut ranges = Vec::new();
        let mut current = Row::default();
        let mut record_count = 0usize;
        let mut cell_count = 0usize;
        let flow = worksheet.visit(
            limits,
            #[inline(always)]
            |record| {
                record_count += 1;
                if record_count > limits.max_records {
                    if let ControlFlow::Break(value) = current.flush(&mut deliver)? {
                        return Ok(ControlFlow::Break(value));
                    }
                    return Err(Error::limit(
                        LimitKind::WorksheetRecords,
                        record_count,
                        limits.max_records,
                    ));
                }
                let typ = record.kind();
                let data = record.payload();
                match phase {
                    Phase::Preamble => {
                        append_metadata(&mut metadata, record, limits.raw)?;
                        if typ == kind::BEGIN_SHEET_DATA {
                            let prefix = Cursor::new(std::mem::take(&mut metadata));
                            let mut header = CellsReader::new(
                                Stream::new(prefix, limits.raw),
                                &[],
                                &context,
                                cell_xf_count,
                                limits.raw,
                                self.leniency,
                            )?;
                            report = std::mem::take(&mut header.tolerance);
                            reader = Some(header);
                            phase = Phase::Rows;
                        }
                        return Ok(ControlFlow::Continue(()));
                    },
                    Phase::Rows => {},
                    Phase::Features => {
                        append_metadata(&mut metadata, record, limits.raw)?;
                        if typ == kind::END_SHEET {
                            phase = Phase::Finished;
                        }
                        return Ok(ControlFlow::Continue(()));
                    },
                    Phase::Finished => return Ok(ControlFlow::Continue(())),
                }
                let next = DataRecord::classify(typ);
                if let Some(site) = formula.take() {
                    match site.follow(next, data, limits.raw, &ranges, |range| *range)? {
                        GroupRole::Definition(frame) => {
                            ranges.try_reserve(1).map_err(|source| Error::Allocation {
                                resource: "worksheet formula ranges",
                                source,
                            })?;
                            ranges.push(frame.range);
                            return Ok(ControlFlow::Continue(()));
                        },
                        GroupRole::Member(_) | GroupRole::Standalone => {},
                    }
                }
                match next {
                    DataRecord::Row => {
                        let info = parse_row_info(
                            data,
                            cell_xf_count,
                            previous_row,
                            Tolerance::recording(&mut report),
                            false,
                        )?;
                        // Cells before the first header already belong to row zero.
                        // Its explicit header continues that same row.
                        if info.row != previous_row.unwrap_or(0)
                            && let ControlFlow::Break(value) = current.flush(&mut deliver)?
                        {
                            return Ok(ControlFlow::Break(value));
                        }
                        previous_row = Some(info.row);
                    },
                    DataRecord::End => {
                        if let ControlFlow::Break(value) = current.flush(&mut deliver)? {
                            return Ok(ControlFlow::Break(value));
                        }
                        phase = Phase::Features;
                    },
                    DataRecord::Cell => {
                        cell_count += 1;
                        if cell_count > limits.max_cells {
                            if let ControlFlow::Break(value) = current.flush(&mut deliver)? {
                                return Ok(ControlFlow::Break(value));
                            }
                            return Err(Error::limit(
                                LimitKind::WorksheetCells,
                                cell_count,
                                limits.max_cells,
                            ));
                        }
                        let row = previous_row.unwrap_or(0);
                        let (header, content) = decode_cell(
                            typ,
                            data,
                            row,
                            cell_xf_count,
                            limits.raw,
                            self.leniency,
                            &mut report,
                        )?;
                        let offset = CellOffset {
                            row,
                            column: header.col,
                            offset: u64::try_from(record.offset()).map_err(|_source| {
                                Error::CapacityOverflow {
                                    resource: "worksheet cell offset",
                                }
                            })?,
                            record_kind: typ.get(),
                        };
                        let value = match content {
                            CellContent::Scalar(value) => Value::Scalar(value),
                            CellContent::Formula {
                                cached_value,
                                streams,
                                ..
                            } => {
                                formula = Some(FormulaSite::new((row, header.col), &streams)?);
                                Value::Scalar(cached_value)
                            },
                            CellContent::Shared(index) => Value::Shared(index),
                            CellContent::Rich(rich) => Value::Scalar(Scalar::String(rich.text)),
                        };
                        current.push(offset, value)?;
                    },
                    DataRecord::Definition(_) => return Err(orphan_definition()),
                    DataRecord::Other => {},
                }
                Ok(ControlFlow::Continue(()))
            },
        )?;
        if flow.is_continue() {
            let (Some(mut reader), Phase::Features | Phase::Finished) = (reader, phase) else {
                return Err(Error::UnexpectedEndOfStream("BIFF12 record header"));
            };
            reader.read_feature_tail(Cursor::new(metadata))?;
            report.append(&reader.tolerance);
        }
        Ok((flow, report))
    }
}
