//! Flat table row definitions. Match every row and cell boundary against the
//! native table order before touching an individual control.

use std::ops::Range;

use super::{ControlWord, Error, Mark, Package, Source, Splice, Token};
use crate::table::{Row, TableCellVerticalAlignment, TableRowHeight};

/// Properties of an existing table row. Omitted values retain their spelling.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct RowPatch {
    /// Repeat the row as a header. Repeating rows must form a contiguous
    /// prefix. Only its last row can be removed or its next row added.
    pub header: Option<bool>,
    /// Keep the row together across page breaks.
    pub keep_together: Option<bool>,
    /// Height in twips. The existing exact or minimum height mode is retained.
    pub height: Option<u16>,
}

impl RowPatch {
    fn height_mode(self, row: &Row<'_>) -> Option<TableRowHeight> {
        self.height.map(|twips| match row.geometry().height() {
            TableRowHeight::Exact(_) => TableRowHeight::Exact(twips),
            _ => TableRowHeight::Minimum(twips),
        })
    }

    fn apply(self, row: &mut Row<'_>) {
        let mut layout = *row.layout();
        if let Some(value) = self.header {
            layout.header = value;
        }
        if let Some(value) = self.keep_together {
            layout.keep_together = value;
        }
        row.set_layout(layout);
        if let Some(height) = self.height_mode(row) {
            let mut geometry = row.geometry();
            geometry.set_height(height);
            row.set_geometry(geometry);
        }
    }
}

impl super::super::Edit {
    /// Stage layout changes to a top-level table row, using zero-based indices.
    ///
    /// # Errors
    /// Returns an error for missing rows, empty changes, heights outside
    /// 1 through 31680 twips, conflicting edits or finite limits.
    pub fn set_row_layout(
        &mut self,
        table: usize,
        row: usize,
        patch: RowPatch,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::Row { table, row, patch })
    }

    /// Stage vertical alignment for a top-level cell, using zero-based indices.
    ///
    /// # Errors
    /// Returns an error for missing cells, conflicting edits or finite limits.
    pub fn set_cell_alignment(
        &mut self,
        table: usize,
        row: usize,
        cell: usize,
        alignment: TableCellVerticalAlignment,
    ) -> Result<&mut Self, Error> {
        self.stage_mark(Mark::Cell {
            table,
            row,
            cell,
            alignment,
        })
    }
}

pub(super) fn row(package: &Package, table: usize, row: usize) -> Result<&Row<'_>, Error> {
    package
        .tables()
        .get(table)
        .and_then(|table| table.rows().get(row))
        .ok_or(Error::DestinationOutOfRange("table row"))
}

struct Definition {
    controls: Range<usize>,
    cells: Vec<usize>,
    ambiguous: bool,
    header: bool,
}

pub(super) struct Rows(Vec<Vec<Definition>>);

impl Rows {
    pub(super) fn locate(source: &Source<'_>, package: &Package) -> Result<Self, Error> {
        let refuse = || {
            Error::unsupported_source(
                "RTF table layout needs one flat row definition per row with explicit cell boundaries",
            )
        };
        let mut depth = 0usize;
        let mut definitions = Vec::new();
        let mut current: Option<Definition> = None;
        let mut pending_alignment = false;
        for (index, (token, span)) in source.tokens.iter().zip(&source.spans).enumerate() {
            if matches!(token, Token::Control(_)) && source.fallbacks.skips(span.start) {
                continue;
            }
            match token {
                Token::OpenBrace => depth += 1,
                Token::CloseBrace => depth = depth.saturating_sub(1),
                Token::Control(ControlWord::TableCellMerge(..)) => return Err(refuse()),
                Token::Control(ControlWord::TableNestingLevel(Some(level))) if *level > 1 => {
                    return Err(refuse());
                },
                Token::Control(ControlWord::TableRowDefaults) => {
                    if depth != 1 || current.is_some() {
                        return Err(refuse());
                    }
                    current = Some(Definition {
                        controls: index + 1..index + 1,
                        cells: Vec::new(),
                        ambiguous: false,
                        header: false,
                    });
                },
                Token::Control(ControlWord::CellX(_)) => {
                    if depth != 1 {
                        return Err(refuse());
                    }
                    current.as_mut().ok_or_else(refuse)?.cells.push(index);
                    pending_alignment = false;
                },
                Token::Control(ControlWord::TableRowHeader(_)) => {
                    let def = current.as_mut().ok_or_else(refuse)?;
                    def.ambiguous |= depth != 1 || !def.cells.is_empty() || def.header;
                    def.header = true;
                },
                Token::Control(ControlWord::TableRowKeep(_) | ControlWord::TableRowHeight(_)) => {
                    if let Some(def) = &mut current {
                        // A row control after a cell edge may override the
                        // prefix. Never insert a second definition there.
                        def.ambiguous |= depth != 1 || !def.cells.is_empty();
                    }
                },
                Token::Control(ControlWord::TableCellVerticalAlignment(..)) => {
                    if let Some(def) = &mut current {
                        def.ambiguous |= depth != 1 || pending_alignment;
                        pending_alignment = true;
                    }
                },
                Token::Control(ControlWord::TableRow) => {
                    let mut def = current.take().ok_or_else(refuse)?;
                    // The terminator can have its own character formatting
                    // group. The row definition ends at its final cell edge,
                    // before any of the cell stories and the row terminator.
                    def.ambiguous |= pending_alignment;
                    pending_alignment = false;
                    def.controls.end = *def.cells.last().ok_or_else(refuse)?;
                    definitions.push(def);
                },
                _ => {},
            }
        }
        if current.is_some() {
            return Err(refuse());
        }
        let mut definitions = definitions.into_iter();
        let mut tables = Vec::new();
        for table in package.tables() {
            let mut rows = Vec::new();
            for row in table.rows() {
                let def = definitions.next().ok_or_else(refuse)?;
                if def.cells.len() != row.cell_count() {
                    return Err(refuse());
                }
                for (&at, cell) in def.cells.iter().zip(row.cells()) {
                    if !cell.nested_tables().is_empty()
                        || !matches!(source.tokens.get(at), Some(Token::Control(ControlWord::CellX(x))) if Some(*x) == cell.right_boundary())
                    {
                        return Err(refuse());
                    }
                }
                rows.push(def);
            }
            tables.push(rows);
        }
        if definitions.next().is_some() {
            return Err(refuse());
        }
        Ok(Self(tables))
    }

    pub(super) fn splice(
        &self,
        source: &Source<'_>,
        package: &Package,
        mark: &Mark,
        out: &mut Vec<Splice>,
    ) -> Result<(), Error> {
        let bounds = || Error::unsupported_source("RTF table definition is out of bounds");
        let definition = |table: usize, row: usize| {
            self.0
                .get(table)
                .and_then(|rows| rows.get(row))
                .filter(|def| !def.ambiguous)
                .ok_or_else(|| {
                    Error::unsupported_source(
                        "RTF row properties require an unambiguous flat row prefix",
                    )
                })
        };
        match *mark {
            Mark::Row {
                table,
                row: index,
                patch,
            } => {
                let row = row(package, table, index)?;
                let def = definition(table, index)?;
                if let Some(header) = patch.header {
                    let definitions = self.0.get(table).ok_or_else(bounds)?;
                    let rows = package.tables().get(table).ok_or_else(bounds)?.rows();
                    if definitions
                        .iter()
                        .zip(rows)
                        .any(|(def, row)| def.ambiguous || def.header != row.layout().header)
                        || !header_prefix(rows.iter().map(|row| row.layout().header))
                        || !header_prefix(rows.iter().enumerate().map(|(i, row)| {
                            if i == index {
                                header
                            } else {
                                row.layout().header
                            }
                        }))
                    {
                        return Err(Error::unsupported_source(
                            "RTF header rows must form one contiguous prefix starting at the first row",
                        ));
                    }
                }
                let anchor = source
                    .spans
                    .get(def.controls.start)
                    .ok_or_else(bounds)?
                    .start;
                for (value, name) in [(patch.header, "trhdr"), (patch.keep_together, "trkeep")] {
                    if let Some(on) = value {
                        source.control_splice(
                            def.controls.clone(),
                            anchor,
                            &[name.as_bytes()],
                            if on {
                                format!("\\{name}")
                            } else {
                                String::new()
                            },
                            out,
                        )?;
                    }
                }
                if let Some(height) = patch.height_mode(row) {
                    let signed = match height {
                        TableRowHeight::Exact(h) => -i32::from(h),
                        TableRowHeight::Minimum(h) => i32::from(h),
                        TableRowHeight::Automatic => 0,
                    };
                    source.control_splice(
                        def.controls.clone(),
                        anchor,
                        &[b"trrh"],
                        format!("\\trrh{signed}"),
                        out,
                    )?;
                }
            },
            Mark::Cell {
                table,
                row,
                cell,
                alignment,
            } => {
                let def = definition(table, row)?;
                let start = if cell == 0 {
                    def.controls.start
                } else {
                    def.cells.get(cell - 1).ok_or_else(bounds)? + 1
                };
                let end = *def.cells.get(cell).ok_or_else(bounds)?;
                let control = match alignment {
                    TableCellVerticalAlignment::Top => "\\clvertalt",
                    TableCellVerticalAlignment::Center => "\\clvertalc",
                    TableCellVerticalAlignment::Bottom => "\\clvertalb",
                };
                source.control_splice(
                    start..end,
                    source.spans.get(end).ok_or_else(bounds)?.start,
                    &[b"clvertalt", b"clvertalc", b"clvertalb"],
                    control.to_owned(),
                    out,
                )?;
            },
            _ => return Err(Error::Internal("expected an RTF table edit")),
        }
        Ok(())
    }
}

// A header after an ordinary row is ineffective. Requiring a prefix
// both before and after the splice makes each flag its effective value.
fn header_prefix(flags: impl Iterator<Item = bool>) -> bool {
    !flags.skip_while(|flag| *flag).any(|flag| flag)
}

pub(super) fn verify(source: &Package, candidate: &Package, marks: &[Mark]) -> bool {
    if source.tables().len() != candidate.tables().len() {
        return false;
    }
    for (table, (left, right)) in source.tables().iter().zip(candidate.tables()).enumerate() {
        if left.direction() != right.direction() || left.row_count() != right.row_count() {
            return false;
        }
        // Two separately valid edits can still create a gap together.
        if marks.iter().any(
            |m| matches!(m, Mark::Row {table:t, patch, ..} if *t==table && patch.header.is_some()),
        ) && !header_prefix(right.rows().iter().map(|row| row.layout().header))
        {
            return false;
        }
        for (row, (before, after)) in left.rows().iter().zip(right.rows()).enumerate() {
            let mut expected = std::borrow::Cow::Borrowed(before);
            for mark in marks {
                match *mark {
                    Mark::Row {
                        table: t,
                        row: r,
                        patch,
                    } if (t, r) == (table, row) => patch.apply(expected.to_mut()),
                    Mark::Cell {
                        table: t,
                        row: r,
                        cell,
                        alignment,
                    } if (t, r) == (table, row) => {
                        let Some(cell) = expected.to_mut().cell_mut(cell) else {
                            return false;
                        };
                        let mut layout = *cell.layout();
                        layout.vertical_alignment = Some(alignment);
                        cell.set_layout(layout);
                    },
                    _ => {},
                }
            }
            if format!("{expected:?}") != format!("{after:?}") {
                return false;
            }
        }
    }
    true
}
