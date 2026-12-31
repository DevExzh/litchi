//! Whole rows are cut at group boundaries. Locate each one by the parser's
//! cell terminators, ignoring lookalike controls in other destinations.

mod cells;
mod definition;
mod joins;
use definition::Definition;

use super::{
    C, CELL_BORDERS, Change, Commit, Controls, Edit, Error, Lexer, Package, ROW_BORDERS, Row,
    Splices, TableTarget as Target, Token, body_words, same_row, splice_body_ranges,
};
use crate::Border;
use crate::table::MAX_TABLE_CELLS_PER_ROW;

/// A change to the top-level RTF tables. Indices are zero based.
#[derive(Debug)]
pub enum TableChange<'a> {
    /// Append a table with a row count, column widths in twips, initial
    /// cell texts and borders in the order used by TableFormat.
    Append(
        usize,
        &'a [u16],
        &'a [Vec<&'a str>],
        &'a [Option<Border>; 6],
    ),
    /// Insert empty rows at the table and row index, one column count per row.
    Rows(usize, usize, &'a [usize]),
    /// Append a cell to a table row with text and a width in twips.
    Cell(usize, usize, &'a str, u16),
    /// Insert a cell at a zero-based position in one row, or all rows of the table.
    InsertCell(usize, Option<usize>, usize, &'a str, u16),
    /// Delete one cell or the same column across the table.
    DeleteCell(usize, Option<usize>, usize),
    /// Move a column to its final zero-based position in the table.
    MoveColumn(usize, usize, usize),
    /// Remove an ordered selection of whole tables or whole rows.
    Remove(&'a [Target]),
}

#[cold]
fn unsafe_row() -> Error {
    Error::unsupported_source(
        "RTF table edit needs complete, unmerged top-level rows with independent definitions",
    )
}

fn cell_text(out: &mut Vec<u8>, text: &str) -> Result<(), Error> {
    out.extend_from_slice(br"{\pard\plain\intbl ");
    super::super::destination_splice::encode_text(text, true, out)?;
    out.extend_from_slice(br"\cell }");
    Ok(())
}

fn boundary(out: &mut Vec<u8>, edge: i32, width: u16) -> Result<(), Error> {
    if width == 0 || edge > crate::table::MAX_TABLE_GEOMETRY_TWIPS {
        return Err(Error::unsupported_source(
            "not enough space for this RTF cell width",
        ));
    }
    out.extend_from_slice(format!(r"\clftsWidth3\clwWidth{width}\cellx{edge}").as_bytes());
    Ok(())
}

fn write_row(
    out: &mut Vec<u8>,
    widths: &[u16],
    cells: &[&str],
    borders: &[Option<Border>; 6],
    first: bool,
    last: bool,
    (mut edge, position): (i32, &str),
) -> Result<(), Error> {
    if cells.len() > widths.len() {
        return Err(unsafe_row());
    }
    out.extend_from_slice(position.as_bytes());
    let mut controls = Controls::default();
    controls.borders(&ROW_BORDERS, *borders)?;
    out.extend_from_slice(controls.insert.as_bytes());
    let [top, bottom, left, right, horizontal, vertical] = *borders;
    for (i, &width) in widths.iter().enumerate() {
        controls.insert.clear();
        controls.replace.clear();
        controls.borders(
            &CELL_BORDERS,
            [
                if first { top } else { horizontal },
                if last { bottom } else { horizontal },
                if i == 0 { left } else { vertical },
                if i + 1 == widths.len() {
                    right
                } else {
                    vertical
                },
                None,
                None,
            ],
        )?;
        out.extend_from_slice(controls.insert.as_bytes());
        edge += i32::from(width);
        boundary(out, edge, width)?;
    }
    for i in 0..widths.len() {
        cell_text(out, cells.get(i).copied().unwrap_or_default())?;
    }
    out.extend_from_slice(br"\row ");
    Ok(())
}

fn simple(row: &Row<'_>, insert: bool) -> bool {
    row.revision() == Default::default()
        && row.cells().iter().all(|c| {
            c.nested_tables().is_empty()
                && (insert || c.merge() == Default::default())
                && c.revision().is_none()
        })
}

impl TableChange<'_> {
    fn removes(&self, t: usize, r: Option<usize>) -> bool {
        matches!(self, Self::Remove(targets) if targets.binary_search(&r.map_or(Target::Table(t), |r| Target::Row(t, r))).is_ok())
    }

    pub(in crate::edit) fn write_table(
        &self,
        edit: &Edit,
        out: &mut Vec<u8>,
        alignment: Option<super::Align>,
        indent: Option<i32>,
    ) -> Result<(), Error> {
        let Self::Append(count, widths, data, borders) = *self else {
            return Err(unsafe_row());
        };
        if count == 0
            || data.len() > count
            || count > 65_536
            || !(1..=MAX_TABLE_CELLS_PER_ROW).contains(&widths.len())
        {
            return Err(unsafe_row());
        }
        if indent.is_some_and(|n| !(-31680..=31680).contains(&n)) {
            return Err(unsafe_row());
        }
        let left = super::TableFormat::added_left_edge(
            alignment,
            indent,
            widths.iter().map(|&w| i32::from(w)).sum(),
        )
        .ok_or_else(unsafe_row)?;
        let mut position = Controls {
            insert: format!(r"\trowd\trgaph108\trleft{left}"),
            ..Default::default()
        };
        if alignment.is_some() || indent.is_some() {
            position.row(
                &[],
                &super::TableFormat {
                    alignment,
                    indent,
                    ..Default::default()
                },
                None,
            )?;
        }
        for i in 0..count {
            write_row(
                out,
                widths,
                data.get(i).map_or(&[], Vec::as_slice),
                borders,
                i == 0,
                i + 1 == count,
                (left, &position.insert),
            )?;
            edit.admit_replacement(out.len())?;
        }

        Ok(())
    }

    fn plan(
        &self,
        edit: &Edit,
        input: &str,
        alignment: Option<super::Align>,
        indent: Option<i32>,
    ) -> Result<Splices, Error> {
        let source = &edit.source;
        let arena = bumpalo::Bump::new();
        let mut lexer = Lexer::new_with_limits(input, &arena, source.limits())
            .for_document(source.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let mut words = body_words(&tokens, &spans, input);
        let mut out = Vec::new();
        if matches!(self, Self::Append(..)) {
            // Adjacent rows form a single table. Terminate a pending body
            // paragraph, or separate a preceding table with a paragraph mark.
            let last = words
                .filter(|w| matches!(w.control, C::TableRow | C::Par))
                .last();
            if source
                .body()
                .paragraphs()
                .last()
                .is_some_and(|p| p.text_range().end == source.body().len())
            {
                out.extend_from_slice(br"{\par }");
            } else if last.is_some_and(|w| matches!(w.control, C::TableRow)) {
                // The preceding producer may have left the root in table mode.
                out.extend_from_slice(br"{\pard\v\par }");
            }
            self.write_table(edit, &mut out, alignment, indent)?;
            let pos = tokens
                .iter()
                .rposition(|t| matches!(t, Token::CloseBrace))
                .and_then(|i| spans.get(i))
                .ok_or_else(unsafe_row)?
                .start;
            return Ok(vec![(pos..pos, out)]);
        }
        let mut places = None;
        let provenance = source.model().text_provenance();
        let mut edits = Vec::new();
        let mut removed = 0;
        let mut characters = super::super::producer_paragraphs::RowCharacters::default();
        for (t, table) in source.tables().iter().enumerate() {
            let whole = self.removes(t, None);
            let width = self.deleted_width(t, table.rows());
            removed += usize::from(whole);
            for (r, row) in table.rows().iter().enumerate() {
                let remove = self.removes(t, Some(r));
                removed += usize::from(remove);
                let insert = matches!(*self, Self::Rows(i, at, _) if i == t && at.min(table.row_count()-1)==r && at <= table.row_count());
                let cell = matches!(*self, Self::Cell(i,j,..) if (i,j)==(t,r));
                let cells = self.cells(t, r, width);
                if !(remove || whole || insert || cell || cells.is_some()) {
                    continue;
                }
                // The splice starts at the row definition. A field before
                // it would be left outside the table or on the new first row.
                if r == 0
                    && (whole || remove || matches!(self, Self::Rows(_, 0, _)))
                    && provenance
                        .table_starts
                        .get(t)
                        .is_some_and(|s| s.leading_field.is_some())
                {
                    return Err(Error::unsupported_source(
                        "a field precedes the first RTF row, move it inside the cell in Word before changing that row",
                    ));
                }
                if cells.is_some() {
                    if !simple(row, true) {
                        return Err(Error::unsupported_source(
                            "resolve tracked changes or move the inner table out of this RTF row before changing cells",
                        ));
                    }
                    self.check_cells(row)?;
                    if places.is_none() {
                        places = Some(crate::edit::StoryPlaces::for_cells(source)?);
                    }
                } else if !simple(row, insert) {
                    return Err(unsafe_row());
                }
                let anchor = |c| {
                    provenance
                        .cell((t, r, c))
                        .and_then(|s| s.terminator)
                        .ok_or_else(unsafe_row)
                };
                let first = anchor(0)?;
                let last = anchor(row.cell_count().saturating_sub(1))?;
                let mut start = None;
                let mut reset = None;
                let mut seen = false;
                let mut end_cell = None;
                let mut definition = Vec::new();
                let mut boundaries = 0;
                let mut defs = Vec::new();
                let mut raw = Vec::new();
                let (mut end, depth) = loop {
                    let w = words.next().ok_or_else(unsafe_row)?;
                    let pos = w.span.start;
                    if (remove || whole) && w.depth == 1 {
                        characters.record(w.control, w.span);
                    }
                    match w.control {
                        C::TableRow if pos < first => {
                            start = None;
                            reset = None;
                            defs.clear();
                            raw.clear();
                            definition.clear();
                            boundaries = 0;
                        },
                        C::Pard if w.depth == 1 => reset = Some(pos),
                        C::InTable if w.depth == 1 && start.is_none() => {
                            start = reset.or(Some(pos))
                        },
                        C::TableRowDefaults => {
                            if w.depth == 1 && start.is_none() {
                                start = Some(pos);
                            }
                            boundaries = 0;
                            definition.clear();
                        },
                        C::TableCell => {
                            seen |= pos == first;
                            if pos == last {
                                end_cell = Some(w.span.end);
                            }
                        },
                        C::TableRow => break (w.span.end, w.depth),
                        _ => {},
                    }
                    if (insert || cell || cells.is_some())
                        && boundaries < row.cell_count()
                        && (!definition.is_empty() || matches!(w.control, C::TableRowDefaults))
                    {
                        let end = w.span.end;
                        let boundary = matches!(w.control, C::CellX(_));
                        definition.push(w);
                        if boundary {
                            boundaries += 1;
                            if boundaries == row.cell_count() && cells.is_some() {
                                raw.append(&mut definition);
                            } else if boundaries == row.cell_count() {
                                defs.push((end, Definition::read(input, &definition)?));
                            }
                        }
                    }
                };
                if let Some(op) = cells {
                    if !seen {
                        return Err(unsafe_row());
                    }
                    op.plan(
                        input,
                        places.as_ref().ok_or_else(unsafe_row)?,
                        (t, r),
                        table,
                        &raw,
                        &mut edits,
                    )?;
                    continue;
                }
                let start = start
                    .filter(|&s| seen && s < first)
                    .ok_or_else(unsafe_row)?;
                let end_cell = end_cell.ok_or_else(unsafe_row)?;
                // Word often ends a row in a group holding a second definition.
                for _ in 1..depth {
                    let suffix = input
                        .as_bytes()
                        .get(end..)
                        .ok_or_else(unsafe_row)?
                        .trim_ascii_start();
                    let suffix = suffix
                        .strip_prefix(br"\ltrrow")
                        .or_else(|| suffix.strip_prefix(br"\rtlrow"))
                        .unwrap_or(suffix)
                        .trim_ascii_start();
                    if !suffix.starts_with(b"}") {
                        return Err(unsafe_row());
                    }
                    end = input.len() - suffix.len() + 1;
                }
                let line = provenance
                    .table_starts
                    .get(t)
                    .and_then(|s| s.leading_text)
                    .filter(|_| r == 0);
                match *self {
                    Self::Rows(_, at, counts) => {
                        let pos = if at == r { start } else { end };
                        let (_, definition) = defs.last().ok_or_else(unsafe_row)?;
                        definition.rows(edit, counts, &mut out)?;
                        if at == 0
                            && let Some(line) = line
                        {
                            // Keep the prefix with the old first cell, past the new rows.
                            let span = line.span(&spans).ok_or_else(unsafe_row)?;
                            let text = provenance
                                .cell((t, 0, 0))
                                .and_then(|s| s.text.as_ref())
                                .map_or(first, |s| s.start);
                            let prefix = if matches!(
                                tokens.get(line.token),
                                Some(Token::Control(C::Line))
                            ) {
                                br"\line ".to_vec()
                            } else {
                                input
                                    .as_bytes()
                                    .get(span.clone())
                                    .ok_or_else(unsafe_row)?
                                    .to_vec()
                            };
                            return Ok(vec![
                                (span, line.replacement()),
                                (pos..pos, out),
                                (text..text, prefix),
                            ]);
                        }
                        return Ok(vec![(pos..pos, out)]);
                    },
                    Self::Cell(_, _, text, width) => {
                        if width == 0 || row.cell_count() >= MAX_TABLE_CELLS_PER_ROW {
                            return Err(Error::unsupported_source(
                                "RTF row has no room for another cell",
                            ));
                        }
                        if defs.is_empty() {
                            return Err(unsafe_row());
                        }
                        for (pos, definition) in defs {
                            edits.push((pos..pos, definition.append_cell(width)?));
                        }
                        cell_text(&mut out, text)?;
                        // Definitions are already in source order. The extra
                        // cell belongs between the opening and closing copies.
                        let at = edits.partition_point(|(span, _)| span.start <= end_cell);
                        edits.insert(at, (end_cell..end_cell, out));
                        return Ok(edits);
                    },
                    _ => {
                        if let Some(line) = line {
                            let span = line.span(&spans).ok_or_else(unsafe_row)?;
                            let keep_boundary =
                                !whole && (1..table.row_count()).any(|r| !self.removes(t, Some(r)));
                            edits.push((
                                span,
                                if keep_boundary {
                                    line.replacement()
                                } else {
                                    Vec::new()
                                },
                            ));
                        }
                        let keep = characters.after_removal(input.as_bytes(), start..end);
                        edits.push((start..end, keep));
                        // Remove only the hidden mark separating adjacent grids.
                        if r + 1 == table.row_count()
                            && (whole || (0..table.row_count()).all(|r| self.removes(t, Some(r))))
                        {
                            if let Some(span) = provenance
                                .table_starts
                                .get(t)
                                .and_then(|t| t.separator)
                                .and_then(|i| spans.get(i))
                            {
                                // Leave a delimiter when removing the mark would join
                                // the next text to the preceding control word.
                                let bytes = input.as_bytes();
                                let mut marker = span.clone();
                                if marker.start > end
                                    && super::super::paragraph_removal_needs_delimiter(bytes, span)
                                    && bytes.get(span.end - 1) == Some(&b' ')
                                {
                                    marker.end -= 1;
                                }
                                edits.push((marker, Vec::new()));
                            }
                        }
                    },
                }
            }
        }
        if places.is_some() {
            super::order_edits(&mut edits);
        } else if !matches!(self, Self::Remove(targets) if removed == targets.len()) {
            return Err(unsafe_row());
        }
        Ok(edits)
    }
}

impl TableChange<'_> {
    /// A deleted paragraph mark leaves with its cell. All other revisions
    /// must remain, including deleted text of a removed cell.
    fn keeps_revisions(&self, before: &Package, after: &Package) -> bool {
        let (old, new) = (before.revisions().len(), after.revisions().len());
        if old == new {
            return true;
        }
        if !matches!(self, Self::Remove(_) | Self::DeleteCell(..)) {
            return false;
        }
        let others = |package: &Package, count: usize| {
            let mut events = Vec::new();
            for table in package.tables() {
                table.collect_revision_events(&mut events);
            }
            let marks = events
                .iter()
                .filter(|event| {
                    matches!(event, crate::CellStoryEvent::RevisionDeletion(at)
                        if package.revisions().get(at.index).is_some_and(crate::Revision::is_deleted_mark))
                })
                .count();
            count.checked_sub(marks)
        };
        let kept = others(before, old);
        old > new && kept.is_some() && kept == others(after, new)
    }

    fn verify(&self, before: &Package, after: &Package) -> bool {
        // Word repeats the row's table style handle on its cell paragraphs.
        // Raw shading and absent borders belong to the cell definitions.
        // All of them leave with their row or cell.
        let keep = |node: &&crate::opaque::Node| {
            !matches!(
                self,
                Self::Remove(_) | Self::DeleteCell(..) | Self::MoveColumn(..)
            ) || ![br"\yts".as_slice(), br"\cl", br"\brdrtbl"]
                .iter()
                .any(|name| node.source().starts_with(name))
        };
        if !self.keeps_paragraphs(before, after)
            || !super::super::same_source_runs(before, after)
            || before.sections().len() != after.sections().len()
            || !self.keeps_revisions(before, after)
            || !before
                .opaque()
                .iter()
                .filter(keep)
                .map(|n| n.source())
                .eq(after.opaque().iter().filter(keep).map(|n| n.source()))
        {
            return false;
        }
        let mut tables = after.tables().iter();
        let selection = super::Selection::new();
        for (t, table) in before.tables().iter().enumerate() {
            if self.removes(t, None) || (0..table.row_count()).all(|r| self.removes(t, Some(r))) {
                continue;
            }
            let Some(next) = tables.next() else {
                return false;
            };
            if table.direction() != next.direction() {
                return false;
            }
            let mut rows = next.rows().iter();
            for r in 0..=table.row_count() {
                if let Self::Rows(i, at, counts) = *self
                    && i == t
                    && at == r
                {
                    for &n in counts {
                        if !rows.next().is_some_and(|row| {
                            row.cell_count() == n && row.cells().iter().all(|c| c.text().is_empty())
                        }) {
                            return false;
                        }
                    }
                }
                let Some(a) = table.rows().get(r) else { break };
                if self.removes(t, Some(r)) {
                    continue;
                }
                let Some(b) = rows.next() else { return false };
                if let Some(op) = self.cells(t, r, None) {
                    if !op.verify(before, after, (t, r), a, b) {
                        return false;
                    }
                    continue;
                }
                let mut count = a.cell_count();
                if let Self::Cell(i, j, text, width) = *self
                    && (i, j) == (t, r)
                {
                    count += 1;
                    if !b.cells().last().is_some_and(|c| {
                        c.text() == text
                            && c.preferred_width().and_then(|w| w.value()) == Some(width)
                    }) {
                        return false;
                    }
                }
                if b.cell_count() != count || !same_row(a, b, None, &selection) {
                    return false;
                }
            }
            if rows.next().is_some() {
                return false;
            }
        }
        if matches!(self, Self::Append(..)) && !tables.next().is_some_and(|t| self.matches_cells(t))
        {
            return false;
        }
        tables.next().is_none()
    }

    pub(in crate::edit) fn matches_inserted(
        &self,
        table: &crate::Table<'_>,
        position: &super::TableFormat,
    ) -> bool {
        self.matches_cells(table)
            && super::replay::position_matches(table, position.alignment, position.indent)
    }

    fn matches_cells(&self, table: &crate::Table<'_>) -> bool {
        let Self::Append(n, widths, data, _) = *self else {
            return false;
        };
        if table.row_count() != n {
            return false;
        }
        for (i, row) in table.rows().iter().enumerate() {
            if row.cell_count() != widths.len() {
                return false;
            }
            for (j, (cell, &w)) in row.cells().iter().zip(widths).enumerate() {
                if cell.text()
                    != data
                        .get(i)
                        .and_then(|r| r.get(j))
                        .copied()
                        .unwrap_or_default()
                    || cell.preferred_width().and_then(|v| v.value()) != Some(w)
                {
                    return false;
                }
            }
        }
        true
    }
}

impl Edit {
    /// Publish a structural table edit and its exact inverse on a fresh edit.
    ///
    /// # Errors
    /// Refuses protected content, ambiguous row boundaries, non-independent
    /// rows, invalid dimensions and changes that fail readback or exceed limits.
    pub fn commit_table_change(self, change: TableChange<'_>) -> Result<Commit, Error> {
        self.commit_table_with_position(change, None, None)
    }

    /// Append a table with the same alignment and indent on every row.
    /// The indent is measured in twips.
    ///
    /// # Errors
    /// Refuses positioning on other structural changes, invalid distances
    /// and the same sources as [Self::commit_table_change].
    pub fn commit_table_with_position(
        self,
        change: TableChange<'_>,
        alignment: Option<super::Align>,
        indent: Option<i32>,
    ) -> Result<Commit, Error> {
        if (alignment.is_some() || indent.is_some()) && !matches!(change, TableChange::Append(..)) {
            return Err(unsafe_row());
        }
        let count = match &change {
            TableChange::Rows(_, _, counts) => counts.len(),
            TableChange::Remove(targets) => targets.len(),
            _ => 1,
        };
        if self.operation_count() != 0 || count == 0 {
            return Err(unsafe_row());
        }
        self.ensure_operation_room_for(count)?;
        let source = &self.source;
        super::super::ensure_changed_publication_allowed(source)?;
        let bytes = source.source_bytes().ok_or_else(unsafe_row)?;
        let input = std::str::from_utf8(bytes).map_err(|_| {
            Error::unsupported_source("RTF table editing requires ASCII or UTF-8 source bytes")
        })?;
        let edits = change.plan(&self, input, alignment, indent)?;
        self.admit_replacement(edits.iter().map(|(_, b)| b.len()).sum())?;
        let output = splice_body_ranges(bytes, &edits, source.limits())?;
        // The source was read without an error, so a malformed result means
        // that the row cannot take this change, not that the file is damaged.
        let candidate =
            Package::from_bytes_with_options(&output, source.options()).map_err(|e| match e {
                crate::Error::MalformedDocument(_) => Error::unsupported_source(
                    "RTF table edit would conflict with the positioning or merging of the row",
                ),
                e => e.into(),
            })?;
        if (alignment.is_some() || indent.is_some())
            && candidate
                .tables()
                .last()
                .is_none_or(|table| !super::replay::position_matches(table, alignment, indent))
        {
            return Err(unsafe_row());
        }
        let conflict = if source.fields().len() != candidate.fields().len() {
            Some("RTF table edit would affect a field or hyperlink")
        } else if source.pictures().len() != candidate.pictures().len()
            || source.shapes().len() != candidate.shapes().len()
            || source.objects().len() != candidate.objects().len()
        {
            Some("RTF table edit would affect a drawing or embedded object")
        } else if source.notes().len() != candidate.notes().len()
            || source.annotations().len() != candidate.annotations().len()
        {
            Some("RTF table edit would affect a note or comment")
        } else if source.model().bookmarks().bookmarks().len()
            != candidate.model().bookmarks().bookmarks().len()
        {
            Some("RTF table edit would affect a bookmark")
        } else if bytes == output || !change.verify(source, &candidate) {
            Some(if source.opaque().len() != candidate.opaque().len() {
                "RTF table edit would affect an unknown control or destination"
            } else {
                "RTF table edit would change a neighbouring row, paragraph or its formatting"
            })
        } else {
            None
        };
        if let Some(reason) = conflict {
            return Err(Error::unsupported_source(reason));
        }
        let delta = Change::RootTransfer {
            vocabulary: "mark.transfer",
            effect: "body:tables".into(),
            before: bytes.to_vec(),
            after: output,
        };
        Ok(Commit::new(self.source, candidate, count, vec![delta]))
    }
}
