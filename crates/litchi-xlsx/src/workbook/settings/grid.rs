//! Structural worksheet edits and workbook-wide A1 dependencies.

use super::{guard, splice};
use crate::ole_objects::{OleObjectAnchor, embedded};
use crate::part_edit::{Staged, exclusively_owned};
use crate::{EditOptions, Package, Result, raw};
use litchi_sheet::{COLUMNS, ROWS, Rect};

mod band;
mod body;
mod deletions;
mod groups;
mod links;
mod markup;
mod order;
mod pivots;
mod references;
mod related;
mod rules;
#[cfg(test)]
mod tests;
mod xml;

/// A new blank row, including optional explicit blank cell records.
#[derive(Clone, Copy, Debug, Default)]
pub struct NewRow {
    /// Height in points.
    pub height: Option<crate::Height>,
    /// Hide this row.
    pub hidden: bool,
    /// Number of blank cells starting at column A.
    pub cells: u32,
}

/// Coordinates and sheet positions are zero-based.
#[derive(Clone, Copy, Debug)]
pub enum Change<'a> {
    /// Insert consecutive rows before the row at the given position.
    Rows(u32, &'a [NewRow]),
    /// Insert one column with optional width and hidden state.
    Column(u32, Option<crate::Width>, bool),
    /// Delete a contiguous row or column interval by start and length.
    Delete { rows: bool, start: u32, count: u32 },
    /// Move one line to its final position or exchange two lines.
    Reorder {
        rows: bool,
        from: u32,
        to: u32,
        swap: bool,
    },
    /// Delete individual rows or columns in order, at their then-current positions.
    DeleteLines { rows: bool, positions: &'a [u32] },
    /// Delete a rectangle and move its neighbors up or left within its band.
    Cells { area: Rect, up: bool },
    /// Delete individual lines within one band at their then-current positions.
    /// Requires a stored cell that moves on every cut. Use individual cell
    /// deletions for shifts that need intermediate rule or object updates.
    DeleteBand {
        area: Rect,
        up: bool,
        positions: &'a [u32],
    },
}

#[derive(Clone, Copy)]
struct Shift<'a> {
    context: Option<&'a markup::Context<'a>>,
    live: &'a [u32],
    band: Option<Rect>,
    cuts: &'a [deletions::Cut],
    first_cut: u32,
    at: u32,
    count: u32,
    rows: bool,
    insert: bool,
}

impl Shift<'_> {
    #[cold]
    fn dependency(self, part: &litchi_opc::PackURI, error: crate::Error) -> crate::Error {
        if self.band.is_some()
            && let crate::Error::Refused(refusal) = &error
        {
            return crate::Error::GridDependency {
                part: part.to_string(),
                reason: refusal.reason(),
            };
        }
        error
    }

    fn translation(self, area: Rect) -> Option<i64> {
        let (first, last, x, y) = if self.rows {
            (
                area.start().row().get(),
                area.end().0 - 1,
                area.start().column().get(),
                area.end().1 - 1,
            )
        } else {
            (
                area.start().column().get(),
                area.end().1 - 1,
                area.start().row().get(),
                area.end().0 - 1,
            )
        };
        if let Some(order) = self.order() {
            return order.translation(first, last);
        }
        if last < self.at || self.bounds().is_some_and(|(lo, hi)| y < lo || x > hi) {
            return Some(0);
        }
        if self.bounds().is_some_and(|(lo, hi)| x < lo || y > hi)
            || first != last && last == self.limit() - 1
        {
            return None;
        }
        let (a, b) = self.interval(first, last)?;
        (b - a == last - first).then_some(i64::from(a) - i64::from(first))
    }

    fn move_attachment(self, anchor: &mut OleObjectAnchor) -> Result<()> {
        let resizing = anchor.size_with_cells == Some(true);
        let (first, last, offset) = if self.rows {
            (
                anchor.from.column,
                anchor.to.column,
                anchor.to.column_offset,
            )
        } else {
            (anchor.from.row, anchor.to.row, anchor.to.row_offset)
        };
        if let Some((lo, hi)) = self.bounds()
            && (first < lo
                || first > hi
                || resizing && (last > hi + 1 || last == hi + 1 && offset > 0))
        {
            return Ok(());
        }
        let count = if resizing { 2 } else { 1 };
        for (i, marker) in [&mut anchor.from, &mut anchor.to]
            .into_iter()
            .take(count)
            .enumerate()
        {
            let (at, offset) = if self.rows {
                (&mut marker.row, &mut marker.row_offset)
            } else {
                (&mut marker.column, &mut marker.column_offset)
            };
            // A zero offset on the far edge belongs to the preceding cell.
            if self.insert && i == 1 && *at == self.at && *offset == 0 {
                continue;
            }
            match self.point(*at) {
                Some(next) if next < self.limit() => *at = next,
                None if !self.insert => {
                    *at = self.boundary(*at);
                    *offset = 0;
                },
                _ => {
                    return Err(unsupported(
                        "an embedded file would cross the worksheet edge. Move it first",
                    ));
                },
            }
        }
        Ok(())
    }

    fn limit(self) -> u32 {
        if self.rows { ROWS } else { COLUMNS }
    }
}

type GridResult<T> = std::result::Result<T, &'static str>;
const INVALID: &str = "ambiguous or out-of-bounds worksheet coordinates";

#[cold]
#[inline(never)]
fn unsupported(reason: &'static str) -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "edit_grid",
        reason,
    )
}

fn invalid() -> crate::Error {
    unsupported(INVALID)
}

impl Package {
    /// Insert or delete worksheet records and shift dependent references.
    /// The returned patch can be replayed and reversed with [Self::apply_opc].
    ///
    /// # Errors
    /// Refuses an invalid position or a dependency that cannot move safely.
    #[cold]
    pub fn edit_grid(
        &self,
        sheet: usize,
        change: Change<'_>,
        options: EditOptions,
    ) -> Result<crate::opc::Commit> {
        let book = self.workbook_ref();
        let sheets = &book.inner.sheets;
        let tab = sheets.get(sheet).ok_or_else(invalid)?;
        if matches!(change, Change::DeleteBand { .. }) {
            deletions::check_metadata(self.opc().get_part(&tab.part_uri)?.blob())
                .map_err(unsupported)?;
        }
        let mut live = Vec::new();
        let mut cuts = Vec::new();
        let mut order = None;
        let (rows, at, count, insert) = match change {
            Change::Rows(at, lines) => {
                let mut minimum_bytes = 0usize;
                for row in lines {
                    if row.cells > COLUMNS {
                        return Err(invalid());
                    }
                    minimum_bytes = minimum_bytes.saturating_add(17 + row.cells as usize * 11);
                }
                raw::check_source_bytes(minimum_bytes, &self.opc().read_limits())?;
                (
                    true,
                    at,
                    u32::try_from(lines.len()).map_err(|_| invalid())?,
                    true,
                )
            },
            Change::Reorder {
                rows,
                from,
                to,
                swap,
            } => {
                if from == to || from.max(to) >= if rows { ROWS } else { COLUMNS } {
                    return Err(invalid());
                }
                order = Some(order::Order { from, to, swap });
                (rows, from.min(to), 1, false)
            },
            Change::Column(at, ..) => (false, at, 1, true),
            Change::Delete { rows, start, count } => (rows, start, count, false),
            Change::DeleteLines { rows, positions }
            | Change::DeleteBand {
                up: rows,
                positions,
                ..
            } => {
                live = deletions::plan(
                    positions,
                    if rows { ROWS } else { COLUMNS },
                    matches!(change, Change::DeleteBand { .. }).then_some(&mut cuts),
                )
                .map_err(unsupported)?;
                (
                    rows,
                    *positions.iter().min().ok_or_else(invalid)?,
                    positions.len() as u32,
                    false,
                )
            },
            Change::Cells { area, up } => {
                if up {
                    (true, area.start().row().get(), area.rows(), false)
                } else {
                    (false, area.start().column().get(), area.columns(), false)
                }
            },
        };
        let change = match change {
            Change::Cells { area, .. }
                if (rows && area.columns() == COLUMNS) || (!rows && area.rows() == ROWS) =>
            {
                Change::Delete {
                    rows,
                    start: at,
                    count,
                }
            },
            other => other,
        };
        let band = match change {
            Change::Cells { area, .. } | Change::DeleteBand { area, .. } => Some(area),
            _ => None,
        };
        let context = (band.is_some() || order.is_some()).then(|| markup::Context {
            order,
            book,
            index: sheet,
            catalog: sheets.iter().map(|s| s.name.as_str()).collect(),
        });
        let shift = Shift {
            context: context.as_ref(),
            band,
            cuts: &cuts,
            live: &live,
            first_cut: match change {
                Change::DeleteLines { positions, .. } | Change::DeleteBand { positions, .. } => {
                    positions[0]
                },
                _ => at,
            },
            rows,
            at,
            count,
            insert,
        };
        if count == 0 || at >= shift.limit() || count > shift.limit() - at {
            return Err(invalid());
        }
        let mut staged = Staged::new_with_options(self, "edit_grid", options)?;
        let main = guard::owner(self.opc())?;
        let name = &tab.name;
        let owner = &tab.part_uri;
        let mut parts = std::collections::HashMap::new();
        if context.is_some() {
            parts.insert(owner.as_str().to_ascii_lowercase(), false);
        } else if !exclusively_owned(self.opc(), [owner])? {
            return Err(unsupported("shared worksheet ownership"));
        }
        if let Some(chart) = sheets
            .iter()
            .find(|s| s.kind == crate::WorksheetKind::Chart)
        {
            return Err(crate::Error::GridDependency {
                part: format!("chart sheet {:?}", chart.name),
                reason: "use Excel for this shift because Litchi cannot update chart references",
            });
        }
        let rels = self.opc().get_part(owner)?.rels();
        let objects = embedded::present(rels);
        let mut controls = rels
            .iter()
            .any(|r| matches!(r.reltype().rsplit('/').next(), Some("ctrlProp" | "control")));
        if !controls {
            for rel in rels
                .iter()
                .filter(|rel| rel.reltype().ends_with("/vmlDrawing"))
            {
                if embedded::legacy_control(self.opc().get_part(&rel.target_partname()?)?.blob()) {
                    controls = true;
                    break;
                }
            }
        }
        let anchored = objects || controls;
        let drawing = if anchored {
            litchi_spreadsheet_drawing::objects::drawing_of(rels)?
        } else {
            None
        };
        for rel in rels.iter() {
            let kind = rel.reltype().rsplit('/').next().unwrap_or_default();
            match kind {
                "hyperlink" | "printerSettings" => {},
                "oleObject" | "package" if objects => {},
                "image" if anchored => {},
                "pivotTable" if band.is_some() => {
                    let part = self.opc().get_part(&rel.target_partname()?)?;
                    shift
                        .pivot_location(part.blob())
                        .map_err(|e| shift.dependency(part.partname(), e))?;
                },
                "table" | "comments" | "vmlDrawing" | "drawing" | "ctrlProp" | "control"
                | "threadedComment"
                    if context.is_some()
                        && (kind != "threadedComment" || order.is_some())
                        && live.is_empty()
                        && (kind != "table" || band.is_some())
                        || anchored
                            && matches!(
                                kind,
                                "drawing" | "comments" | "vmlDrawing" | "ctrlProp" | "control"
                            ) =>
                {
                    let key = rel.target_partname()?.as_str().to_ascii_lowercase();
                    if parts.insert(key, false).is_some() {
                        return Err(unsupported("duplicate worksheet relationship"));
                    }
                },
                "table" => return Err(unsupported("cannot shift a worksheet table")),
                "comments" | "vmlDrawing" => {
                    return Err(unsupported("cannot shift comments or VML anchors"));
                },
                "drawing" => {
                    let part = self.opc().get_part(&rel.target_partname()?)?;
                    litchi_spreadsheet_drawing::grid::drawing(part.blob(), true, name, &|area| {
                        shift.moves(area)
                    })
                    .map_err(unsupported)?;
                },
                _ => {
                    return Err(unsupported(
                        "unsupported worksheet relationship for a grid edit",
                    ));
                },
            }
        }
        let mut changed = markup::check_parts(
            self.opc(),
            sheets,
            sheet,
            shift,
            &parts,
            drawing.as_ref(),
            Some((&mut staged, controls)),
        )?;
        if context.is_some() || anchored {
            changed |= shift.related(self, &mut staged, owner, name, &mut parts)?;
        }
        // Read formulas at their old coordinates. A pure translation does
        // not change a value, but a resized or partly erased input can.
        use crate::workbook::edit::arrays;
        let invalidated = arrays::invalidate_parts(
            book,
            &mut staged,
            arrays::Event::Shift {
                sheet,
                rows,
                insert,
                translation: &|area| shift.translation(area),
            },
        )?;
        for ws in sheets {
            if ws.kind != crate::workbook::WorksheetKind::Worksheet {
                return Err(unsupported("cannot shift a non-worksheet tab"));
            }
            let selected = ws.position == sheet;
            let uri = &ws.part_uri;
            if !selected && uri.is_equivalent_to(owner) {
                return Err(unsupported("shared worksheet ownership"));
            }
            let source = staged.blob(uri)?;
            // A cross-sheet A1 reference has a sheet separator, possibly escaped.
            if selected || band.is_none() || memchr::memchr2(b'!', b'&', source).is_some() {
                let decoded = raw::worksheet::encoding::utf8(source)?;
                let source = decoded.as_ref();
                let expanded = groups::expand(
                    source,
                    shift,
                    name,
                    selected,
                    raw::output_ceiling(&self.opc().read_limits()),
                )?;
                if let Some(bytes) = xml::rewrite(
                    expanded.as_deref().unwrap_or(source),
                    shift,
                    selected.then_some((change, anchored)),
                    name,
                    sheet,
                    false,
                )
                .map_err(|e| {
                    if let crate::Error::Refused(ref refusal) = e
                        && refusal.reason() == links::MISSING_CONTROL
                    {
                        return links::missing_control(source, &ws.name);
                    }
                    shift.dependency(uri, e)
                })? {
                    changed |= staged.replace_blob(uri, bytes)?;
                }
            }
        }
        if anchored {
            changed |= embedded::relocate(
                &mut staged,
                owner,
                name,
                &raw::worksheet::encoding::utf8(self.opc().get_part(owner)?.blob())?,
                drawing.as_ref(),
                &|anchor| shift.move_attachment(anchor),
                &|bytes| shift.sibling_anchor(bytes, name),
            )
            .map_err(|e| shift.dependency(owner, e))?;
        }
        let workbook = xml::rewrite(main.blob(), shift, None, name, sheet, true)
            .map_err(|e| shift.dependency(main.partname(), e))?;
        if changed || workbook.is_some() {
            if !insert && order.is_none() {
                staged.request_string_census();
            }
            staged.replace_blob(
                main.partname(),
                raw::recalc::invalidate(workbook.as_deref().unwrap_or(main.blob()))?,
            )?;
            crate::workbook::edit::drop_chain(book, &mut staged)?;
        } else if invalidated {
            staged.reset();
        }
        Ok(crate::opc::Commit::new(staged.commit()?))
    }
}
