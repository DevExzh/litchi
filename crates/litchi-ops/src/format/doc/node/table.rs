//! Resolve the owning table and project DOC table, row and cell properties.

use super::super::parts::width_value;
use super::{Color, Cow, Length, Node, Position, Result, Value};

impl Node<'_> {
    pub(crate) fn replay_table(&self) -> Option<&litchi_doc::Table> {
        match self.item() {
            super::Item::Table(table) if self.doc.parsed().sections().len() == 1 => Some(table),
            _ => None,
        }
    }

    /// Check the markers of an omitted table, including its nested cells,
    /// without loading picture payloads or decoding any OfficeArt records.
    pub(crate) fn table_has_picture(&self) -> bool {
        let super::Item::Table(table) = self.item() else {
            return false;
        };
        self.doc
            .parsed()
            .data_stream()
            .is_some_and(|data| !data.is_empty())
            && table.iter_rows().any(|row| {
                row.cells().is_ok_and(|cells| {
                    cells
                        .iter()
                        .flat_map(|cell| cell.paragraphs_including_nested())
                        .any(|p| p.iter_runs().any(litchi_doc::Run::has_image))
                })
            })
    }

    pub(crate) fn replay_widths(table: &litchi_doc::Table) -> Option<String> {
        grid(table, true)
    }

    pub(in super::super) fn row_owner(&self) -> Result<Option<litchi_doc::Table>> {
        let [_, table, _] = self.steps.positions[..self.steps.len()] else {
            return Ok(None);
        };
        Ok(self
            .doc
            .reader()?
            .body_blocks()?
            .table(Position::new(table))?)
    }

    /// Recover the owning table and coordinates without cloning its rows.
    pub(in super::super) fn cell_owner(&self) -> Result<Option<(litchi_doc::Table, usize, u8)>> {
        let [_, table, row, cell] = self.steps.positions[..self.steps.len()] else {
            return Ok(None);
        };
        let Some(table) = self
            .doc
            .reader()?
            .body_blocks()?
            .table(Position::new(table))?
        else {
            return Ok(None);
        };
        Ok(u8::try_from(cell).ok().map(|col| (table, row, col)))
    }
}

/// Report a row property at table scope only when every row supplies it.
fn uniform<T: PartialEq>(
    table: &litchi_doc::Table,
    field: impl Fn(&litchi_doc::parts::tap::TableProperties) -> Option<T>,
) -> Option<T> {
    let mut rows = table.iter_rows();
    let first = field(rows.next()?.properties()?)?;
    rows.all(|row| row.properties().and_then(&field).as_ref() == Some(&first))
        .then_some(first)
}

// DOC has no separate grid. Only report a width list when it describes
// every row, including any direct cell preferences.
fn grid(table: &litchi_doc::Table, replay: bool) -> Option<String> {
    use litchi_doc::parts::tap::WidthType;
    use std::fmt::Write;
    let cols = table.column_count().ok()?;
    if !(1..=63).contains(&cols) {
        return None;
    }
    let mut widths = [0; 63];
    for (r, row) in table.iter_rows().enumerate() {
        let p = row.properties()?;
        if row.cell_count().ok()? != cols
            || p.cell_boundaries.len() != cols + 1
            || p.cell_properties.len() != cols
        {
            return None;
        }
        // With spacing Word redistributes the same span. A percentage can
        // also resize the span itself. Replay the preferred widths in both
        // cases, but keep get strict about inconsistent physical grids.
        let relative = replay
            && p.preferred_width
                .is_some_and(|w| w.width_type == WidthType::Percentage);
        let spaced = replay && p.cell_spacing.is_some_and(|s| s.width != 0);
        let mut total = 0;
        for (i, edges) in p.cell_boundaries.windows(2).enumerate() {
            let actual = i32::from(edges[1]) - i32::from(edges[0]);
            let w = match p.cell_properties[i].preferred_width {
                Some(w) if w.width_type == WidthType::Twips => i32::from(w.value),
                Some(_) => return None,
                None => actual,
            };
            if (!spaced && !relative && w != actual) || (r != 0 && w != widths[i]) {
                return None;
            }
            widths[i] = w;
            total += w;
        }
        if relative {
            let indent = p
                .preferred_indent
                .filter(|w| w.width_type == WidthType::Twips)
                .map_or(0, |w| i32::from(w.value));
            if total > 31680 || total + indent > 31680 {
                return None;
            }
        } else if total != i32::from(p.cell_boundaries[cols]) - i32::from(p.cell_boundaries[0]) {
            return None;
        }
    }
    let mut grid = String::new();
    for &width in &widths[..cols] {
        if !(1..=31680).contains(&width) {
            return None;
        }
        if !grid.is_empty() {
            grid.push(',');
        }
        write!(grid, "{width}dxa").ok()?;
    }
    Some(grid)
}

pub(super) fn table_value(table: &litchi_doc::Table, index: usize) -> Option<Value<'_>> {
    match index {
        3 => Some(Value::Token(
            match uniform(table, |p| Some(p.justification))? {
                litchi_doc::parts::tap::TableJustification::Left => "left",
                litchi_doc::parts::tap::TableJustification::Center => "center",
                litchi_doc::parts::tap::TableJustification::Right => "right",
            },
        )),
        4 => uniform(table, |p| p.preferred_indent).map(width_value),
        17 => Some(Value::Token(if uniform(table, |p| Some(p.auto_fit))? {
            "autofit"
        } else {
            "fixed"
        })),
        5 => Some(Value::Text(Cow::Owned(grid(table, false)?))),
        6 => Some(Value::Int(i64::from(uniform(table, |p| {
            Some(p.cell_spacing?.width)
        })?))),
        2 => {
            let p = table.properties()?;
            p.preferred_width.map(width_value).or_else(|| {
                let width =
                    i32::from(*p.cell_boundaries.last()?) - i32::from(*p.cell_boundaries.first()?);
                (width >= 0).then(|| Value::Text(Cow::Owned(format!("{width}dxa"))))
            })
        },
        0 => table
            .row_count()
            .ok()
            .and_then(|count| i64::try_from(count).ok())
            .map(Value::Int),
        1 => table
            .column_count()
            .ok()
            .and_then(|count| i64::try_from(count).ok())
            .map(Value::Int),
        _ => None,
    }
}

pub(super) fn column_width(table: &litchi_doc::Table, c: usize) -> Option<Value<'_>> {
    let width = uniform(table, |p| {
        if let Some(w) = p.cell_properties.get(c)?.preferred_width {
            return Some(w);
        }
        let edges = p.cell_boundaries.get(c..=c + 1)?;
        Some(litchi_doc::parts::tap::TableWidth {
            width_type: litchi_doc::parts::tap::WidthType::Twips,
            value: edges[1].checked_sub(edges[0])?,
        })
    })?;
    Some(width_value(width))
}

pub(super) fn row_value(row: &litchi_doc::Row, index: usize) -> Option<Value<'_>> {
    match index {
        0 => Some(Value::Bool(row.is_header())),
        1 => Some(Value::Length(Length::from_twips(
            i32::from(row.height()?).abs(),
        ))),
        3 => Some(Value::Bool(!row.properties()?.allow_row_break)),
        4 => Some(Value::Token(if row.height()? < 0 {
            "exact"
        } else {
            "atLeast"
        })),
        _ => None,
    }
}

pub(super) fn cell_value(
    cell: &litchi_doc::Cell,
    grid_width: Option<i32>,
    index: usize,
) -> Option<Value<'_>> {
    match index {
        5 => Some(Value::Token(match cell.vertical_alignment()? {
            litchi_doc::parts::tap::VerticalAlignment::Top => "top",
            litchi_doc::parts::tap::VerticalAlignment::Center => "center",
            litchi_doc::parts::tap::VerticalAlignment::Bottom => "bottom",
        })),
        6 => Some(Value::Int(i64::from(cell.padding_top()?))),
        7 => Some(Value::Int(i64::from(cell.padding_left()?))),
        8 => Some(Value::Int(i64::from(cell.padding_bottom()?))),
        9 => Some(Value::Int(i64::from(cell.padding_right()?))),
        10 => cell.no_wrap().map(Value::Bool),
        12 => cell.fit_text().map(Value::Bool),
        13 => {
            use litchi_doc::parts::tap::TextDirection as Flow;
            Some(Value::Token(match cell.properties()?.text_direction {
                Flow::LrTb => "lrTb",
                Flow::TbRl => "tbRl",
                Flow::BtLr => "btLr",
                _ => return None,
            }))
        },
        2 => cell
            .properties()
            .and_then(|p| p.preferred_width)
            .map(width_value)
            .or_else(|| grid_width.map(|w| Value::Text(Cow::Owned(format!("{w}dxa"))))),
        3 => {
            use litchi_doc::parts::tap::VerticalMergeStatus as M;
            match cell.vertical_merge_status()? {
                M::None => None,
                M::First => Some(Value::Token("restart")),
                M::Merged => Some(Value::Token("continue")),
            }
        },
        4 => {
            use litchi_doc::parts::tap::CellMergeStatus as M;
            match cell.properties()?.merge_status {
                M::None => None,
                M::First => Some(Value::Token("restart")),
                M::Merged => Some(Value::Token("continue")),
            }
        },
        1 => cell
            .background_color()
            .map(|(red, green, blue)| Value::Color(Color::rgb(red, green, blue))),
        _ => None,
    }
}
