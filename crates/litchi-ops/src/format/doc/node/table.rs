//! Resolve the owning table and project DOC table, row and cell properties.

use super::super::parts::width_value;
use super::{Color, Cow, Length, Node, Position, Result, Value};

impl Node<'_> {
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
