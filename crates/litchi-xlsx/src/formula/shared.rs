use std::collections::{HashMap, HashSet};

use crate::Result;
use crate::error::invalid;
pub(crate) use crate::raw::formula::translate as translate_formula;
use litchi_core::sheet::CellValue;

const MAX_ROW: u32 = 1_048_576;
const MAX_COLUMN: u32 = 16_384;

#[derive(Debug, Clone)]
pub struct Member {
    pub row: u32,
    pub column: u32,
    pub index: u32,
    pub reference: Option<String>,
    pub formula: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct CellRange {
    first_row: u32,
    first_column: u32,
    last_row: u32,
    last_column: u32,
}

impl CellRange {
    fn parse(value: &str) -> Result<Self> {
        let (first, last) = value.split_once(':').unwrap_or((value, value));
        if last.contains(':') {
            return Err(invalid(format!("invalid shared formula range '{value}'")));
        }
        let (first_row, first_column) = parse_cell_position(first)
            .ok_or_else(|| invalid(format!("invalid shared formula range '{value}'")))?;
        let (last_row, last_column) = parse_cell_position(last)
            .ok_or_else(|| invalid(format!("invalid shared formula range '{value}'")))?;
        if first_row > last_row || first_column > last_column {
            return Err(invalid(format!("reversed shared formula range '{value}'")));
        }
        Ok(Self {
            first_row,
            first_column,
            last_row,
            last_column,
        })
    }

    fn contains(self, row: u32, column: u32) -> bool {
        (self.first_row..=self.last_row).contains(&row)
            && (self.first_column..=self.last_column).contains(&column)
    }
}

#[derive(Debug)]
struct Master {
    row: u32,
    column: u32,
    range: CellRange,
    formula: String,
}

pub fn resolve(
    cells: &mut HashMap<u32, HashMap<u32, CellValue>>,
    shared_cells: &[Member],
) -> Result<()> {
    if shared_cells.is_empty() {
        return Ok(());
    }

    let mut occupied = HashSet::with_capacity(shared_cells.len());
    for cell in shared_cells {
        if !occupied.insert((cell.row, cell.column)) {
            return Err(invalid(format!(
                "duplicate or ambiguous shared formula membership at row {}, column {}",
                cell.row, cell.column
            )));
        }
    }

    let mut masters = HashMap::<u32, Master>::new();
    for cell in shared_cells {
        if cell.reference.is_none() && cell.formula.is_empty() {
            continue;
        }
        let reference = cell.reference.as_deref().ok_or_else(|| {
            invalid(format!(
                "shared formula master at row {}, column {} is missing ref",
                cell.row, cell.column
            ))
        })?;
        if cell.formula.is_empty() {
            return Err(invalid(format!(
                "shared formula master at row {}, column {} has no formula",
                cell.row, cell.column
            )));
        }
        let range = CellRange::parse(reference)?;
        if !range.contains(cell.row, cell.column) {
            return Err(invalid(format!(
                "shared formula master at row {}, column {} lies outside ref '{reference}'",
                cell.row, cell.column
            )));
        }
        let master = Master {
            row: cell.row,
            column: cell.column,
            range,
            formula: cell.formula.clone(),
        };
        if masters.insert(cell.index, master).is_some() {
            return Err(invalid(format!(
                "duplicate shared formula master for si={}",
                cell.index
            )));
        }
    }

    for cell in shared_cells {
        if masters
            .get(&cell.index)
            .is_none_or(|master| (master.row, master.column) > (cell.row, cell.column))
        {
            return Err(invalid(format!(
                "shared formula at row {}, column {} has no master for si={}",
                cell.row, cell.column, cell.index
            )));
        }
    }

    for cell in shared_cells {
        let master = &masters[&cell.index];
        if !master.range.contains(cell.row, cell.column) {
            return Err(invalid(format!(
                "shared formula at row {}, column {} lies outside master range for si={}",
                cell.row, cell.column, cell.index
            )));
        }
        let is_master = (cell.row, cell.column) == (master.row, master.column);
        if !is_master && (!cell.formula.is_empty() || cell.reference.is_some()) {
            return Err(invalid(format!(
                "shared formula follower at row {}, column {} contains master data",
                cell.row, cell.column
            )));
        }
        if is_master {
            continue;
        }
        let value = cells
            .get_mut(&cell.row)
            .and_then(|row| row.get_mut(&cell.column))
            .ok_or_else(|| {
                invalid(format!(
                    "missing materialized shared formula cell at row {}, column {}",
                    cell.row, cell.column
                ))
            })?;
        let CellValue::Formula { formula, .. } = value else {
            return Err(invalid(format!(
                "shared formula metadata points to a non-formula cell at row {}, column {}",
                cell.row, cell.column
            )));
        };
        *formula = crate::raw::formula::expand_shared(
            &master.formula,
            master.row,
            master.column,
            cell.row,
            cell.column,
        );
    }

    Ok(())
}

fn parse_cell_position(value: &str) -> Option<(u32, u32)> {
    let bytes = value.as_bytes();
    let mut index = usize::from(bytes.first() == Some(&b'$'));
    let column_start = index;
    while bytes.get(index).is_some_and(u8::is_ascii_alphabetic) {
        index += 1;
    }
    if index == column_start {
        return None;
    }
    let column = decode_column(&value[column_start..index])?;
    if bytes.get(index) == Some(&b'$') {
        index += 1;
    }
    let row_start = index;
    while bytes.get(index).is_some_and(u8::is_ascii_digit) {
        index += 1;
    }
    if index == row_start || index != bytes.len() {
        return None;
    }
    let row = value[row_start..index].parse::<u32>().ok()?;
    (row != 0 && row <= MAX_ROW && column <= MAX_COLUMN).then_some((row, column))
}

fn decode_column(value: &str) -> Option<u32> {
    let mut column = 0u32;
    for byte in value.bytes() {
        column = column
            .checked_mul(26)?
            .checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1))?;
    }
    (column != 0).then_some(column)
}

#[test]
fn shared_ranges_wrap_each_relative_endpoint() {
    let members = [
        Member {
            row: 8,
            column: 6,
            index: 1,
            reference: Some("F8:G9".into()),
            formula:
                "SUM(XFC1048575:XFD1048576,$A1048576,XFD$1,$XFD$1048576,XFC:XFD,1048575:1048576)"
                    .into(),
        },
        Member {
            row: 9,
            column: 7,
            index: 1,
            reference: None,
            formula: String::new(),
        },
    ];
    let follower = CellValue::Formula {
        formula: String::new(),
        cached_value: None,
        is_array: false,
        array_range: None,
    };
    let mut cells = HashMap::from([(9, HashMap::from([(7, follower)]))]);
    resolve(&mut cells, &members).unwrap();
    let CellValue::Formula { formula, .. } = &cells[&9][&7] else {
        panic!("missing shared formula");
    };
    assert_eq!(
        formula,
        "SUM(XFD1048576:A1,$A1,A$1,$XFD$1048576,XFD:A,1048576:1)"
    );
}
