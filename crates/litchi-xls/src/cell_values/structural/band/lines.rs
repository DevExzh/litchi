//! Whole lines that need a workbook image to undo use the same formula,
//! hyperlink and rule edits as a rectangular shift, plus axis layout.
use super::*;

impl Band {
    pub(crate) fn lines(start: u16, count: u16, direction: CellShift) -> Result<Self> {
        let invalid = || {
            Error::refused(
                RefusalKind::InvalidValue,
                "shift lines",
                "expected a nonempty span inside the XLS grid",
            )
        };
        let end = start
            .checked_add(count.checked_sub(1).ok_or_else(invalid)?)
            .ok_or_else(invalid)?;
        let insert = matches!(direction, CellShift::Down | CellShift::Right);
        let shift = match direction {
            CellShift::Down | CellShift::Up => AxisShift::Rows {
                start,
                count,
                insert,
            },
            _ if end < 256 => AxisShift::Columns {
                start: start as u8,
                count: count.try_into().map_err(|_| invalid())?,
                insert,
            },
            _ => return Err(invalid()),
        };
        Ok(axis::Scan::axis(shift))
    }
}

pub(super) fn layout(kind: u16, p: &[u8], shift: AxisShift) -> Result<Option<Vec<u8>>> {
    let mut body;
    match kind {
        COL_INFO if matches!(shift, AxisShift::Columns { .. }) => {
            body = p.to_vec();
            if let AxisShift::Columns {
                start,
                count,
                insert: false,
            } = shift
            {
                let first = binary::read_u16_le_at(p, 0)?;
                let last = binary::read_u16_le_at(p, 2)?;
                if first > last || first > 255 || last > 256 {
                    return Err(Error::InvalidData("invalid ColInfo range".into()));
                }
                // Excel keeps both forms of D:IV open at the grid edge when
                // D is deleted. Reversing by insertion would move the start
                // to E, so this case relies on the saved workbook for undo.
                let Some((left, right)) =
                    shift_stored_extents((first, last + 1), start.into(), count.into(), false)
                else {
                    return Ok(Some(Vec::new()));
                };
                write_formula_u16(&mut body, 0, left)?;
                if last < 255 {
                    write_formula_u16(&mut body, 2, right - 1)?;
                }
            } else {
                patch_col_info(&mut body, shift)?;
            }
        },
        HORIZONTAL_PAGE_BREAKS | VERTICAL_PAGE_BREAKS => {
            body = p.to_vec();
            patch_page_breaks(&mut body, shift, kind == HORIZONTAL_PAGE_BREAKS)?;
        },
        0x0041 | 0x0090 => {
            return Err(refused(
                "remove the worksheet panes or sorting in Excel before shifting lines",
            ));
        },
        _ => return Ok(None),
    }
    Ok(Some(crate::sheet_features::record(kind, &body)?))
}

#[test]
fn deleting_the_start_of_an_open_column_style_keeps_the_style_to_the_edge() {
    let shift = AxisShift::Columns {
        start: 3,
        count: 1,
        insert: false,
    };
    for end in [255u16, 256] {
        let mut span = [3, 0, 0, 0, 0, 17, 15, 0, 2, 0, 0, 0];
        span[2..4].copy_from_slice(&end.to_le_bytes());
        let record = layout(COL_INFO, &span, shift).unwrap().unwrap();
        assert_eq!(record[4..], span);
    }
}
