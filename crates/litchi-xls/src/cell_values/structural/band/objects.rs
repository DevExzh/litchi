//! Form controls and linked pictures keep their cell links in the drawing's
//! Obj record ([MS-XLS] 2.5.200). They follow the cells like a formula.
use super::*;

/// The token ranges of the cell links in one Obj payload. Macro names have
/// no worksheet cell.
pub(super) fn links(p: &[u8]) -> Result<Vec<std::ops::Range<usize>>> {
    let truncated = || refused("shift cannot read the links of a drawing object");
    let mut ranges = Vec::new();
    let mut at = 0;
    while at + 4 <= p.len() {
        let kind = binary::read_u16_le_at(p, at)?;
        let size = usize::from(binary::read_u16_le_at(p, at + 2)?);
        let data = at + 4;
        let formula = match kind {
            0 => break,
            0x0e | 0x14 => Some((data, size)),
            // Picture and list formulas have their own length. The size of
            // a list subrecord is not reliable, and the list comes last.
            0x09 | 0x13 if size > 0 => {
                Some((data + 2, usize::from(binary::read_u16_le_at(p, data)?)))
            },
            _ => None,
        };
        if let Some((start, size)) = formula.filter(|(_, size)| *size > 0) {
            let len = usize::from(binary::read_u16_le_at(p, start)?);
            let tokens = start + 6..start + 6 + len;
            if 6 + len > size || tokens.end > p.len() {
                return Err(truncated());
            }
            // PtgTbl holds an embedded object's identifier.
            if p.get(tokens.start).is_some_and(|token| *token != 2) && len > 0 {
                ranges.push(tokens);
            }
        }
        if kind == 0x13 {
            break;
        }
        at = data + size;
    }
    Ok(ranges)
}

#[test]
fn finds_the_links_of_a_check_box_and_a_list() {
    let link = [5, 0, 0, 0, 0, 0, 0x24, 1, 0, 1, 0, 0];
    let mut object = vec![0x15, 0, 2, 0, 11, 0, 0x14, 0, 12, 0];
    object.extend(link);
    object.extend([0x13, 0, 0xee, 0x1f, 12, 0]);
    object.extend(link);
    object.extend([3, 0]);
    assert_eq!(links(&object).unwrap(), [16..21, 34..39]);
    object.truncate(36);
    assert!(links(&object).is_err());
}
