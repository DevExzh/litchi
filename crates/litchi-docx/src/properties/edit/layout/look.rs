//! Keep the Transitional mask and the six individual style options in sync.
use super::super::{Change, Kind, Refusal, leaf, optional, value};
use crate::properties::TableLook;

fn flags(look: TableLook) -> [Option<bool>; 6] {
    [
        look.first_row,
        look.last_row,
        look.first_column,
        look.last_column,
        look.no_horizontal_band,
        look.no_vertical_band,
    ]
}

pub(super) fn apply(
    request: TableLook,
    slot: &mut Option<TableLook>,
    changes: &mut Vec<Change>,
    strict: bool,
) -> Result<(), Refusal> {
    if request == TableLook::default() {
        return Ok(());
    }
    let old = slot.unwrap_or_default();
    let mut mask = request.value.unwrap_or_else(|| old.mask());
    for (i, flag) in flags(request).into_iter().enumerate() {
        if let Some(on) = flag {
            if request.value.is_some() {
                return Err(Refusal::InvalidPropertyValue);
            }
            let bit = 0x20 << i;
            mask = (mask & !bit) | if on { bit } else { 0 };
        }
    }
    if strict && mask & !0x07e0 != 0 {
        return Err(Refusal::TransitionalValue);
    }
    let bit = |i: usize| mask & (0x20u16 << i) != 0;
    if slot.is_some()
        && mask == old.mask()
        && flags(old)
            .iter()
            .enumerate()
            .all(|(i, flag)| flag.is_none_or(|v| v == bit(i)))
    {
        return Ok(());
    }
    let attr = |name, i| value(name, Kind::OnOff, u8::from(bit(i)).to_string());
    let raw = (!strict).then_some(mask);
    changes.push(Change {
        local: "tblLook",
        plan: Some(leaf([
            optional("val", Kind::Exact, raw.map(|m| format!("{m:04X}"))),
            attr("firstRow", 0),
            attr("lastRow", 1),
            attr("firstColumn", 2),
            attr("lastColumn", 3),
            attr("noHBand", 4),
            attr("noVBand", 5),
        ])),
        holds: None,
    });
    *slot = Some(TableLook {
        value: raw,
        first_row: Some(bit(0)),
        last_row: Some(bit(1)),
        first_column: Some(bit(2)),
        last_column: Some(bit(3)),
        no_horizontal_band: Some(bit(4)),
        no_vertical_band: Some(bit(5)),
    });
    Ok(())
}
