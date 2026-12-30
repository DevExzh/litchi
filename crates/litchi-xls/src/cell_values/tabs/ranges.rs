//! Sheet endpoints of BIFF8 external sheet references.

use super::{EXTERN_SHEET, Error, RefusalKind, Result, binary};

pub(super) fn remap_extern_sheet(
    payload: &[u8],
    internal: &[u16],
    old_to_new: &[Option<usize>],
    insert_index: Option<usize>,
) -> Result<Vec<u8>> {
    if payload.len() < 2 {
        return Err(Error::InvalidRecord {
            record_type: EXTERN_SHEET,
            message: "ExternSheet is truncated".into(),
        });
    }
    let count = usize::from(binary::read_u16_le_at(payload, 0)?);
    if payload.len() != 2 + count * 6 {
        return Err(Error::InvalidRecord {
            record_type: EXTERN_SHEET,
            message: "ExternSheet count does not match its payload".into(),
        });
    }
    let mut output = payload.to_vec();
    for index in 0..count {
        let offset = 2 + index * 6;
        if !internal.contains(&binary::read_u16_le_at(payload, offset)?) {
            continue;
        }
        let first = binary::read_u16_le_at(payload, offset + 2)?;
        let last = binary::read_u16_le_at(payload, offset + 4)?;
        // 0xFFFE addresses the workbook and 0xFFFF a deleted reference.
        if matches!(first, 0xfffe | 0xffff) || matches!(last, 0xfffe | 0xffff) {
            continue;
        }
        let first = usize::from(first);
        let last = usize::from(last);
        if first > last || last >= old_to_new.len() {
            return Err(Error::InvalidRecord {
                record_type: EXTERN_SHEET,
                message: "internal ExternSheet range is invalid".into(),
            });
        }
        if insert_index.is_some_and(|insert| first < insert && insert <= last) {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "edit cells",
                "a worksheet cannot be inserted inside an existing 3-D reference range",
            ));
        }
        let mut minimum = usize::MAX;
        let mut maximum = 0;
        for mapped in &old_to_new[first..=last] {
            let new = mapped.ok_or_else(|| {
                Error::refused(
                    RefusalKind::UnsupportedOperation,
                    "edit cells",
                    "a formula or name still references the removed tab",
                )
            })?;
            minimum = minimum.min(new);
            maximum = maximum.max(new);
        }
        if maximum - minimum != last - first {
            return Err(Error::refused(
                RefusalKind::InvalidValue,
                "edit cells",
                "the tab order would make a 3-D reference range noncontiguous",
            ));
        }
        let to_u16 = |value: usize| {
            u16::try_from(value)
                .map_err(|_error| Error::InvalidData("ExternSheet tab exceeds u16".into()))
        };
        output[offset + 2..offset + 4].copy_from_slice(&to_u16(minimum)?.to_le_bytes());
        output[offset + 4..offset + 6].copy_from_slice(&to_u16(maximum)?.to_le_bytes());
    }
    Ok(output)
}
