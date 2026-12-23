use super::{
    Accounting, P3_SPACE, RgbSpace, SRGB_SPACE, ThemePresetEncodeOptions, ThemePresetError,
    ThemePresetLimit, ThemePresetList,
};

pub(super) fn rgb_space_value(space: RgbSpace) -> u64 {
    match space {
        RgbSpace::Srgb => SRGB_SPACE,
        RgbSpace::DisplayP3 => P3_SPACE,
    }
}

pub(super) fn ensure_minimum_output(
    minimum_bytes: usize,
    accounting: &Accounting,
) -> Result<(), ThemePresetError> {
    let aggregate = accounting
        .output_prefix
        .checked_add(minimum_bytes)
        .ok_or_else(overflow)?;
    if aggregate > accounting.options.max_output_bytes {
        return Err(resource(
            ThemePresetLimit::OutputBytes,
            aggregate,
            accounting.options.max_output_bytes,
        ));
    }
    Ok(())
}

pub(super) fn add_bytes(
    total: &mut usize,
    amount: usize,
    options: ThemePresetEncodeOptions,
) -> Result<(), ThemePresetError> {
    *total = total.checked_add(amount).ok_or_else(overflow)?;
    if *total > options.max_output_bytes {
        return Err(resource(
            ThemePresetLimit::OutputBytes,
            *total,
            options.max_output_bytes,
        ));
    }
    Ok(())
}

pub(super) fn add_checked(total: &mut usize, amount: usize) -> Result<(), ThemePresetError> {
    *total = total.checked_add(amount).ok_or_else(overflow)?;
    Ok(())
}

pub(super) fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn varint_field_len(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

pub(super) fn fixed32_field_len(number: u32) -> usize {
    varint_len((u64::from(number) << 3) | 5) + 4
}

pub(super) fn length_field_len(number: u32, payload_len: usize) -> usize {
    varint_len((u64::from(number) << 3) | 2) + varint_len(payload_len as u64) + payload_len
}

pub(super) fn read_varint(source: &[u8], start: usize) -> Result<(u64, usize), ThemePresetError> {
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *source
            .get(start + index)
            .ok_or(ThemePresetError::InvalidFormat("truncated preset varint"))?;
        if index > 0 && byte == 0 {
            return Err(ThemePresetError::InvalidFormat(
                "non-canonical preset varint",
            ));
        }
        if index == 9 && byte > 1 {
            return Err(ThemePresetError::InvalidFormat("preset varint is too long"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            return Ok((value, start + index + 1));
        }
    }
    Err(ThemePresetError::InvalidFormat("preset varint is too long"))
}

pub(super) fn overflow() -> ThemePresetError {
    ThemePresetError::Resource {
        limit: ThemePresetLimit::OutputBytes,
        observed: usize::MAX,
        maximum: usize::MAX,
    }
}

pub(super) fn resource(
    limit: ThemePresetLimit,
    observed: usize,
    maximum: usize,
) -> ThemePresetError {
    ThemePresetError::Resource {
        limit,
        observed,
        maximum,
    }
}

pub(super) fn list_from_slot(slot: usize) -> Option<ThemePresetList> {
    Some(match slot {
        0 => ThemePresetList::DrawingLineStyle,
        1 => ThemePresetList::DrawingShapeStyle,
        2 => ThemePresetList::DrawingTextboxStyle,
        3 => ThemePresetList::DrawingImageStyle,
        4 => ThemePresetList::DrawingMovieStyle,
        5 => ThemePresetList::DrawingLine,
        6 => ThemePresetList::TextListStyle,
        7 => ThemePresetList::TextTextStyle,
        8 => ThemePresetList::TextImportedTextStyle,
        9 => ThemePresetList::TextTocEntryStyle,
        10 => ThemePresetList::TextTocSettings,
        11 => ThemePresetList::TextCharacterStyle,
        12 => ThemePresetList::TextParagraphStyle,
        13 => ThemePresetList::TextDropcapStyle,
        14 => ThemePresetList::ChartStyle,
        15 => ThemePresetList::TableStyle,
        16 => ThemePresetList::TableCellStroke,
        17 => ThemePresetList::ApplicationCaptionStyle,
        18 => ThemePresetList::ApplicationSvgImportStyle,
        _ => return None,
    })
}
