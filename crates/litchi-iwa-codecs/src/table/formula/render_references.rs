use super::{
    Budget, DecodeError, FormulaRenderAxis, FormulaRenderCategoryReference, FormulaRenderCfuuid,
    FormulaRenderCrossTableCellReference, FormulaRenderCrossTableExtra,
    FormulaRenderLocalCellReference, FormulaRenderRangeSummary, FormulaRenderStickyBits,
    FormulaRenderUuid, InvalidReason, NodeFields, canonical_render_int32, canonical_render_sint32,
    canonical_render_u32, malformed, next_field, required, set_once, singular, strict_utf8,
    zigzag32,
};
use litchi_iwa_protos::buffa_formula_generated::LitchiIwaFormulaProjection as projection;

pub(super) fn parse_render_node_auxiliary(
    fields: &NodeFields<'_>,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    if let Some(source) = fields.uid {
        parse_render_uid_coordinate(source, budget, depth)?;
    }
    if let Some(source) = fields.tract {
        parse_render_tract_list(source, budget, depth)?;
    }
    if let Some(source) = fields.frozen_sticky {
        let _ = parse_render_sticky(source, budget, depth)?;
    }
    if let Some(source) = fields.category_levels {
        parse_render_category_levels(source, budget, depth)?;
    }
    if let Some(source) = fields.lambda_idents {
        parse_render_lambda_idents(source, budget, depth)?;
    }
    Ok(())
}

fn parse_render_uid_coordinate(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut column = None;
    let mut row = None;
    let mut column_absolute = None;
    let mut row_absolute = None;
    let mut seen = [false; 5];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=4).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        match field.number {
            1 => column = Some(parse_render_uuid(field.bytes()?, budget, depth + 1)?),
            2 => row = Some(parse_render_uuid(field.bytes()?, budget, depth + 1)?),
            3 => column_absolute = Some(field.boolean()?),
            4 => row_absolute = Some(field.boolean()?),
            _ => unreachable!(),
        }
    }
    let _ = required(column)?;
    let _ = required(row)?;
    let _ = required(column_absolute)?;
    let _ = required(row_absolute)?;
    Ok(())
}

fn parse_render_tract_list(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut sticky = None;
    let mut sticky_seen = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => parse_render_uid_tract(field.bytes()?, budget, depth + 1)?,
            2 => {
                if sticky_seen {
                    return Err(DecodeError::invalid(InvalidReason::DuplicateField));
                }
                sticky_seen = true;
                sticky = Some(parse_render_sticky(field.bytes()?, budget, depth + 1)?);
            },
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    let _ = required(sticky)?;
    Ok(())
}

fn parse_render_uid_tract(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut columns = None;
    let mut rows = None;
    let mut seen = [false; 6];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=5).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        match field.number {
            1 => columns = Some(parse_render_uid_list(field.bytes()?, budget, depth + 1)?),
            2 => rows = Some(parse_render_uid_list(field.bytes()?, budget, depth + 1)?),
            3 | 5 => {
                let _ = field.boolean()?;
            },
            4 => {
                let _ = canonical_render_int32(field.varint()?)?;
            },
            _ => unreachable!(),
        }
    }
    let _ = required(columns)?;
    let _ = required(rows)?;
    Ok(())
}

fn parse_render_category_levels(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut column = None;
    let mut row = None;
    let mut seen = [false; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=3).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        match field.number {
            1 => column = Some(field.varint_u32()?),
            2 => row = Some(field.varint_u32()?),
            3 => {
                let _ = field.varint_u32()?;
            },
            _ => unreachable!(),
        }
    }
    let _ = required(column)?;
    let _ = required(row)?;
    Ok(())
}

fn parse_render_lambda_idents(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut first_symbol = None;
    let mut before = None;
    let mut after = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
            },
            2 => set_once(&mut first_symbol, field.varint_u32()?)?,
            3 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
                set_once(&mut before, value)?;
            },
            4 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
                set_once(&mut after, value)?;
            },
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    Ok(())
}

pub(super) fn parse_render_local(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderLocalCellReference, DecodeError> {
    budget.message(source, depth)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=4).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        set_once(&mut values[field.number as usize - 1], field.varint_u32()?)?;
    }
    Ok(FormulaRenderLocalCellReference {
        row_handle: required(values[0])?,
        column_handle: required(values[1])?,
        row_is_sticky: required(values[2])?,
        column_is_sticky: required(values[3])?,
    })
}

pub(super) fn parse_render_cross_cell(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderCrossTableCellReference, DecodeError> {
    budget.message(source, depth)?;
    let mut values = [None; 4];
    let mut table = None;
    let mut seen = [false; 10];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=9).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        match field.number {
            1..=4 => values[field.number as usize - 1] = Some(field.varint_u32()?),
            5 => table = Some(parse_render_cfuuid(field.bytes()?, budget, depth + 1)?),
            6..=9 => {
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
            },
            _ => unreachable!(),
        }
    }
    Ok(FormulaRenderCrossTableCellReference {
        row_handle: required(values[0])?,
        column_handle: required(values[1])?,
        row_is_sticky: required(values[2])?,
        column_is_sticky: required(values[3])?,
        table_id: required(table)?,
    })
}

pub(super) fn parse_render_axis(
    source: &[u8],
    _column: bool,
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderAxis, DecodeError> {
    budget.message(source, depth)?;
    let mut coordinate = None;
    let mut absolute = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut coordinate, zigzag32(field.varint_u32()?))?,
            2 => set_once(&mut absolute, field.boolean()?)?,
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    let coordinate = required(coordinate)?;
    Ok(FormulaRenderAxis {
        coordinate,
        absolute: absolute.unwrap_or(false),
    })
}

pub(super) fn parse_render_cross_extra(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderCrossTableExtra, DecodeError> {
    budget.message(source, depth)?;
    let mut table = None;
    let mut seen = [false; 6];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                singular(&mut seen, 1)?;
                table = Some(parse_render_cfuuid(field.bytes()?, budget, depth + 1)?);
            },
            2..=5 => {
                singular(&mut seen, field.number as usize)?;
                let value = strict_utf8(field.bytes()?)?;
                budget.text(value.len())?;
            },
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    Ok(FormulaRenderCrossTableExtra {
        table_id: required(table)?,
    })
}

fn parse_render_cfuuid(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderCfuuid, DecodeError> {
    budget.message(source, depth)?;
    let mut words = [None; 4];
    let mut has_uuid_bytes = false;
    let mut seen = [false; 6];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => {
                singular(&mut seen, 1)?;
                let _ = field.bytes()?;
                has_uuid_bytes = true;
            },
            2..=5 => {
                singular(&mut seen, field.number as usize)?;
                words[field.number as usize - 2] = Some(field.varint_u32()?);
            },
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    Ok(FormulaRenderCfuuid {
        has_uuid_bytes,
        word0: words[0],
        word1: words[1],
        word2: words[2],
        word3: words[3],
    })
}

pub(super) fn parse_render_sticky(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderStickyBits, DecodeError> {
    budget.message(source, depth)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=4).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        set_once(&mut values[field.number as usize - 1], field.boolean()?)?;
    }
    let bits = [
        required(values[0])?,
        required(values[1])?,
        required(values[2])?,
        required(values[3])?,
    ];
    let view: projection::StickyBitsArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| malformed())?;
    if !view.has_begin_row_absolute()
        || !view.has_begin_column_absolute()
        || !view.has_end_row_absolute()
        || !view.has_end_column_absolute()
        || view.begin_row_absolute != bits[0]
        || view.begin_column_absolute != bits[1]
        || view.end_row_absolute != bits[2]
        || view.end_column_absolute != bits[3]
    {
        return Err(malformed());
    }
    Ok(FormulaRenderStickyBits {
        begin_row_is_absolute: bits[0],
        begin_column_is_absolute: bits[1],
        end_row_is_absolute: bits[2],
        end_column_is_absolute: bits[3],
    })
}

#[derive(Debug, Clone, Copy)]
pub(super) struct RenderColonSummary {
    pub(super) relative_column: FormulaRenderRangeSummary,
    pub(super) relative_row: FormulaRenderRangeSummary,
    pub(super) absolute_column: FormulaRenderRangeSummary,
    pub(super) absolute_row: FormulaRenderRangeSummary,
    pub(super) preserve_rectangular: bool,
}

pub(super) fn parse_render_colon(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<RenderColonSummary, DecodeError> {
    budget.message(source, depth)?;
    let mut summaries = [FormulaRenderRangeSummary {
        count: 0,
        first_begin: None,
        first_end: None,
    }; 4];
    let mut preserve = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1..=4 => {
                let bytes = field.bytes()?;
                let (begin, end) = parse_render_range_pair(
                    bytes,
                    field.number <= 2,
                    budget,
                    depth.checked_add(1).ok_or_else(malformed)?,
                )?;
                let summary = &mut summaries[field.number as usize - 1];
                summary.count = summary.count.checked_add(1).ok_or_else(malformed)?;
                if summary.first_begin.is_none() {
                    summary.first_begin = Some(begin);
                    summary.first_end = end;
                }
            },
            5 => set_once(&mut preserve, field.boolean()?)?,
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
        }
    }
    Ok(RenderColonSummary {
        relative_column: summaries[0],
        relative_row: summaries[1],
        absolute_column: summaries[2],
        absolute_row: summaries[3],
        preserve_rectangular: preserve.unwrap_or(true),
    })
}

fn parse_render_range_pair(
    source: &[u8],
    relative: bool,
    budget: &mut Budget,
    depth: u32,
) -> Result<(i64, Option<i64>), DecodeError> {
    budget.message(source, depth)?;
    let mut begin = None;
    let mut end = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !matches!(field.number, 1 | 2) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        let value = if relative {
            i64::from(canonical_render_int32(field.varint()?)?)
        } else {
            i64::from(canonical_render_u32(field.varint()?)?)
        };
        match field.number {
            1 => set_once(&mut begin, value)?,
            2 => set_once(&mut end, value)?,
            _ => unreachable!(),
        }
    }
    Ok((required(begin)?, end))
}

pub(super) fn parse_render_category(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderCategoryReference, DecodeError> {
    budget.message(source, depth)?;
    let mut category = None;
    let mut seen = [false; 2];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 1 {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, 1)?;
        category = Some(parse_render_category_archive(
            field.bytes()?,
            budget,
            depth + 1,
        )?);
    }
    required(category)
}

fn parse_render_category_archive(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderCategoryReference, DecodeError> {
    budget.message(source, depth)?;
    let mut group_by_uid = None;
    let mut column_uid = None;
    let mut absolute_group_uid = None;
    let mut relative_group_uid = None;
    let mut last_group_uid = None;
    let mut group_uid_count = 0usize;
    let mut seen = [false; 15];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=14).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        if field.number == 5 && budget.options.allow_opaque_unknown_fields {
            continue;
        }
        singular(&mut seen, field.number as usize)?;
        match field.number {
            1 => group_by_uid = Some(parse_render_uuid(field.bytes()?, budget, depth + 1)?),
            2 => column_uid = Some(parse_render_uuid(field.bytes()?, budget, depth + 1)?),
            3 => {
                let _ = field.varint_u32()?;
            },
            4 => {
                let _ = canonical_render_sint32(field.varint()?)?;
            },
            6 => {
                let (count, last) = parse_render_uid_list(field.bytes()?, budget, depth + 1)?;
                group_uid_count = count;
                last_group_uid = last;
            },
            7 => parse_render_preserve_flags(field.bytes()?, budget, depth + 1)?,
            8 => {
                let _ = canonical_render_int32(field.varint()?)?;
            },
            9 => relative_group_uid = Some(parse_render_uuid(field.bytes()?, budget, depth + 1)?),
            10 => absolute_group_uid = Some(parse_render_uuid(field.bytes()?, budget, depth + 1)?),
            11 | 12 | 14 => {
                let _ = field.boolean()?;
            },
            13 => {
                let _ = field.varint_u32()?;
            },
            5 => return Err(DecodeError::invalid(InvalidReason::UnexpectedField)),
            _ => unreachable!(),
        }
    }
    Ok(FormulaRenderCategoryReference {
        group_by_uid: Some(required(group_by_uid)?),
        column_uid: Some(required(column_uid)?),
        absolute_group_uid,
        relative_group_uid,
        last_group_uid,
        group_uid_count,
    })
}

fn parse_render_uid_list(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(usize, Option<FormulaRenderUuid>), DecodeError> {
    budget.message(source, depth)?;
    let mut count = 0usize;
    let mut last = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 1 {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        let uid = parse_render_uuid(field.bytes()?, budget, depth + 1)?;
        count = count.checked_add(1).ok_or_else(malformed)?;
        last = Some(uid);
    }
    Ok((count, last))
}

pub(super) fn parse_render_uuid(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<FormulaRenderUuid, DecodeError> {
    budget.message(source, depth)?;
    let mut lower = None;
    let mut upper = None;
    let mut seen = [false; 3];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=2).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        singular(&mut seen, field.number as usize)?;
        match field.number {
            1 => lower = Some(field.varint()?),
            2 => upper = Some(field.varint()?),
            _ => unreachable!(),
        }
    }
    Ok(FormulaRenderUuid {
        lower: required(lower)?,
        upper: required(upper)?,
    })
}

fn parse_render_preserve_flags(
    source: &[u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    budget.message(source, depth)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if !(1..=4).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        set_once(&mut values[field.number as usize - 1], field.boolean()?)?;
    }
    let _ = required(values[0])?;
    let _ = required(values[1])?;
    Ok(())
}
