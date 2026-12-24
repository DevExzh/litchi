use super::{
    Budget, CellCoordinate, DecodeError, DecodeOptions, FormulaNode, FormulaVisitor,
    FormulaWriteAxisReference, FormulaWriteCellReference, FormulaWriteContext,
    FormulaWriteOwnerUid, FormulaWriteRange, InvalidReason, LocalPrecedent, NodeFields,
    ReadResolution, WriteTarget, decode_axis, decode_range_pair, field_bit, malformed, next_field,
    require, required, resolve, set_once, validate_colon_shape, validate_cross_extra,
    validate_sticky, validate_whole_axis_shape,
};

pub(super) fn classify_resolved_node<V: FormulaVisitor + ?Sized>(
    kind: u32,
    fields: &NodeFields<'_>,
    resolution: &ReadResolution<'_>,
    budget: &mut Budget,
    depth: u32,
    visitor: &mut V,
    emit: bool,
) -> Result<Option<FormulaNode>, DecodeError> {
    if kind == 17 {
        let legacy = field_bit(1) | field_bit(4);
        let writer = legacy | field_bit(42) | field_bit(43);
        if !matches!(fields.present, value if value == legacy || value == writer) {
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        return Ok(None);
    }
    if kind == 36 {
        let allowed = field_bit(1)
            | field_bit(26)
            | field_bit(27)
            | if fields.cross_extra.is_some() {
                field_bit(28)
            } else {
                0
            };
        if fields.present != allowed {
            return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
        }
        let target = read_target(fields.cross_extra, resolution, budget)?;
        let row = decode_axis(required(fields.row)?, false, budget, depth)?;
        let column = decode_axis(required(fields.column)?, true, budget, depth)?;
        let coordinate = CellCoordinate {
            row: resolve(resolution.context.host_row, row.0, row.1)?,
            column: resolve(resolution.context.host_column, column.0, column.1)?,
        };
        validate_target_coordinate(coordinate, target)?;
        let precedent = LocalPrecedent {
            owner: target.internal_owner,
            coordinate,
            uid: target.uid,
        };
        if emit {
            visitor.visit_precedent(precedent)?;
        } else {
            budget.precedent()?;
        }
        return Ok(Some(FormulaNode::ResolvedCellReference {
            owner: target.internal_owner,
            coordinate,
        }));
    }
    if kind != 67 {
        return Ok(None);
    }
    let allowed = field_bit(1)
        | field_bit(33)
        | field_bit(40)
        | if fields.cross_extra.is_some() {
            field_bit(28)
        } else {
            0
        };
    if fields.present != allowed {
        return Err(DecodeError::invalid(InvalidReason::UnexpectedField));
    }
    let target = read_target(fields.cross_extra, resolution, budget)?;
    let decoded = decode_resolved_colon(
        required(fields.sticky)?,
        required(fields.colon)?,
        resolution.context,
        target,
        budget,
    )?;
    let range = FormulaWriteRange {
        internal_owner: target.internal_owner,
        top: decoded.top,
        left: decoded.left,
        bottom: decoded.bottom,
        right: decoded.right,
    };
    let cells = usize::try_from(decoded.bottom - decoded.top + 1)
        .ok()
        .and_then(|rows| {
            usize::try_from(decoded.right - decoded.left + 1)
                .ok()
                .and_then(|columns| rows.checked_mul(columns))
        })
        .ok_or_else(malformed)?;
    budget.work(cells.checked_add(1).ok_or_else(malformed)?)?;
    if emit {
        visitor.visit_range(range)?;
        for row in decoded.top..=decoded.bottom {
            for column in decoded.left..=decoded.right {
                visitor.visit_precedent(LocalPrecedent {
                    owner: target.internal_owner,
                    coordinate: CellCoordinate { row, column },
                    uid: target.uid,
                })?;
            }
        }
    } else {
        budget.range()?;
        for _ in 0..cells {
            budget.precedent()?;
        }
    }
    Ok(Some(FormulaNode::ResolvedRange {
        owner: target.internal_owner,
        top: decoded.top,
        left: decoded.left,
        bottom: decoded.bottom,
        right: decoded.right,
        whole_rows: decoded.whole_rows,
        whole_columns: decoded.whole_columns,
    }))
}

fn read_target(
    cross: Option<&[u8]>,
    resolution: &ReadResolution<'_>,
    budget: &mut Budget,
) -> Result<WriteTarget, DecodeError> {
    let Some(cross) = cross else {
        return Ok(WriteTarget {
            internal_owner: resolution.context.internal_owner,
            uid: None,
            rows: resolution.context.rows,
            columns: resolution.context.columns,
        });
    };
    let uid = decode_cross_uid(cross, budget, budget.options)?;
    let mut left = 0usize;
    let mut right = resolution.registry.owners.len();
    let position = loop {
        if left >= right {
            return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
        }
        let middle = left + (right - left) / 2;
        budget.work(1)?;
        match resolution.registry.owners[middle].uid.cmp(&uid) {
            core::cmp::Ordering::Less => left = middle + 1,
            core::cmp::Ordering::Greater => right = middle,
            core::cmp::Ordering::Equal => break middle,
        }
    };
    let owner = resolution.registry.owners[position];
    if owner.internal_owner == resolution.context.internal_owner {
        return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
    }
    Ok(WriteTarget {
        internal_owner: owner.internal_owner,
        uid: Some(uid),
        rows: owner.rows,
        columns: owner.columns,
    })
}

pub(super) fn decode_cross_uid(
    source: &[u8],
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<FormulaWriteOwnerUid, DecodeError> {
    budget.message(source, 4)?;
    let mut remaining = source;
    let mut table = None;
    while let Some(field) = next_field(&mut remaining, budget, 4)? {
        match field.number {
            1 => set_once(&mut table, field.bytes()?)?,
            _ if options.allow_opaque_unknown_fields => continue,
            _ => return Err(malformed()),
        }
    }
    let uuid = table.ok_or_else(|| DecodeError::invalid(InvalidReason::MissingRequired))?;
    let mut words = [None; 4];
    let mut uuid_remaining = uuid;
    while let Some(field) = next_field(&mut uuid_remaining, budget, 5)? {
        if !(2..=5).contains(&field.number) {
            if options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        set_once(&mut words[field.number as usize - 2], field.varint_u32()?)?;
    }
    let words = [
        required(words[0])?,
        required(words[1])?,
        required(words[2])?,
        required(words[3])?,
    ];
    let uid = FormulaWriteOwnerUid::from_halves(
        u64::from(words[0]) | (u64::from(words[1]) << 32),
        u64::from(words[2]) | (u64::from(words[3]) << 32),
    );
    validate_cross_extra(Some(source), Some(uid), budget, options)?;
    Ok(uid)
}

fn validate_target_coordinate(
    value: CellCoordinate,
    target: WriteTarget,
) -> Result<(), DecodeError> {
    if value.row >= target.rows || value.column >= target.columns {
        Err(DecodeError::invalid(InvalidReason::InvalidCoordinate))
    } else {
        Ok(())
    }
}

pub(super) fn decode_resolved_colon(
    sticky: &[u8],
    colon: &[u8],
    context: FormulaWriteContext,
    target: WriteTarget,
    budget: &mut Budget,
) -> Result<DecodedColon, DecodeError> {
    let bits = decode_sticky_bits(sticky, budget, budget.options)?;
    let mut pairs = [None; 4];
    let mut preserve = None;
    let mut remaining = colon;
    budget.message(colon, 4)?;
    while let Some(field) = next_field(&mut remaining, budget, 4)? {
        match field.number {
            1..=4 => {
                let bytes = field.bytes()?;
                budget.message(bytes, 5)?;
                set_once(
                    &mut pairs[field.number as usize - 1],
                    decode_range_pair(bytes, field.number <= 2, budget)?,
                )?;
            },
            5 => set_once(&mut preserve, field.boolean()?)?,
            _ if budget.options.allow_opaque_unknown_fields => continue,
            _ => return Err(malformed()),
        }
    }
    // `preserve_rectangular` is an optional proto2 bool whose native default
    // is true.  Buffa therefore presents an omitted field and an explicit
    // `true` identically; reject only an explicit false rather than requiring
    // a noncanonical physical field that native archives commonly omit.
    if preserve == Some(false) {
        return Err(malformed());
    }
    let column_sentinel = pairs[2] == Some((i64::from(i16::MAX as u32), None));
    let row_sentinel = pairs[3] == Some((i64::from(i32::MAX as u32), None));
    if !column_sentinel && !row_sentinel {
        let (left, right) = resolved_axis_bounds(
            pairs[0],
            pairs[2],
            bits[1],
            bits[3],
            context.host_column,
            target.columns,
        )?;
        let (top, bottom) = resolved_axis_bounds(
            pairs[1],
            pairs[3],
            bits[0],
            bits[2],
            context.host_row,
            target.rows,
        )?;
        let start = FormulaWriteCellReference::new(top, left, bits[0], bits[1]);
        let end = FormulaWriteCellReference::new(bottom, right, bits[2], bits[3]);
        validate_colon_shape(
            Some(sticky),
            colon,
            start,
            end,
            context,
            budget,
            budget.options,
        )?;
        return Ok(DecodedColon {
            top,
            left,
            bottom,
            right,
            sticky: bits,
            whole_rows: false,
            whole_columns: false,
        });
    }
    if column_sentinel && row_sentinel {
        return Err(malformed());
    }
    if column_sentinel {
        let (top, bottom) = resolved_axis_bounds(
            pairs[1],
            pairs[3],
            bits[0],
            bits[2],
            context.host_row,
            target.rows,
        )?;
        let start = FormulaWriteAxisReference::new(top, bits[0]);
        let end = FormulaWriteAxisReference::new(bottom, bits[2]);
        validate_whole_axis_shape(
            Some(sticky),
            colon,
            start,
            end,
            true,
            context,
            budget,
            budget.options,
        )?;
        return Ok(DecodedColon {
            top,
            left: 0,
            bottom,
            right: target.columns - 1,
            sticky: bits,
            whole_rows: true,
            whole_columns: false,
        });
    }
    let (left, right) = resolved_axis_bounds(
        pairs[0],
        pairs[2],
        bits[1],
        bits[3],
        context.host_column,
        target.columns,
    )?;
    let start = FormulaWriteAxisReference::new(left, bits[1]);
    let end = FormulaWriteAxisReference::new(right, bits[3]);
    validate_whole_axis_shape(
        Some(sticky),
        colon,
        start,
        end,
        false,
        context,
        budget,
        budget.options,
    )?;
    Ok(DecodedColon {
        top: 0,
        left,
        bottom: target.rows - 1,
        right,
        sticky: bits,
        whole_rows: false,
        whole_columns: true,
    })
}

pub(super) struct DecodedColon {
    pub(super) top: u32,
    pub(super) left: u32,
    pub(super) bottom: u32,
    pub(super) right: u32,
    pub(super) sticky: [bool; 4],
    pub(super) whole_rows: bool,
    pub(super) whole_columns: bool,
}

fn resolved_axis_bounds(
    relative: Option<(i64, Option<i64>)>,
    absolute: Option<(i64, Option<i64>)>,
    start_absolute: bool,
    end_absolute: bool,
    host: u32,
    maximum: u32,
) -> Result<(u32, u32), DecodeError> {
    let resolve_relative = |value: i64| {
        u32::try_from(i64::from(host).checked_add(value).ok_or_else(malformed)?)
            .map_err(|_error| DecodeError::invalid(InvalidReason::InvalidCoordinate))
    };
    let absolute_value = |value: i64| {
        u32::try_from(value)
            .map_err(|_error| DecodeError::invalid(InvalidReason::InvalidCoordinate))
    };
    let (start, end) = match (start_absolute, end_absolute) {
        (false, false) => {
            let (begin, end) = required(relative)?;
            require(absolute.is_none())?;
            (
                resolve_relative(begin)?,
                resolve_relative(end.unwrap_or(begin))?,
            )
        },
        (true, true) => {
            let (begin, end) = required(absolute)?;
            require(relative.is_none())?;
            (
                absolute_value(begin)?,
                absolute_value(end.unwrap_or(begin))?,
            )
        },
        (false, true) => {
            let (relative, relative_end) = required(relative)?;
            let (absolute, absolute_end) = required(absolute)?;
            require(relative_end.is_none() && absolute_end.is_none())?;
            (resolve_relative(relative)?, absolute_value(absolute)?)
        },
        (true, false) => {
            let (relative, relative_end) = required(relative)?;
            let (absolute, absolute_end) = required(absolute)?;
            require(relative_end.is_none() && absolute_end.is_none())?;
            (absolute_value(absolute)?, resolve_relative(relative)?)
        },
    };
    if start > end || end >= maximum {
        return Err(DecodeError::invalid(InvalidReason::InvalidCoordinate));
    }
    Ok((start, end))
}

fn decode_sticky_bits(
    source: &[u8],
    budget: &mut Budget,
    options: DecodeOptions,
) -> Result<[bool; 4], DecodeError> {
    budget.message(source, 4)?;
    let mut values = [None; 4];
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 4)? {
        if !(1..=4).contains(&field.number) {
            if budget.options.allow_opaque_unknown_fields {
                continue;
            }
            return Err(malformed());
        }
        set_once(&mut values[field.number as usize - 1], field.boolean()?)?;
    }
    let values = [
        required(values[0])?,
        required(values[1])?,
        required(values[2])?,
        required(values[3])?,
    ];
    validate_sticky(source, values, budget, options)?;
    Ok(values)
}
