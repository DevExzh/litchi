use super::{
    CHART_DEPTH, GRID_DEPTH, GRID_ROW_FIELD, GRID_VALUE_FIELD, MODERN_CHART_EXTENSION_FIELD,
    MODERN_GRID_FIELD, ROOT_DEPTH, ROW_DEPTH, RewriteError, RewriteLimit, VALUE_DEPTH, add_len,
    length_field_len, next_raw_field, same_float,
};

#[derive(Debug, Clone, Copy, Default)]
pub(super) struct Plan {
    pub(super) output_len: usize,
    pub(super) changed: bool,
    pub(super) added_fields: usize,
    pub(super) removed_fields: usize,
    chart_len: usize,
    pub(super) grid_len: usize,
    row_bytes: usize,
    value_bytes: usize,
    pub(super) max_depth: u32,
}

#[derive(Debug, Default)]
pub(super) struct Account {
    pub(super) fields: usize,
    pub(super) work: usize,
    pub(super) max_fields: usize,
    max_work: usize,
}

impl Account {
    pub(super) fn new(max_fields: usize, max_work: usize) -> Self {
        Self {
            fields: 0,
            work: 0,
            max_fields,
            max_work,
        }
    }

    pub(super) fn message(&mut self, bytes: usize) -> Result<(), RewriteError> {
        self.charge_work(bytes)
    }

    pub(super) fn output(&mut self, bytes: usize) -> Result<(), RewriteError> {
        self.charge_work(bytes)
    }

    fn charge_work(&mut self, bytes: usize) -> Result<(), RewriteError> {
        let observed =
            self.work
                .checked_add(bytes)
                .ok_or(RewriteError::Limit(RewriteLimit::Work {
                    observed: usize::MAX,
                    maximum: self.max_work,
                }))?;
        if observed > self.max_work {
            return Err(RewriteError::Limit(RewriteLimit::Work {
                observed,
                maximum: self.max_work,
            }));
        }
        self.work = observed;
        Ok(())
    }

    pub(super) fn field(&mut self) -> Result<(), RewriteError> {
        let observed =
            self.fields
                .checked_add(1)
                .ok_or(RewriteError::Limit(RewriteLimit::Fields {
                    observed: usize::MAX,
                    maximum: self.max_fields,
                }))?;
        if observed > self.max_fields {
            return Err(RewriteError::Limit(RewriteLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn fields(&mut self, amount: usize) -> Result<(), RewriteError> {
        let observed =
            self.fields
                .checked_add(amount)
                .ok_or(RewriteError::Limit(RewriteLimit::Fields {
                    observed: usize::MAX,
                    maximum: self.max_fields,
                }))?;
        if observed > self.max_fields {
            return Err(RewriteError::Limit(RewriteLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    pub(super) fn synthetic_field(&mut self) -> Result<(), RewriteError> {
        self.field()?;
        self.charge_work(9)
    }
}

pub(super) fn candidate_work(plan: &Plan) -> Result<usize, RewriteError> {
    // The decoder charges 2x for each strict message, one additional pass for
    // the chart view and grid scan, and 2x for every lazy scalar value.
    plan.output_len
        .checked_mul(2)
        .and_then(|bytes| bytes.checked_add(plan.chart_len.checked_mul(3)?))
        .and_then(|bytes| bytes.checked_add(plan.grid_len.checked_mul(3)?))
        .and_then(|bytes| bytes.checked_add(plan.row_bytes.checked_mul(2)?))
        .and_then(|bytes| bytes.checked_add(plan.value_bytes.checked_mul(4)?))
        .ok_or(RewriteError::projection())
}

pub(super) fn plan_root(
    source: &[u8],
    values: &[Vec<Option<f64>>],
    account: &mut Account,
) -> Result<Plan, RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut output_len = 0usize;
    let mut chart_len = 0usize;
    let mut saw_chart = false;
    let mut plan = Plan {
        max_depth: ROOT_DEPTH,
        ..Plan::default()
    };
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != MODERN_CHART_EXTENSION_FIELD {
            output_len = add_len(output_len, field.len())?;
            continue;
        }
        if saw_chart {
            return Err(RewriteError::projection());
        }
        saw_chart = true;
        let payload = field.payload()?;
        let child = plan_chart(payload, values, account)?;
        chart_len = child.output_len;
        output_len = add_len(output_len, length_field_len(&field, child.output_len)?)?;
        plan.changed |= child.changed;
        plan.added_fields = add_len(plan.added_fields, child.added_fields)?;
        plan.removed_fields = add_len(plan.removed_fields, child.removed_fields)?;
        plan.grid_len = child.grid_len;
        plan.row_bytes = child.row_bytes;
        plan.value_bytes = child.value_bytes;
        plan.max_depth = plan.max_depth.max(child.max_depth);
    }
    if !saw_chart {
        return Err(RewriteError::projection());
    }
    plan.output_len = output_len;
    plan.chart_len = chart_len;
    Ok(plan)
}

pub(super) fn plan_chart(
    source: &[u8],
    values: &[Vec<Option<f64>>],
    account: &mut Account,
) -> Result<Plan, RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut output_len = 0usize;
    let mut grid_len = 0usize;
    let mut saw_grid = false;
    let mut plan = Plan {
        max_depth: CHART_DEPTH,
        ..Plan::default()
    };
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != MODERN_GRID_FIELD {
            output_len = add_len(output_len, field.len())?;
            continue;
        }
        if saw_grid {
            return Err(RewriteError::projection());
        }
        saw_grid = true;
        let payload = field.payload()?;
        let child = plan_grid(payload, values, account)?;
        grid_len = child.output_len;
        output_len = add_len(output_len, length_field_len(&field, child.output_len)?)?;
        plan.changed |= child.changed;
        plan.added_fields = add_len(plan.added_fields, child.added_fields)?;
        plan.removed_fields = add_len(plan.removed_fields, child.removed_fields)?;
        plan.row_bytes = child.row_bytes;
        plan.value_bytes = child.value_bytes;
        plan.max_depth = plan.max_depth.max(child.max_depth);
    }
    if !saw_grid {
        return Err(RewriteError::projection());
    }
    plan.output_len = output_len;
    plan.grid_len = grid_len;
    Ok(plan)
}

pub(super) fn plan_grid(
    source: &[u8],
    values: &[Vec<Option<f64>>],
    account: &mut Account,
) -> Result<Plan, RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut output_len = 0usize;
    let mut row_index = 0usize;
    let mut plan = Plan {
        max_depth: GRID_DEPTH,
        ..Plan::default()
    };
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != GRID_ROW_FIELD {
            output_len = add_len(output_len, field.len())?;
            continue;
        }
        let payload = field.payload()?;
        let request = values.get(row_index).ok_or(RewriteError::projection())?;
        let child = plan_row(payload, request, account)?;
        output_len = add_len(output_len, length_field_len(&field, child.output_len)?)?;
        plan.changed |= child.changed;
        plan.added_fields = add_len(plan.added_fields, child.added_fields)?;
        plan.removed_fields = add_len(plan.removed_fields, child.removed_fields)?;
        plan.row_bytes = add_len(plan.row_bytes, child.output_len)?;
        plan.value_bytes = add_len(plan.value_bytes, child.value_bytes)?;
        plan.max_depth = plan.max_depth.max(child.max_depth);
        row_index = row_index.checked_add(1).ok_or(RewriteError::projection())?;
    }
    if row_index != values.len() {
        return Err(RewriteError::projection());
    }
    plan.output_len = output_len;
    Ok(plan)
}

pub(super) fn plan_row(
    source: &[u8],
    request: &[Option<f64>],
    account: &mut Account,
) -> Result<Plan, RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut output_len = 0usize;
    let mut column = 0usize;
    let mut plan = Plan {
        max_depth: ROW_DEPTH,
        ..Plan::default()
    };
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != GRID_VALUE_FIELD {
            output_len = add_len(output_len, field.len())?;
            continue;
        }
        let payload = field.payload()?;
        let target = *request.get(column).ok_or(RewriteError::projection())?;
        let child = plan_value(payload, target, account)?;
        output_len = add_len(output_len, length_field_len(&field, child.output_len)?)?;
        plan.changed |= child.changed;
        plan.added_fields = add_len(plan.added_fields, child.added_fields)?;
        plan.removed_fields = add_len(plan.removed_fields, child.removed_fields)?;
        plan.value_bytes = add_len(plan.value_bytes, child.output_len)?;
        plan.max_depth = plan.max_depth.max(child.max_depth);
        column = column.checked_add(1).ok_or(RewriteError::projection())?;
    }
    if column != request.len() {
        return Err(RewriteError::projection());
    }
    plan.output_len = output_len;
    Ok(plan)
}

pub(super) fn plan_value(
    source: &[u8],
    target: Option<f64>,
    account: &mut Account,
) -> Result<Plan, RewriteError> {
    account.message(source.len())?;
    let mut cursor = 0usize;
    let mut output_len = 0usize;
    let mut numeric = None;
    let mut plan = Plan {
        max_depth: VALUE_DEPTH,
        ..Plan::default()
    };
    while let Some(field) = next_raw_field(source, &mut cursor)? {
        account.field()?;
        account.fields(field.nested_fields)?;
        if field.number != GRID_VALUE_FIELD {
            output_len = add_len(output_len, field.len())?;
            continue;
        }
        if field.wire_type != 1 || field.value_len() != 8 {
            return Err(RewriteError::projection());
        }
        if numeric.is_some() {
            return Err(RewriteError::projection());
        }
        let bytes = field.fixed64_bytes(source)?;
        numeric = Some(f64::from_le_bytes(bytes));
        match target {
            Some(target) => {
                output_len = add_len(output_len, field.len())?;
                if !same_float(numeric, Some(target)) {
                    plan.changed = true;
                }
            },
            None => {
                plan.changed = true;
                plan.removed_fields = 1;
            },
        }
    }
    if target.is_some() && numeric.is_none() {
        plan.changed = true;
        plan.added_fields = 1;
        account.synthetic_field()?;
        output_len = add_len(output_len, 9)?;
    }
    if target.is_none() && numeric.is_none() {
        // An absent numeric target with no numeric source is a true no-op.
        plan.changed = false;
    }
    plan.output_len = output_len;
    Ok(plan)
}
