use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, FIELD_SPAN_RESERVE_BATCH, FieldSpan,
    MAX_CONSTRUCTED_RULES, MAX_RECURSION, SORT_ORDER_FIELD, SORT_RULE_COLUMN_FIELD,
    SORT_RULE_DIRECTION_FIELD, SORT_RULES_FIELD, SORT_TYPE_FIELD, SortDirection, SortOrderSnapshot,
    SortRule, SortScope, read_varint_value, scan_fields, size_of,
};
use litchi_iwa_protos::buffa_numbers_table_sort_order_generated::LitchiIwaNumbersTableSortOrderProjection as projection;

#[derive(Debug, Clone)]
pub(super) struct ParsedModel {
    pub(super) fields: Vec<FieldSpan>,
    pub(super) sort: Option<ParsedSort>,
}

#[derive(Debug, Clone)]
pub(super) struct ParsedSort {
    pub(super) payload: Vec<u8>,
    pub(super) fields: Vec<FieldSpan>,
    pub(super) outer: FieldSpan,
    pub(super) scope: SortScope,
    pub(super) rules: Vec<ParsedRule>,
}

impl ParsedSort {
    pub(super) fn semantic(
        &self,
        budget: &mut Budget,
    ) -> Result<Option<SortOrderSnapshot>, DecodeError> {
        if self.rules.is_empty() {
            Ok(None)
        } else {
            let bytes = self
                .rules
                .len()
                .checked_mul(size_of::<SortRule>())
                .ok_or(DecodeError::projection())?;
            budget.allocate()?;
            budget.scratch(bytes)?;
            let mut rules = Vec::new();
            rules
                .try_reserve_exact(self.rules.len())
                .map_err(|_| DecodeError::allocation(bytes))?;
            rules.extend(
                self.rules
                    .iter()
                    .map(|rule| SortRule::new(rule.column, rule.direction)),
            );
            Ok(Some(SortOrderSnapshot {
                scope: self.scope,
                rules,
            }))
        }
    }
}

#[derive(Debug, Clone)]
pub(super) struct ParsedRule {
    pub(super) column: u32,
    pub(super) direction: SortDirection,
    pub(super) payload: Vec<u8>,
    pub(super) fields: Vec<FieldSpan>,
}

pub(super) fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::InputBytes {
            observed: source.len(),
            maximum: options.max_input_bytes,
        }));
    }
    // Decoding retains the source-sized payload as its result.  Reject an
    // output ceiling before any field-span or nested-payload scratch is
    // reserved, so a too-small output budget cannot be reported after a
    // partial parse.
    if source.len() > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: source.len(),
            maximum: options.max_output_bytes,
        }));
    }
    if options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

pub(super) fn parse_model(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParsedModel, DecodeError> {
    budget.work(source.len())?;
    let fields = scan_fields(source, options, budget, 1)?;
    let mut sort = None;
    for field in &fields {
        if field.number != SORT_ORDER_FIELD {
            continue;
        }
        if sort.is_some() {
            return Err(DecodeError::invalid("duplicate sort_order field"));
        }
        if field.wire != 2 || !field.key_canonical || !field.length_canonical {
            return Err(DecodeError::invalid("sort_order wire"));
        }
        budget.allocate()?;
        let payload = copy_bytes(&source[field.value_start..field.value_end])?;
        budget.scratch(payload.len())?;
        sort = Some(parse_sort_payload(payload, *field, options, budget)?);
    }
    Ok(ParsedModel { fields, sort })
}

fn parse_sort_payload(
    payload: Vec<u8>,
    outer: FieldSpan,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParsedSort, DecodeError> {
    budget.work(payload.len())?;
    let fields = scan_fields(&payload, options, budget, 2)?;
    let mut scope = None;
    let rule_count = fields
        .iter()
        .filter(|field| field.number == SORT_RULES_FIELD)
        .count();
    budget.work(Budget::duplicate_rule_work(rule_count)?)?;
    let mut rules = Vec::new();
    if rule_count != 0 {
        let bytes = rule_count
            .checked_mul(size_of::<ParsedRule>())
            .ok_or(DecodeError::projection())?;
        budget.allocate()?;
        budget.scratch(bytes)?;
        rules
            .try_reserve_exact(rule_count)
            .map_err(|_| DecodeError::allocation(bytes))?;
    }
    for field in &fields {
        match field.number {
            SORT_TYPE_FIELD => {
                if scope.is_some() || field.wire != 0 || !field.key_canonical {
                    return Err(DecodeError::invalid("sort type"));
                }
                if !field.length_canonical {
                    return Err(DecodeError::invalid("sort type varint"));
                }
                let value = read_varint_value(&payload, *field)?;
                scope = Some(SortScope::from_native(
                    i32::try_from(value).map_err(|_| DecodeError::invalid("sort scope"))?,
                )?);
            },
            SORT_RULES_FIELD => {
                if field.wire != 2 || !field.key_canonical || !field.length_canonical {
                    return Err(DecodeError::invalid("sort rule wire"));
                }
                budget.rules()?;
                budget.allocate()?;
                let raw = copy_bytes(&payload[field.value_start..field.value_end])?;
                budget.scratch(raw.len())?;
                let parsed = parse_rule(raw, options, budget)?;
                if rules
                    .iter()
                    .any(|rule: &ParsedRule| rule.column == parsed.column)
                {
                    return Err(DecodeError::invalid("duplicate sort column"));
                }
                rules.push(parsed);
            },
            _ => {},
        }
    }
    let scope = scope.ok_or_else(|| DecodeError::invalid("missing sort type"))?;
    validate_parsed_rules(&rules, options.max_rules, options.max_columns)?;
    Ok(ParsedSort {
        payload,
        fields,
        outer,
        scope,
        rules,
    })
}

fn parse_rule(
    payload: Vec<u8>,
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParsedRule, DecodeError> {
    budget.work(payload.len())?;
    budget.allocate()?;
    budget.scratch(payload.len())?;
    let fields = scan_fields(&payload, options, budget, 3)?;
    let mut column = None;
    let mut direction = None;
    for field in &fields {
        match field.number {
            SORT_RULE_COLUMN_FIELD => {
                if column.is_some()
                    || field.wire != 0
                    || !field.key_canonical
                    || !field.length_canonical
                {
                    return Err(DecodeError::invalid("sort rule column"));
                }
                let value = read_varint_value(&payload, *field)?;
                column =
                    Some(u32::try_from(value).map_err(|_| DecodeError::invalid("sort column"))?);
            },
            SORT_RULE_DIRECTION_FIELD => {
                if direction.is_some()
                    || field.wire != 0
                    || !field.key_canonical
                    || !field.length_canonical
                {
                    return Err(DecodeError::invalid("sort rule direction"));
                }
                let value = read_varint_value(&payload, *field)?;
                direction = Some(SortDirection::from_native(
                    i32::try_from(value).map_err(|_| DecodeError::invalid("sort direction"))?,
                )?);
            },
            _ => {},
        }
    }
    Ok(ParsedRule {
        column: column.ok_or_else(|| DecodeError::invalid("missing sort column"))?,
        direction: direction.ok_or_else(|| DecodeError::invalid("missing sort direction"))?,
        payload,
        fields,
    })
}

fn copy_bytes(source: &[u8]) -> Result<Vec<u8>, DecodeError> {
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(source.len())
        .map_err(|_| DecodeError::allocation(source.len()))?;
    bytes.extend_from_slice(source);
    Ok(bytes)
}

pub(super) fn collect_constructed_rules(
    rules: impl IntoIterator<Item = SortRule>,
) -> Result<Vec<SortRule>, DecodeError> {
    let iterator = rules.into_iter();
    let (lower, _) = iterator.size_hint();
    if lower > MAX_CONSTRUCTED_RULES {
        return Err(DecodeError::limit(DecodeLimit::Rules {
            observed: lower,
            maximum: MAX_CONSTRUCTED_RULES,
        }));
    }

    let mut collected = Vec::new();
    if lower != 0 {
        reserve_constructed_rules(&mut collected, lower)?;
    }
    for rule in iterator {
        if collected.len() >= MAX_CONSTRUCTED_RULES {
            return Err(DecodeError::limit(DecodeLimit::Rules {
                observed: collected.len().saturating_add(1),
                maximum: MAX_CONSTRUCTED_RULES,
            }));
        }
        if collected.len() == collected.capacity() {
            let remaining = MAX_CONSTRUCTED_RULES - collected.len();
            let additional = collected
                .capacity()
                .clamp(1, FIELD_SPAN_RESERVE_BATCH)
                .min(remaining);
            reserve_constructed_rules(&mut collected, additional)?;
        }
        collected.push(rule);
    }
    Ok(collected)
}

fn reserve_constructed_rules(rules: &mut Vec<SortRule>, count: usize) -> Result<(), DecodeError> {
    let bytes = count
        .checked_mul(size_of::<SortRule>())
        .ok_or(DecodeError::projection())?;
    rules
        .try_reserve_exact(count)
        .map_err(|_| DecodeError::allocation(bytes))
}

fn validate_parsed_rules(
    rules: &[ParsedRule],
    max_rules: usize,
    max_columns: usize,
) -> Result<(), DecodeError> {
    if rules.len() > max_rules {
        return Err(DecodeError::limit(DecodeLimit::Rules {
            observed: rules.len(),
            maximum: max_rules,
        }));
    }
    for rule in rules {
        let column =
            usize::try_from(rule.column).map_err(|_| DecodeError::invalid("sort column"))?;
        if column >= max_columns {
            return Err(DecodeError::limit(DecodeLimit::Columns {
                observed: column.saturating_add(1),
                maximum: max_columns,
            }));
        }
    }
    Ok(())
}

pub(super) fn validate_rules(
    _scope: SortScope,
    rules: &[SortRule],
    max_rules: usize,
    max_columns: usize,
) -> Result<(), DecodeError> {
    if rules.is_empty() {
        return Err(DecodeError::invalid("empty semantic sort order"));
    }
    if rules.len() > max_rules {
        return Err(DecodeError::limit(DecodeLimit::Rules {
            observed: rules.len(),
            maximum: max_rules,
        }));
    }
    for (index, rule) in rules.iter().enumerate() {
        let column =
            usize::try_from(rule.column).map_err(|_| DecodeError::invalid("sort column"))?;
        if column >= max_columns {
            return Err(DecodeError::limit(DecodeLimit::Columns {
                observed: column.saturating_add(1),
                maximum: max_columns,
            }));
        }
        if rules[..index]
            .iter()
            .any(|previous| previous.column == rule.column)
        {
            return Err(DecodeError::invalid("duplicate sort column"));
        }
    }
    Ok(())
}

pub(super) fn force_buffa(
    payload: &[u8],
    options: DecodeOptions,
    scope: SortScope,
) -> Result<(), DecodeError> {
    let view: projection::TableSortOrderArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(payload)
        .map_err(|_| DecodeError::projection())?;
    if view.r#type != scope.native_value() {
        return Err(DecodeError::projection());
    }
    Ok(())
}
