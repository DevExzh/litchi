use super::{
    Budget, BuffaDecodeOptions, CustomConditionSnapshot, CustomFormatListSnapshot,
    CustomFormatSnapshot, DecodeError, DecodeOptions, FormatStructSnapshot, Uuid, decode_uuid,
    list_format_payloads, list_uuid_payloads, scan_custom_format, size_of,
};
use litchi_iwa_protos::buffa_numbers_table_cell_custom_format_generated::LitchiIwaNumbersTableCellCustomFormatProjection as projection;

pub(super) fn buffa_format_parity(
    source: &[u8],
    snapshot: FormatStructSnapshot<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let options = budget.options;
    let view: projection::FormatStructArchiveLazyView<'_> = buffa_options(options, 0)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    if view.format_type != Some(snapshot.format_type)
        || view.show_thousands_separator != Some(snapshot.show_thousands_separator)
        || view.use_accounting_style != Some(snapshot.use_accounting_style)
        || view.fraction_accuracy != Some(snapshot.fraction_accuracy)
        || view.custom_format_string != Some(snapshot.custom_format_string)
        || view.scale_factor != Some(snapshot.scale_factor)
        || view.requires_fraction_replacement != Some(snapshot.requires_fraction_replacement)
        || view.decimal_width != Some(snapshot.decimal_width)
        || view.min_integer_width != Some(snapshot.min_integer_width)
        || view.num_nonspace_integer_digits != Some(snapshot.num_nonspace_integer_digits)
        || view.num_nonspace_decimal_digits != Some(snapshot.num_nonspace_decimal_digits)
        || view.index_from_right_last_integer != Some(snapshot.index_from_right_last_integer)
        || view.num_hash_decimal_digits != Some(snapshot.num_hash_decimal_digits)
        || view.total_num_decimal_digits != Some(snapshot.total_num_decimal_digits)
        || view.is_complex != Some(snapshot.is_complex)
        || view.contains_integer_token != Some(snapshot.contains_integer_token)
    {
        return Err(DecodeError::invalid());
    }
    budget.work(source.len())
}

fn buffa_uuid_parity(source: &[u8], uuid: Uuid, budget: &mut Budget) -> Result<(), DecodeError> {
    let view: projection::UuidArchiveLazyView<'_> = buffa_options(budget.options, 0)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    if view.lower != uuid.lower || view.upper != uuid.upper {
        return Err(DecodeError::invalid());
    }
    budget.work(source.len())
}

fn buffa_condition_parity(
    source: &[u8],
    snapshot: CustomConditionSnapshot<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let memory = size_of::<&[u8]>();
    let view: projection::ConditionLazyView<'_> = buffa_options(budget.options, memory)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    if view.condition_type != snapshot.condition_type
        || view.condition_value != snapshot.condition_value
        || view.condition_value_dbl != snapshot.condition_value_dbl
        || view.condition_format != snapshot.condition_format.raw()
    {
        return Err(DecodeError::invalid());
    }
    budget.work(source.len())
}

pub(super) fn buffa_custom_format_parity(
    source: &[u8],
    snapshot: CustomFormatSnapshot<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.repeated_view(snapshot.condition_count())?;
    let memory = snapshot
        .condition_count()
        .checked_mul(size_of::<&[u8]>())
        .ok_or_else(DecodeError::invalid)?;
    let view: projection::CustomFormatArchiveLazyView<'_> = buffa_options(budget.options, memory)
        .decode_lazy_view(source)
        .map_err(|_| DecodeError::invalid())?;
    if view.name != snapshot.name
        || view.format_type_pre_bnc != snapshot.format_type_pre_bnc
        || view.default_format != snapshot.default_format.raw()
        || view.format_type != Some(snapshot.format_type)
        || view.conditions.len() != snapshot.condition_count()
    {
        return Err(DecodeError::invalid());
    }
    budget.work(source.len())?;
    buffa_format_parity(
        snapshot.default_format.raw(),
        snapshot.default_format,
        budget,
    )?;
    for condition in snapshot.conditions() {
        let condition = condition?;
        buffa_condition_parity(condition.raw(), condition, budget)?;
        buffa_format_parity(
            condition.condition_format().raw(),
            condition.condition_format(),
            budget,
        )?;
    }
    Ok(())
}

pub(super) fn buffa_custom_format_list_parity(
    source: &[u8],
    snapshot: CustomFormatListSnapshot<'_>,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.repeated_view(snapshot.uuid_count())?;
    budget.repeated_view(snapshot.format_count())?;
    let pointers = snapshot
        .uuid_count()
        .checked_add(snapshot.format_count())
        .and_then(|count| count.checked_mul(size_of::<&[u8]>()))
        .ok_or_else(DecodeError::invalid)?;
    let view: projection::CustomFormatListArchiveLazyView<'_> =
        buffa_options(budget.options, pointers)
            .decode_lazy_view(source)
            .map_err(|_| DecodeError::invalid())?;
    if view.uuids.len() != snapshot.uuid_count()
        || view.custom_formats.len() != snapshot.format_count()
    {
        return Err(DecodeError::invalid());
    }
    budget.work(source.len())?;
    for field in list_uuid_payloads(source) {
        let payload = field?;
        let uuid = decode_uuid(payload)?;
        buffa_uuid_parity(payload, uuid, budget)?;
    }
    for field in list_format_payloads(source) {
        let payload = field?;
        let mut nested = Budget::for_iterator(payload);
        let custom = scan_custom_format(payload, 0, 0, &mut nested)?;
        buffa_custom_format_parity(payload, custom, budget)?;
    }
    Ok(())
}

fn buffa_options(options: DecodeOptions, element_memory: usize) -> BuffaDecodeOptions {
    BuffaDecodeOptions::new()
        .with_max_message_size(options.max_message_bytes)
        .with_unknown_field_limit(options.max_fields)
        .with_element_memory_limit(element_memory)
        .with_recursion_limit(options.recursion_limit)
}

// ---------------------------------------------------------------------------
// Wire helpers, validation, and rewrite emission
// ---------------------------------------------------------------------------
