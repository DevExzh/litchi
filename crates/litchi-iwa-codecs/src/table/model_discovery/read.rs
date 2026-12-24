use super::{
    BASE_DATA_STORE_FIELD, BODY_CELL_STYLE_FIELD, BODY_TEXT_STYLE_FIELD, BUFFA_PARITY_PASSES,
    DEFAULT_COLUMN_WIDTH_FIELD, DEFAULT_ROW_HEIGHT_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, FOOTER_ROW_STYLE_FIELD, FOOTER_ROW_TEXT_STYLE_FIELD, HEADER_COLUMN_STYLE_FIELD,
    HEADER_COLUMN_TEXT_STYLE_FIELD, HEADER_ROW_STYLE_FIELD, HEADER_ROW_TEXT_STYLE_FIELD,
    KnownFieldKind, MAX_FIELD_NUMBER, MAX_RECURSION, REQUIRED_FIELDS_MASK, TABLE_COLUMNS_FIELD,
    TABLE_ID_FIELD, TABLE_NAME_FIELD, TABLE_ROWS_FIELD, TABLE_STYLE_FIELD,
    TableModelDiscoverySnapshot, TableModelFacts, TableModelSnapshot, known_field, str,
};
use litchi_iwa_protos::buffa_numbers_names_generated::LitchiIwaProjection as names_projection;
use litchi_iwa_protos::buffa_numbers_table_header_settings_generated::LitchiIwaProjection as dimensions_projection;

/// Decode the strict borrowed table-model discovery facts.
pub fn decode_table_model(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelSnapshot<'_>, DecodeError> {
    Ok(decode_table_model_with_report(source, options)?.0)
}

/// Decode the strict borrowed facts and aggregate traversal accounting.
pub fn decode_table_model_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelSnapshot<'_>, DecodeReport), DecodeError> {
    let (parsed, report) = decode_parsed_model_with_report(source, options)?;
    Ok((
        TableModelDiscoverySnapshot {
            table_id: parsed.table_id,
            table_name: parsed.table_name,
            rows: parsed.rows,
            columns: parsed.columns,
        },
        report,
    ))
}

pub(super) fn decode_parsed_model_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(ParsedModel<'source>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(options, source.len());
    let parsed = parse_model(source, &mut budget, 0)?;
    let work_bytes = budget.finish()?;

    // Force both existing lazy Buffa projections only after the complete
    // strict pass.  They are generated private implementation details; the
    // source scan remains the preservation and unknown-field authority.
    let names: names_projection::NumbersTableModelArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::projection())?;
    let dimensions: dimensions_projection::NumbersTableHeaderSettingsArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| DecodeError::projection())?;
    if !names.has_table_id()
        || !names.has_table_name()
        || !dimensions.has_number_of_rows()
        || !dimensions.has_number_of_columns()
        || names.table_id != parsed.table_id
        || names.table_name != parsed.table_name
        || dimensions.number_of_rows != parsed.rows
        || dimensions.number_of_columns != parsed.columns
    {
        return Err(DecodeError::projection());
    }

    Ok((
        parsed,
        DecodeReport {
            input_bytes: source.len(),
            fields: budget.fields,
            work_bytes,
            text_bytes: budget.text_bytes,
            max_depth: budget.max_depth,
        },
    ))
}

/// Explicit discovery-facts spelling for Keynote adapters.
pub fn decode_table_model_facts(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelFacts<'_>, DecodeError> {
    decode_table_model(source, options)
}

/// Explicit discovery-facts spelling with traversal accounting.
pub fn decode_table_model_facts_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelFacts<'_>, DecodeReport), DecodeError> {
    decode_table_model_with_report(source, options)
}

/// Explicit table-model-discovery spelling for package adapters.
pub fn decode_table_model_discovery(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelDiscoverySnapshot<'_>, DecodeError> {
    decode_table_model(source, options)
}

/// Explicit table-model-discovery spelling with traversal accounting.
pub fn decode_table_model_discovery_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelDiscoverySnapshot<'_>, DecodeReport), DecodeError> {
    decode_table_model_with_report(source, options)
}

fn validate_input(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    let hard_maximum =
        usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| DecodeError::projection())?;
    if options.max_input_bytes > hard_maximum || source.len() > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::Bytes {
            observed: source.len(),
            maximum: options.max_input_bytes.min(hard_maximum),
        }));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit,
            maximum: MAX_RECURSION,
        }));
    }
    Ok(())
}

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) text_bytes: usize,
    pub(super) max_fields: usize,
    pub(super) max_work_bytes: usize,
    pub(super) max_text_bytes: usize,
    pub(super) max_depth: u32,
    pub(super) recursion_limit: u32,
    source_len: usize,
    source_cursor: usize,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions, source_len: usize) -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            text_bytes: 0,
            max_fields: options.max_fields,
            max_work_bytes: options.max_work_bytes,
            max_text_bytes: options.max_text_bytes,
            max_depth: 0,
            recursion_limit: options.recursion_limit,
            source_len,
            source_cursor: 0,
        }
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        let observed = self.fields.checked_add(1).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: self.max_fields,
            })
        })?;
        if observed > self.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed,
                maximum: self.max_fields,
            }));
        }
        self.fields = observed;
        Ok(())
    }

    fn source_pass(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self.work_bytes.checked_add(bytes).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: self.max_work_bytes,
            })
        })?;
        if observed > self.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::Work {
                observed,
                maximum: self.max_work_bytes,
            }));
        }
        self.work_bytes = observed;
        Ok(())
    }

    fn source_progress(&mut self, remaining: &[u8]) -> Result<(), DecodeError> {
        let consumed = self
            .source_len
            .checked_sub(remaining.len())
            .ok_or_else(|| DecodeError::wire("source cursor underflow"))?;
        let delta = consumed
            .checked_sub(self.source_cursor)
            .ok_or_else(|| DecodeError::wire("source cursor moved backwards"))?;
        self.source_cursor = consumed;
        self.source_pass(delta)
    }

    pub(super) fn text(&mut self, bytes: usize) -> Result<(), DecodeError> {
        let observed = self.text_bytes.checked_add(bytes).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Text {
                observed: usize::MAX,
                maximum: self.max_text_bytes,
            })
        })?;
        if observed > self.max_text_bytes {
            return Err(DecodeError::limit(DecodeLimit::Text {
                observed,
                maximum: self.max_text_bytes,
            }));
        }
        self.text_bytes = observed;
        Ok(())
    }

    fn depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > self.recursion_limit {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.recursion_limit,
            }));
        }
        Ok(())
    }

    fn finish(&self) -> Result<usize, DecodeError> {
        let parity_work = self
            .source_len
            .checked_mul(BUFFA_PARITY_PASSES)
            .and_then(|bytes| self.work_bytes.checked_add(bytes))
            .ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Work {
                    observed: usize::MAX,
                    maximum: self.max_work_bytes,
                })
            })?;
        if parity_work > self.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::Work {
                observed: parity_work,
                maximum: self.max_work_bytes,
            }));
        }
        Ok(parity_work)
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedModel<'source> {
    pub(super) table_id: &'source str,
    pub(super) table_name: &'source str,
    pub(super) rows: u32,
    pub(super) columns: u32,
    pub(super) name_field_start: usize,
    pub(super) name_field_end: usize,
}

fn parse_model<'source>(
    source: &'source [u8],
    budget: &mut Budget,
    depth: u32,
) -> Result<ParsedModel<'source>, DecodeError> {
    budget.depth(depth)?;
    let mut remaining = source;
    let mut table_id = None;
    let mut table_name = None;
    let mut rows = None;
    let mut columns = None;
    let mut name_field_start = None;
    let mut name_field_end = None;
    let mut required_fields = 0u32;
    let mut seen_known_fields = 0u128;
    while !remaining.is_empty() {
        let field_start = source
            .len()
            .checked_sub(remaining.len())
            .ok_or_else(|| DecodeError::wire("source cursor underflow"))?;
        let (tag, key_canonical) = read_varint(&mut remaining)?;
        if !key_canonical {
            return Err(DecodeError::noncanonical("protobuf field key"));
        }
        let raw_tag =
            u32::try_from(tag).map_err(|_error| DecodeError::wire("invalid field number"))?;
        let number = raw_tag >> 3;
        let wire = raw_tag & 7;
        if number == 0 || number > MAX_FIELD_NUMBER {
            return Err(DecodeError::wire("invalid field number"));
        }
        budget.field()?;
        if let Some(known) = known_field(number) {
            require_wire(number, wire, known.wire)?;
            if !known.repeated {
                mark_known(&mut seen_known_fields, number, known.name)?;
            }
            if known.required {
                mark_required(&mut required_fields, number, known.name)?;
            }
            match known.kind {
                KnownFieldKind::String => {
                    let value = read_string(&mut remaining, budget)?;
                    match number {
                        TABLE_ID_FIELD => table_id = Some(value),
                        TABLE_NAME_FIELD => {
                            table_name = Some(value);
                            name_field_start = Some(field_start);
                            name_field_end = Some(
                                source
                                    .len()
                                    .checked_sub(remaining.len())
                                    .ok_or_else(|| DecodeError::wire("source cursor underflow"))?,
                            );
                        },
                        _ => {},
                    }
                },
                KnownFieldKind::Varint | KnownFieldKind::RepeatedVarint => {
                    let value = read_u32(&mut remaining)?;
                    match number {
                        TABLE_ROWS_FIELD => rows = Some(value),
                        TABLE_COLUMNS_FIELD => columns = Some(value),
                        _ => {},
                    }
                },
                KnownFieldKind::Bool => {
                    let _ = read_bool(&mut remaining)?;
                },
                KnownFieldKind::Fixed64 => take(&mut remaining, 8)?,
                KnownFieldKind::Bytes => {
                    let _ = read_length_delimited(&mut remaining)?;
                },
            }
        } else {
            skip_unknown(&mut remaining, number, wire, depth, budget)?;
        }
        budget.source_progress(remaining)?;
    }
    if required_fields & REQUIRED_FIELDS_MASK != REQUIRED_FIELDS_MASK {
        let missing = [
            TABLE_ID_FIELD,
            TABLE_STYLE_FIELD,
            BASE_DATA_STORE_FIELD,
            TABLE_ROWS_FIELD,
            TABLE_COLUMNS_FIELD,
            TABLE_NAME_FIELD,
            DEFAULT_ROW_HEIGHT_FIELD,
            DEFAULT_COLUMN_WIDTH_FIELD,
            BODY_CELL_STYLE_FIELD,
            HEADER_ROW_STYLE_FIELD,
            HEADER_COLUMN_STYLE_FIELD,
            FOOTER_ROW_STYLE_FIELD,
            BODY_TEXT_STYLE_FIELD,
            HEADER_ROW_TEXT_STYLE_FIELD,
            HEADER_COLUMN_TEXT_STYLE_FIELD,
            FOOTER_ROW_TEXT_STYLE_FIELD,
        ]
        .into_iter()
        .find(|field| {
            required_fields
                & 1u32
                    .checked_shl(*field)
                    .expect("TableModel required fields fit the presence mask")
                == 0
        });
        if let Some(field) = missing {
            return Err(DecodeError::missing(required_field_name(field)));
        }
    }
    Ok(ParsedModel {
        table_id: table_id.ok_or_else(|| DecodeError::missing("TST.TableModelArchive.table_id"))?,
        table_name: table_name
            .ok_or_else(|| DecodeError::missing("TST.TableModelArchive.table_name"))?,
        rows: rows.ok_or_else(|| DecodeError::missing("TST.TableModelArchive.number_of_rows"))?,
        columns: columns
            .ok_or_else(|| DecodeError::missing("TST.TableModelArchive.number_of_columns"))?,
        name_field_start: name_field_start
            .ok_or_else(|| DecodeError::missing("TST.TableModelArchive.table_name"))?,
        name_field_end: name_field_end
            .ok_or_else(|| DecodeError::missing("TST.TableModelArchive.table_name"))?,
    })
}

fn mark_required(seen: &mut u32, field: u32, name: &'static str) -> Result<(), DecodeError> {
    let bit = 1u32
        .checked_shl(field)
        .ok_or_else(|| DecodeError::wire("required field number is out of range"))?;
    if *seen & bit != 0 {
        return Err(DecodeError::duplicate(name));
    }
    *seen |= bit;
    Ok(())
}

fn mark_known(seen: &mut u128, field: u32, name: &'static str) -> Result<(), DecodeError> {
    let bit = 1u128
        .checked_shl(field)
        .ok_or_else(|| DecodeError::wire("known field number is out of range"))?;
    if *seen & bit != 0 {
        return Err(DecodeError::duplicate(name));
    }
    *seen |= bit;
    Ok(())
}

const fn required_field_name(field: u32) -> &'static str {
    match field {
        TABLE_ID_FIELD => "TST.TableModelArchive.table_id",
        TABLE_STYLE_FIELD => "TST.TableModelArchive.table_style",
        BASE_DATA_STORE_FIELD => "TST.TableModelArchive.base_data_store",
        TABLE_ROWS_FIELD => "TST.TableModelArchive.number_of_rows",
        TABLE_COLUMNS_FIELD => "TST.TableModelArchive.number_of_columns",
        TABLE_NAME_FIELD => "TST.TableModelArchive.table_name",
        DEFAULT_ROW_HEIGHT_FIELD => "TST.TableModelArchive.default_row_height",
        DEFAULT_COLUMN_WIDTH_FIELD => "TST.TableModelArchive.default_column_width",
        BODY_CELL_STYLE_FIELD => "TST.TableModelArchive.body_cell_style",
        HEADER_ROW_STYLE_FIELD => "TST.TableModelArchive.header_row_style",
        HEADER_COLUMN_STYLE_FIELD => "TST.TableModelArchive.header_column_style",
        FOOTER_ROW_STYLE_FIELD => "TST.TableModelArchive.footer_row_style",
        BODY_TEXT_STYLE_FIELD => "TST.TableModelArchive.body_text_style",
        HEADER_ROW_TEXT_STYLE_FIELD => "TST.TableModelArchive.header_row_text_style",
        HEADER_COLUMN_TEXT_STYLE_FIELD => "TST.TableModelArchive.header_column_text_style",
        FOOTER_ROW_TEXT_STYLE_FIELD => "TST.TableModelArchive.footer_row_text_style",
        _ => "TST.TableModelArchive.required_field",
    }
}

fn require_wire(number: u32, actual: u32, expected: u32) -> Result<(), DecodeError> {
    if actual == expected {
        Ok(())
    } else {
        Err(DecodeError::wire(match (number, expected) {
            (TABLE_ID_FIELD, 2) => "table_id has the wrong wire type",
            (TABLE_ROWS_FIELD, 0) => "number_of_rows has the wrong wire type",
            (TABLE_COLUMNS_FIELD, 0) => "number_of_columns has the wrong wire type",
            (TABLE_NAME_FIELD, 2) => "table_name has the wrong wire type",
            _ => "known field has the wrong wire type",
        }))
    }
}

fn read_string<'source>(
    source: &mut &'source [u8],
    budget: &mut Budget,
) -> Result<&'source str, DecodeError> {
    let bytes = read_length_delimited(source)?;
    budget.text(bytes.len())?;
    str::from_utf8(bytes).map_err(|_error| DecodeError::noncanonical("string is not valid UTF-8"))
}

fn read_u32(source: &mut &[u8]) -> Result<u32, DecodeError> {
    let (value, canonical) = read_varint(source)?;
    if !canonical {
        return Err(DecodeError::noncanonical("protobuf varint value"));
    }
    u32::try_from(value).map_err(|_error| DecodeError::noncanonical("uint32 scalar exceeds u32"))
}

fn read_bool(source: &mut &[u8]) -> Result<bool, DecodeError> {
    match read_u32(source)? {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical("bool scalar is not zero or one")),
    }
}

fn read_length_delimited<'source>(
    source: &mut &'source [u8],
) -> Result<&'source [u8], DecodeError> {
    let (length, canonical) = read_varint(source)?;
    if !canonical {
        return Err(DecodeError::noncanonical("length-delimited size"));
    }
    let length =
        usize::try_from(length).map_err(|_error| DecodeError::wire("message too large"))?;
    if source.len() < length {
        return Err(DecodeError::wire("unexpected end of message"));
    }
    let (value, rest) = source.split_at(length);
    *source = rest;
    Ok(value)
}

fn skip_unknown(
    source: &mut &[u8],
    field_number: u32,
    wire: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    match wire {
        0 => {
            let (_, canonical) = read_varint(source)?;
            if !canonical {
                return Err(DecodeError::noncanonical("protobuf varint value"));
            }
            Ok(())
        },
        1 => take(source, 8),
        2 => {
            let _ = read_length_delimited(source)?;
            Ok(())
        },
        3 => {
            let nested_depth = depth.checked_add(1).ok_or_else(|| {
                DecodeError::limit(DecodeLimit::Nesting {
                    observed: u32::MAX,
                    maximum: budget.recursion_limit,
                })
            })?;
            budget.depth(nested_depth)?;
            loop {
                if source.is_empty() {
                    return Err(DecodeError::wire("unexpected end of unknown group"));
                }
                let (tag, canonical) = read_varint(source)?;
                if !canonical {
                    return Err(DecodeError::noncanonical("protobuf field key"));
                }
                let raw_tag = u32::try_from(tag)
                    .map_err(|_error| DecodeError::wire("invalid field number"))?;
                let number = raw_tag >> 3;
                let nested_wire = raw_tag & 7;
                if number == 0 || number > MAX_FIELD_NUMBER {
                    return Err(DecodeError::wire("invalid field number"));
                }
                budget.field()?;
                if nested_wire == 4 {
                    if number == field_number {
                        budget.source_progress(source)?;
                        return Ok(());
                    }
                    return Err(DecodeError::wire("mismatched unknown group end"));
                }
                skip_unknown(source, number, nested_wire, nested_depth, budget)?;
                budget.source_progress(source)?;
            }
        },
        4 => Err(DecodeError::wire("unexpected unknown group end")),
        5 => take(source, 4),
        _ => Err(DecodeError::wire("invalid wire type")),
    }
}

fn take(source: &mut &[u8], length: usize) -> Result<(), DecodeError> {
    if source.len() < length {
        return Err(DecodeError::wire("unexpected end of message"));
    }
    *source = &source[length..];
    Ok(())
}

fn read_varint(source: &mut &[u8]) -> Result<(u64, bool), DecodeError> {
    let original = *source;
    let mut value = 0u64;
    for index in 0..10 {
        let byte = *original
            .get(index)
            .ok_or_else(|| DecodeError::wire("unexpected end of varint"))?;
        if index == 9 && byte > 1 {
            return Err(DecodeError::wire("varint is too long"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            *source = &original[index + 1..];
            let mut remaining = value;
            let mut canonical_length = 1usize;
            while remaining >= 128 {
                remaining >>= 7;
                canonical_length += 1;
            }
            return Ok((value, canonical_length == index + 1));
        }
    }
    Err(DecodeError::wire("varint is too long"))
}
