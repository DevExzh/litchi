use super::{
    AppearanceOverrides, AppearanceSnapshot, Budget, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, MODEL_STYLE_FIELD, MODEL_STYLE_PRESET_FIELD, PROPERTIES_AUTO_RESIZE_FIELD,
    PROPERTIES_BANDED_ROWS_FIELD, PROPERTIES_BODY_HORIZONTAL_FIELD, PROPERTIES_BODY_VERTICAL_FIELD,
    PROPERTIES_FOOTER_ROW_FIELD, PROPERTIES_HEADER_COLUMN_FIELD, PROPERTIES_HEADER_ROW_FIELD,
    PROPERTIES_LEGACY_FOOTER_ROW_FIELD, PROPERTIES_LEGACY_HEADER_COLUMN_FIELD,
    PROPERTIES_LEGACY_HEADER_ROW_FIELD, STYLE_IDENTIFIER_FIELD, STYLE_NAME_FIELD,
    STYLE_NETWORK_BODY_CELL_FIELD, STYLE_NETWORK_BODY_TEXT_FIELD,
    STYLE_NETWORK_CATEGORY_LEVEL_1_STYLE_FIELD, STYLE_NETWORK_CATEGORY_LEVEL_1_TEXT_FIELD,
    STYLE_NETWORK_CATEGORY_LEVEL_5_STYLE_FIELD, STYLE_NETWORK_CATEGORY_LEVEL_5_TEXT_FIELD,
    STYLE_NETWORK_FOOTER_ROW_FIELD, STYLE_NETWORK_FOOTER_ROW_TEXT_FIELD,
    STYLE_NETWORK_HEADER_COLUMN_FIELD, STYLE_NETWORK_HEADER_COLUMN_TEXT_FIELD,
    STYLE_NETWORK_HEADER_ROW_FIELD, STYLE_NETWORK_HEADER_ROW_TEXT_FIELD,
    STYLE_NETWORK_LABEL_LEVEL_1_STYLE_FIELD, STYLE_NETWORK_LABEL_LEVEL_1_TEXT_FIELD,
    STYLE_NETWORK_LABEL_LEVEL_5_STYLE_FIELD, STYLE_NETWORK_LABEL_LEVEL_5_TEXT_FIELD,
    STYLE_NETWORK_PIVOT_BODY_SUMMARY_COLUMN_FIELD, STYLE_NETWORK_PIVOT_BODY_SUMMARY_ROW_FIELD,
    STYLE_NETWORK_PIVOT_HEADER_COLUMN_SUMMARY_FIELD, STYLE_NETWORK_PRESET_ID_FIELD,
    STYLE_NETWORK_TABLE_NAME_FIELD, STYLE_NETWORK_TABLE_NAME_SHAPE_FIELD,
    STYLE_NETWORK_TABLE_STYLE_FIELD, STYLE_OVERRIDE_COUNT_FIELD, STYLE_PARENT_FIELD,
    STYLE_PRESET_IMAGE_FIELD, STYLE_PRESET_INDEX_FIELD, STYLE_PRESET_NETWORK_FIELD,
    STYLE_PROPERTIES_FIELD, STYLE_STYLESHEET_FIELD, STYLE_SUPER_FIELD, STYLE_VARIATION_FIELD,
    TableModelSnapshot, TableStyleNetworkSnapshot, TableStyleNode, TableStylePresetSnapshot,
    TableStyleSnapshot, canonical_bool, canonical_value, ensure_input, parse_model_style_reference,
    parse_reference, scan_fields,
};

/// Decode the selected TableModel style edges.
pub fn decode_table_model(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableModelSnapshot<'_>, DecodeError> {
    Ok(decode_table_model_with_report(source, options)?.0)
}

/// Decode the selected TableModel style edges with exact source accounting.
pub fn decode_table_model_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableModelSnapshot<'_>, DecodeReport), DecodeError> {
    ensure_input(source, options)?;
    let scan = scan_model(
        source,
        options.max_fields,
        options.max_work_bytes,
        options.recursion_limit,
    )?;
    Ok((
        TableModelSnapshot {
            source,
            style_identifier: scan.style_identifier,
            style_preset_identifier: scan.style_preset_identifier,
        },
        scan.report(source.len(), 0),
    ))
}

/// Decode one TableStyleArchive and its direct appearance overrides.
pub fn decode_table_style(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableStyleSnapshot<'_>, DecodeError> {
    Ok(decode_table_style_with_report(source, options)?.0)
}

/// Decode one TableStyleArchive and return exact strict consumption.
pub fn decode_table_style_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableStyleSnapshot<'_>, DecodeReport), DecodeError> {
    ensure_input(source, options)?;
    let mut budget = Budget::new(options);
    let snapshot = parse_table_style(source, 1, &mut budget)?;
    Ok((
        TableStyleSnapshot {
            source,
            style_identifier: snapshot.style_identifier,
            parent_identifier: snapshot.parent_identifier,
            stylesheet_identifier: snapshot.stylesheet_identifier,
            is_variation: snapshot.is_variation,
            overrides: snapshot.overrides,
        },
        budget.report(source.len(), 0),
    ))
}

/// Decode one `TST.TableStylePresetArchive` into a borrowed discovery
/// projection.
pub fn decode_table_style_preset(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableStylePresetSnapshot<'_>, DecodeError> {
    Ok(decode_table_style_preset_with_report(source, options)?.0)
}

/// Decode one `TST.TableStylePresetArchive` and return strict consumption.
pub fn decode_table_style_preset_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableStylePresetSnapshot<'_>, DecodeReport), DecodeError> {
    ensure_input(source, options)?;
    let mut budget = Budget::new(options);
    let style_network_identifier = parse_table_style_preset(source, 1, &mut budget)?;
    Ok((
        TableStylePresetSnapshot {
            source,
            style_network_identifier,
        },
        budget.report(source.len(), 0),
    ))
}

/// Decode one `TST.TableStyleNetworkArchive` into a borrowed discovery
/// projection.
pub fn decode_table_style_network(
    source: &[u8],
    options: DecodeOptions,
) -> Result<TableStyleNetworkSnapshot<'_>, DecodeError> {
    Ok(decode_table_style_network_with_report(source, options)?.0)
}

/// Decode one `TST.TableStyleNetworkArchive` and return strict consumption.
pub fn decode_table_style_network_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(TableStyleNetworkSnapshot<'_>, DecodeReport), DecodeError> {
    ensure_input(source, options)?;
    let mut budget = Budget::new(options);
    let table_style_identifier = parse_table_style_network(source, 1, &mut budget)?;
    Ok((
        TableStyleNetworkSnapshot {
            source,
            table_style_identifier,
        },
        budget.report(source.len(), 0),
    ))
}

/// Resolve direct TableStyle overrides through a bounded parent chain.
pub fn resolve_table_style_appearance(
    nodes: &[TableStyleNode<'_>],
    first_identifier: u64,
    options: DecodeOptions,
) -> Result<AppearanceSnapshot, DecodeError> {
    if nodes.len() > options.max_styles {
        return Err(DecodeError::limit(DecodeLimit::Styles {
            observed: nodes.len(),
            maximum: options.max_styles,
        }));
    }
    let mut budget = Budget::new(options);
    let duplicate_scan_work = nodes
        .len()
        .checked_mul(nodes.len())
        .ok_or_else(|| DecodeError::invalid("style node scan overflow"))?;
    budget.charge(duplicate_scan_work, 1)?;
    for (index, node) in nodes.iter().enumerate() {
        if nodes[..index]
            .iter()
            .any(|previous| previous.identifier == node.identifier)
        {
            return Err(DecodeError::invalid(
                "duplicate table style node identifier",
            ));
        }
    }
    let mut seen = [0u64; 64];
    let mut seen_len = 0usize;
    let mut current = Some(first_identifier);
    let mut result = AppearanceOverrides::default();
    let mut depth = 1;
    while depth <= options.recursion_limit {
        let Some(identifier) = current else { break };
        if seen[..seen_len].contains(&identifier) {
            return Err(DecodeError::invalid("table style inheritance cycle"));
        }
        if seen_len == seen.len() {
            return Err(DecodeError::limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: options.recursion_limit,
            }));
        }
        seen[seen_len] = identifier;
        seen_len += 1;
        let node = nodes
            .iter()
            .find(|node| node.identifier == identifier)
            .ok_or_else(|| DecodeError::invalid("table style parent is missing"))?;
        merge_overrides(&mut result, node.style.overrides);
        budget.charge_fields(1, depth)?;
        current = node.style.parent_identifier;
        depth = depth.saturating_add(1);
    }
    if current.is_some() {
        return Err(DecodeError::limit(DecodeLimit::Nesting {
            observed: options.recursion_limit.saturating_add(1),
            maximum: options.recursion_limit,
        }));
    }
    Ok(AppearanceSnapshot {
        row_banding: result.row_banding.unwrap_or(false),
        row_sizing: result.row_sizing.unwrap_or(false),
        body_horizontal: result.body_horizontal.unwrap_or(true),
        body_vertical: result.body_vertical.unwrap_or(true),
        header_columns_horizontal: result.header_columns_horizontal.unwrap_or(true),
        header_rows_vertical: result.header_rows_vertical.unwrap_or(true),
        footer_rows_vertical: result.footer_rows_vertical.unwrap_or(true),
    })
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Scan {
    pub(super) style_identifier: u64,
    pub(super) style_preset_identifier: Option<u64>,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
    nested_ref_bytes: usize,
}

impl Scan {
    pub(super) fn report(self, input_bytes: usize, output_bytes: usize) -> DecodeReport {
        DecodeReport {
            input_bytes,
            output_bytes,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: 0,
            retained_bytes: 0,
            scratch_bytes: 0,
        }
    }
    pub(super) fn nested_reference_bytes(self, new_len: usize) -> usize {
        self.nested_ref_bytes
            .saturating_sub(self.nested_ref_bytes.min(10))
            .saturating_add(new_len)
    }
}

pub(super) fn scan_model(
    source: &[u8],
    max_fields: usize,
    max_work: usize,
    max_depth: u32,
) -> Result<Scan, DecodeError> {
    let options = DecodeOptions::new(
        source.len(),
        usize::MAX,
        max_fields,
        max_work,
        max_depth,
        usize::MAX,
    );
    let mut budget = Budget::new(options);
    let mut style = None;
    let mut preset = None;
    let mut style_ref_bytes = 0usize;
    scan_fields(source, 1, &mut budget, |field, budget| {
        match field.number {
            MODEL_STYLE_FIELD => {
                if style.is_some() {
                    return Err(DecodeError::invalid("duplicate TableModel table_style"));
                }
                let payload = field.length()?;
                // Native producers may use a present zero style edge when
                // the style preset supplies the effective appearance. Keep
                // this compatibility exception local to the model field;
                // independent style-registry edges remain nonzero.
                let reference = parse_model_style_reference(payload, 2, budget)?;
                style_ref_bytes = payload.len();
                style = Some(reference);
            },
            MODEL_STYLE_PRESET_FIELD => {
                if preset.is_some() {
                    return Err(DecodeError::invalid(
                        "duplicate TableModel table_style_preset",
                    ));
                }
                let payload = field.length()?;
                preset = Some(parse_reference(payload, 2, budget)?);
            },
            _ => {},
        }
        Ok(())
    })?;
    let style_identifier =
        style.ok_or_else(|| DecodeError::invalid("missing TableModel table_style"))?;
    Ok(Scan {
        style_identifier,
        style_preset_identifier: preset,
        fields: budget.fields,
        work_bytes: budget.work,
        max_depth: budget.max_depth,
        nested_ref_bytes: style_ref_bytes,
    })
}

fn parse_table_style_preset(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<u64>, DecodeError> {
    let mut seen = [false; 4];
    let mut style_network_identifier = None;
    scan_fields(source, depth, budget, |field, budget| {
        let slot = match field.number {
            STYLE_PRESET_INDEX_FIELD => Some(STYLE_PRESET_INDEX_FIELD as usize),
            STYLE_PRESET_IMAGE_FIELD => Some(STYLE_PRESET_IMAGE_FIELD as usize),
            STYLE_PRESET_NETWORK_FIELD => Some(STYLE_PRESET_NETWORK_FIELD as usize),
            _ => None,
        };
        let Some(slot) = slot else {
            return Ok(());
        };
        if seen[slot] {
            return Err(DecodeError::invalid(
                "duplicate TableStylePreset known field",
            ));
        }
        seen[slot] = true;
        match field.number {
            STYLE_PRESET_INDEX_FIELD => {
                let value = canonical_value(field)?;
                if value > i32::MAX as u64 && value < 0xffff_ffff_8000_0000 {
                    return Err(DecodeError::invalid(
                        "TableStylePreset index is out of int32 range",
                    ));
                }
            },
            STYLE_PRESET_IMAGE_FIELD => {
                let _ = parse_reference(field.length()?, depth.saturating_add(1), budget)?;
            },
            STYLE_PRESET_NETWORK_FIELD => {
                style_network_identifier = Some(parse_reference(
                    field.length()?,
                    depth.saturating_add(1),
                    budget,
                )?);
            },
            _ => unreachable!("TableStylePreset known field was not classified"),
        }
        Ok(())
    })?;
    Ok(style_network_identifier)
}

fn parse_table_style_network(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<u64, DecodeError> {
    let mut seen = [false; 36];
    let mut table_style_identifier = None;
    scan_fields(source, depth, budget, |field, budget| {
        let is_reference = matches!(
            field.number,
            STYLE_NETWORK_BODY_TEXT_FIELD
                | STYLE_NETWORK_HEADER_ROW_TEXT_FIELD
                | STYLE_NETWORK_HEADER_COLUMN_TEXT_FIELD
                | STYLE_NETWORK_FOOTER_ROW_TEXT_FIELD
                | STYLE_NETWORK_BODY_CELL_FIELD
                | STYLE_NETWORK_HEADER_ROW_FIELD
                | STYLE_NETWORK_HEADER_COLUMN_FIELD
                | STYLE_NETWORK_FOOTER_ROW_FIELD
                | STYLE_NETWORK_TABLE_STYLE_FIELD
                | STYLE_NETWORK_TABLE_NAME_FIELD
                | STYLE_NETWORK_TABLE_NAME_SHAPE_FIELD
                | STYLE_NETWORK_CATEGORY_LEVEL_1_TEXT_FIELD..=STYLE_NETWORK_CATEGORY_LEVEL_5_TEXT_FIELD
                | STYLE_NETWORK_CATEGORY_LEVEL_1_STYLE_FIELD..=STYLE_NETWORK_CATEGORY_LEVEL_5_STYLE_FIELD
                | STYLE_NETWORK_LABEL_LEVEL_1_TEXT_FIELD..=STYLE_NETWORK_LABEL_LEVEL_5_TEXT_FIELD
                | STYLE_NETWORK_LABEL_LEVEL_1_STYLE_FIELD..=STYLE_NETWORK_LABEL_LEVEL_5_STYLE_FIELD
                | STYLE_NETWORK_PIVOT_BODY_SUMMARY_ROW_FIELD
                | STYLE_NETWORK_PIVOT_BODY_SUMMARY_COLUMN_FIELD
                | STYLE_NETWORK_PIVOT_HEADER_COLUMN_SUMMARY_FIELD
        );
        if is_reference {
            let slot = field.number as usize;
            if seen[slot] {
                return Err(DecodeError::invalid(
                    "duplicate TableStyleNetwork reference field",
                ));
            }
            seen[slot] = true;
            let identifier = parse_reference(field.length()?, depth.saturating_add(1), budget)?;
            if field.number == STYLE_NETWORK_TABLE_STYLE_FIELD {
                table_style_identifier = Some(identifier);
            }
            return Ok(());
        }
        if field.number == STYLE_NETWORK_PRESET_ID_FIELD {
            let slot = STYLE_NETWORK_PRESET_ID_FIELD as usize;
            if seen[slot] {
                return Err(DecodeError::invalid(
                    "duplicate TableStyleNetwork preset_id",
                ));
            }
            seen[slot] = true;
            let _ = u32::try_from(canonical_value(field)?)
                .map_err(|_| DecodeError::invalid("TableStyleNetwork preset_id is out of range"))?;
        }
        Ok(())
    })?;
    for present in seen
        .iter()
        .skip(STYLE_NETWORK_BODY_TEXT_FIELD as usize)
        .take(STYLE_NETWORK_TABLE_STYLE_FIELD as usize)
    {
        if !*present {
            return Err(DecodeError::invalid(
                "TableStyleNetwork required reference is missing",
            ));
        }
    }
    table_style_identifier
        .ok_or_else(|| DecodeError::invalid("TableStyleNetwork table_style reference is missing"))
}

#[derive(Debug, Clone, Copy)]
pub(super) struct StyleParsed<'source> {
    pub(super) style_identifier: Option<&'source str>,
    pub(super) parent_identifier: Option<u64>,
    pub(super) stylesheet_identifier: Option<u64>,
    pub(super) is_variation: bool,
    pub(super) overrides: AppearanceOverrides,
}

fn parse_table_style<'source>(
    source: &'source [u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<StyleParsed<'source>, DecodeError> {
    let mut super_payload = None;
    let mut properties_payload = None;
    let mut override_count = None;
    scan_fields(source, depth, budget, |field, _budget| {
        match field.number {
            STYLE_SUPER_FIELD => {
                if super_payload.is_some() {
                    return Err(DecodeError::invalid("duplicate TableStyle super"));
                }
                super_payload = Some(field.length()?);
            },
            STYLE_OVERRIDE_COUNT_FIELD => {
                if field.wire != 0 {
                    return Err(DecodeError::invalid("TableStyle override_count wire"));
                }
                if override_count.is_some() {
                    return Err(DecodeError::invalid("duplicate TableStyle override_count"));
                }
                override_count = Some(canonical_value(field)?);
            },
            STYLE_PROPERTIES_FIELD => {
                if properties_payload.is_some() {
                    return Err(DecodeError::invalid(
                        "duplicate TableStyle table_properties",
                    ));
                }
                properties_payload = Some(field.length()?);
            },
            _ => {},
        }
        Ok(())
    })?;
    let super_payload =
        super_payload.ok_or_else(|| DecodeError::invalid("missing TableStyle super"))?;
    let (style_identifier, parent_identifier, stylesheet_identifier, is_variation) =
        parse_style_super(super_payload, depth.saturating_add(1), budget)?;
    let overrides = properties_payload.map_or(Ok(AppearanceOverrides::default()), |payload| {
        parse_properties(payload, depth.saturating_add(1), budget)
    })?;
    Ok(StyleParsed {
        style_identifier,
        parent_identifier,
        stylesheet_identifier,
        is_variation,
        overrides,
    })
}

fn parse_style_super<'source>(
    source: &'source [u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(Option<&'source str>, Option<u64>, Option<u64>, bool), DecodeError> {
    let mut name = None;
    let mut identifier = None;
    let mut parent = None;
    let mut stylesheet = None;
    let mut variation = None;
    scan_fields(source, depth, budget, |field, budget| {
        match field.number {
            STYLE_NAME_FIELD => {
                if name.is_some() {
                    return Err(DecodeError::invalid("duplicate StyleArchive name"));
                }
                name = Some(
                    std::str::from_utf8(field.bytes()?)
                        .map_err(|_| DecodeError::invalid("invalid StyleArchive name"))?,
                );
            },
            STYLE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::invalid(
                        "duplicate StyleArchive style_identifier",
                    ));
                }
                identifier =
                    Some(std::str::from_utf8(field.bytes()?).map_err(|_| {
                        DecodeError::invalid("invalid StyleArchive style identifier")
                    })?);
            },
            STYLE_PARENT_FIELD => {
                if parent.is_some() {
                    return Err(DecodeError::invalid("duplicate StyleArchive parent"));
                }
                parent = Some(parse_reference(
                    field.length()?,
                    depth.saturating_add(1),
                    budget,
                )?);
            },
            STYLE_VARIATION_FIELD => {
                if field.wire != 0 {
                    return Err(DecodeError::invalid("StyleArchive is_variation wire"));
                }
                if variation.is_some() {
                    return Err(DecodeError::invalid("duplicate StyleArchive is_variation"));
                }
                variation = Some(canonical_bool(field)?);
            },
            STYLE_STYLESHEET_FIELD => {
                if stylesheet.is_some() {
                    return Err(DecodeError::invalid("duplicate StyleArchive stylesheet"));
                }
                stylesheet = Some(parse_reference(
                    field.length()?,
                    depth.saturating_add(1),
                    budget,
                )?);
            },
            _ => {},
        }
        Ok(())
    })?;
    Ok((identifier, parent, stylesheet, variation.unwrap_or(false)))
}

fn parse_properties(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<AppearanceOverrides, DecodeError> {
    let mut current = [None; 7];
    let mut legacy = [None; 7];
    scan_fields(source, depth, budget, |field, _budget| {
        let (slot, is_legacy) = match field.number {
            PROPERTIES_BANDED_ROWS_FIELD => (0, false),
            PROPERTIES_AUTO_RESIZE_FIELD => (1, false),
            PROPERTIES_BODY_HORIZONTAL_FIELD => (2, false),
            PROPERTIES_BODY_VERTICAL_FIELD => (3, false),
            PROPERTIES_HEADER_COLUMN_FIELD => (4, false),
            PROPERTIES_LEGACY_HEADER_COLUMN_FIELD => (4, true),
            PROPERTIES_HEADER_ROW_FIELD => (5, false),
            PROPERTIES_LEGACY_HEADER_ROW_FIELD => (5, true),
            PROPERTIES_FOOTER_ROW_FIELD => (6, false),
            PROPERTIES_LEGACY_FOOTER_ROW_FIELD => (6, true),
            _ => return Ok(()),
        };
        let value = canonical_bool(field)?;
        let target = if is_legacy {
            &mut legacy[slot]
        } else {
            &mut current[slot]
        };
        if target.replace(value).is_some() {
            return Err(DecodeError::invalid("duplicate appearance override"));
        }
        Ok(())
    })?;
    let mut values = [None; 7];
    for slot in 0..7 {
        if let (Some(old), Some(new)) = (legacy[slot], current[slot]) {
            if old != new {
                return Err(DecodeError::invalid(
                    "conflicting legacy and modern appearance override",
                ));
            }
        }
        values[slot] = current[slot].or(legacy[slot]);
    }
    Ok(AppearanceOverrides {
        row_banding: values[0],
        row_sizing: values[1],
        body_horizontal: values[2],
        body_vertical: values[3],
        header_columns_horizontal: values[4],
        header_rows_vertical: values[5],
        footer_rows_vertical: values[6],
    })
}

fn merge_overrides(target: &mut AppearanceOverrides, source: AppearanceOverrides) {
    if target.row_banding.is_none() {
        target.row_banding = source.row_banding;
    }
    if target.row_sizing.is_none() {
        target.row_sizing = source.row_sizing;
    }
    if target.body_horizontal.is_none() {
        target.body_horizontal = source.body_horizontal;
    }
    if target.body_vertical.is_none() {
        target.body_vertical = source.body_vertical;
    }
    if target.header_columns_horizontal.is_none() {
        target.header_columns_horizontal = source.header_columns_horizontal;
    }
    if target.header_rows_vertical.is_none() {
        target.header_rows_vertical = source.header_rows_vertical;
    }
    if target.footer_rows_vertical.is_none() {
        target.footer_rows_vertical = source.footer_rows_vertical;
    }
}
