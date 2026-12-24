use super::{
    BOUNDARY_CHARACTER_INDEX_FIELD, BOUNDARY_OBJECT_FIELD, Budget, DecodeError, DecodeOptions,
    FOOTNOTE_KIND, FootnoteGraphWrite, NonZeroU64, RawField, STORAGE_ATTACHMENT_TABLE_FIELD,
    STORAGE_DROP_CAP_FIELD, STORAGE_IN_DOCUMENT_FIELD, STORAGE_KIND_FIELD, STORAGE_LANGUAGE_FIELD,
    STORAGE_LIST_STYLE_FIELD, STORAGE_PARA_BIDI_FIELD, STORAGE_PARA_DATA_FIELD,
    STORAGE_PARA_STARTS_FIELD, STORAGE_PARA_STYLE_FIELD, STORAGE_STYLESHEET_FIELD,
    STORAGE_TEXT_FIELD, TABLE_ENTRIES_FIELD, parse_field, parse_reference,
};

pub(super) fn verify_storage_payload(
    source: &[u8],
    expected_text: &[u8],
    write: FootnoteGraphWrite<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let mut budget = Budget::new(source, options);
    let mut remaining = source;
    let mut saw_kind = false;
    let mut saw_stylesheet = false;
    let mut saw_text = false;
    let mut saw_para_style = false;
    let mut saw_para_data = false;
    let mut saw_list_style = false;
    let mut saw_attachment = false;
    let mut saw_in_document = false;
    let mut saw_para_starts = false;
    let mut saw_language = false;
    let mut saw_para_bidi = false;
    let mut saw_drop_cap = false;
    while let Some(field) = parse_field(&mut remaining, 1, &mut budget)? {
        match field.number {
            STORAGE_KIND_FIELD => {
                reject_duplicate(&mut saw_kind, "TSWP.StorageArchive.kind")?;
                require_canonical_varint(&field, FOOTNOTE_KIND, "TSWP.StorageArchive.kind")?;
            },
            STORAGE_STYLESHEET_FIELD => {
                reject_duplicate(&mut saw_stylesheet, "TSWP.StorageArchive.style_sheet")?;
                let payload = require_length_delimited(&field, "TSWP.StorageArchive.style_sheet")?;
                let identifier = parse_reference(payload, 2, &mut budget)?;
                if write.stylesheet_identifier() != Some(identifier) {
                    return Err(DecodeError::candidate());
                }
            },
            STORAGE_TEXT_FIELD => {
                reject_duplicate(&mut saw_text, "TSWP.StorageArchive.text")?;
                let payload = require_length_delimited(&field, "TSWP.StorageArchive.text")?;
                if payload != expected_text {
                    return Err(DecodeError::candidate());
                }
            },
            STORAGE_PARA_STYLE_FIELD => {
                reject_duplicate(&mut saw_para_style, "TSWP.StorageArchive.table_para_style")?;
                parse_object_attribute_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_para_style")?,
                    write.paragraph_style_identifier(),
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_PARA_DATA_FIELD => {
                reject_duplicate(&mut saw_para_data, "TSWP.StorageArchive.table_para_data")?;
                parse_para_data_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_para_data")?,
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_LIST_STYLE_FIELD => {
                reject_duplicate(&mut saw_list_style, "TSWP.StorageArchive.table_list_style")?;
                parse_object_attribute_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_list_style")?,
                    write.list_style_identifier(),
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_ATTACHMENT_TABLE_FIELD => {
                reject_duplicate(&mut saw_attachment, "TSWP.StorageArchive.table_attachment")?;
                parse_object_attribute_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_attachment")?,
                    Some(write.marker_identifier()),
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_IN_DOCUMENT_FIELD => {
                reject_duplicate(&mut saw_in_document, "TSWP.StorageArchive.in_document")?;
                require_canonical_varint(&field, 1, "TSWP.StorageArchive.in_document")?;
            },
            STORAGE_PARA_STARTS_FIELD => {
                reject_duplicate(
                    &mut saw_para_starts,
                    "TSWP.StorageArchive.table_para_starts",
                )?;
                parse_para_data_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_para_starts")?,
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_LANGUAGE_FIELD => {
                reject_duplicate(&mut saw_language, "TSWP.StorageArchive.table_language")?;
                let expected = write.language().ok_or_else(DecodeError::candidate)?;
                parse_language_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_language")?,
                    expected.as_bytes(),
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_PARA_BIDI_FIELD => {
                reject_duplicate(&mut saw_para_bidi, "TSWP.StorageArchive.table_para_bidi")?;
                parse_para_data_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_para_bidi")?,
                    2,
                    &mut budget,
                )?;
            },
            STORAGE_DROP_CAP_FIELD => {
                reject_duplicate(
                    &mut saw_drop_cap,
                    "TSWP.StorageArchive.table_drop_cap_style",
                )?;
                parse_object_attribute_table(
                    require_length_delimited(&field, "TSWP.StorageArchive.table_drop_cap_style")?,
                    None,
                    2,
                    &mut budget,
                )?;
            },
            _ => {
                return Err(DecodeError::invalid(
                    "canonical storage contains an unknown field",
                ));
            },
        }
    }
    if !saw_kind
        || !saw_text
        || !saw_para_style
        || !saw_para_data
        || !saw_list_style
        || !saw_attachment
        || !saw_in_document
        || !saw_para_starts
        || !saw_para_bidi
        || !saw_drop_cap
    {
        return Err(DecodeError::candidate());
    }
    if saw_stylesheet != write.stylesheet_identifier().is_some()
        || saw_language != write.language().is_some()
    {
        return Err(DecodeError::candidate());
    }
    Ok(())
}

fn reject_duplicate(seen: &mut bool, field: &'static str) -> Result<(), DecodeError> {
    if *seen {
        return Err(DecodeError::duplicate(field));
    }
    *seen = true;
    Ok(())
}

fn require_canonical_varint(
    field: &RawField<'_>,
    expected: u64,
    label: &'static str,
) -> Result<(), DecodeError> {
    if field.wire != 0 || !field.canonical_value || field.value != Some(expected) {
        return Err(DecodeError::invalid(label));
    }
    Ok(())
}

fn require_length_delimited<'source>(
    field: &RawField<'source>,
    label: &'static str,
) -> Result<&'source [u8], DecodeError> {
    if field.wire != 2 {
        return Err(DecodeError::invalid(label));
    }
    field.payload.ok_or_else(DecodeError::candidate)
}

fn parse_object_attribute_table(
    source: &[u8],
    expected_object: Option<NonZeroU64>,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut entry_seen = false;
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        if field.number != TABLE_ENTRIES_FIELD {
            return Err(DecodeError::invalid(
                "canonical object attribute table contains an unknown field",
            ));
        }
        reject_duplicate(&mut entry_seen, "TSWP.ObjectAttributeTable.entries")?;
        let payload = require_length_delimited(&field, "TSWP.ObjectAttributeTable.entries")?;
        parse_object_attribute(payload, expected_object, depth.saturating_add(1), budget)?;
    }
    if !entry_seen {
        return Err(DecodeError::missing("TSWP.ObjectAttributeTable.entries"));
    }
    Ok(())
}

fn parse_object_attribute(
    source: &[u8],
    expected_object: Option<NonZeroU64>,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut index_seen = false;
    let mut object_seen = false;
    let mut actual_object = None;
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        match field.number {
            BOUNDARY_CHARACTER_INDEX_FIELD => {
                reject_duplicate(
                    &mut index_seen,
                    "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
                )?;
                require_canonical_varint(
                    &field,
                    0,
                    "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
                )?;
            },
            BOUNDARY_OBJECT_FIELD => {
                reject_duplicate(
                    &mut object_seen,
                    "TSWP.ObjectAttributeTable.ObjectAttribute.object",
                )?;
                let payload = require_length_delimited(
                    &field,
                    "TSWP.ObjectAttributeTable.ObjectAttribute.object",
                )?;
                actual_object = Some(parse_reference(payload, depth.saturating_add(1), budget)?);
            },
            _ => {
                return Err(DecodeError::invalid(
                    "canonical object attribute contains an unknown field",
                ));
            },
        }
    }
    if !index_seen || actual_object != expected_object || object_seen != expected_object.is_some() {
        return Err(DecodeError::candidate());
    }
    Ok(())
}

fn parse_para_data_table(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut table_entry_seen = false;
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        if field.number != TABLE_ENTRIES_FIELD {
            return Err(DecodeError::invalid(
                "canonical para-data table contains an unknown field",
            ));
        }
        reject_duplicate(&mut table_entry_seen, "TSWP.ParaDataAttributeTable.entries")?;
        parse_para_data_entry(
            require_length_delimited(&field, "TSWP.ParaDataAttributeTable.entries")?,
            depth.saturating_add(1),
            budget,
        )?;
    }
    if !table_entry_seen {
        return Err(DecodeError::missing("TSWP.ParaDataAttributeTable.entries"));
    }
    Ok(())
}

fn parse_para_data_entry(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut seen = [false; 3];
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        let slot = match field.number {
            1 => 0,
            2 => 1,
            3 => 2,
            _ => {
                return Err(DecodeError::invalid(
                    "canonical para-data entry contains an unknown field",
                ));
            },
        };
        if seen[slot] {
            return Err(DecodeError::duplicate(
                "TSWP.ParaDataAttributeTable.ParaDataAttribute",
            ));
        }
        seen[slot] = true;
        require_canonical_varint(&field, 0, "TSWP.ParaDataAttributeTable.ParaDataAttribute")?;
    }
    if seen != [true, true, true] {
        return Err(DecodeError::candidate());
    }
    Ok(())
}

fn parse_language_table(
    source: &[u8],
    expected: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut table_entry_seen = false;
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        if field.number != TABLE_ENTRIES_FIELD {
            return Err(DecodeError::invalid(
                "canonical language table contains an unknown field",
            ));
        }
        reject_duplicate(&mut table_entry_seen, "TSWP.StringAttributeTable.entries")?;
        parse_language_entry(
            require_length_delimited(&field, "TSWP.StringAttributeTable.entries")?,
            expected,
            depth.saturating_add(1),
            budget,
        )?;
    }
    if !table_entry_seen {
        return Err(DecodeError::missing("TSWP.StringAttributeTable.entries"));
    }
    Ok(())
}

fn parse_language_entry(
    source: &[u8],
    expected: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut index_seen = false;
    let mut object_seen = false;
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        match field.number {
            1 => {
                reject_duplicate(
                    &mut index_seen,
                    "TSWP.StringAttributeTable.StringAttribute.character_index",
                )?;
                require_canonical_varint(
                    &field,
                    0,
                    "TSWP.StringAttributeTable.StringAttribute.character_index",
                )?;
            },
            2 => {
                reject_duplicate(
                    &mut object_seen,
                    "TSWP.StringAttributeTable.StringAttribute.object",
                )?;
                if require_length_delimited(
                    &field,
                    "TSWP.StringAttributeTable.StringAttribute.object",
                )? != expected
                {
                    return Err(DecodeError::candidate());
                }
            },
            _ => {
                return Err(DecodeError::invalid(
                    "canonical language entry contains an unknown field",
                ));
            },
        }
    }
    if !index_seen || !object_seen {
        return Err(DecodeError::candidate());
    }
    Ok(())
}
