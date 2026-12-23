use super::{
    BOUNDARY_CHARACTER_INDEX_FIELD, BOUNDARY_OBJECT_FIELD, DecodeError, FOOTNOTE_KIND,
    FOOTNOTE_MARK_KIND, FOOTNOTE_REFERENCE_CUSTOM_MARK_FIELD, FOOTNOTE_REFERENCE_STORAGE_FIELD,
    FOOTNOTE_REFERENCE_SUPER_FIELD, FootnoteGraphWrite, NonZeroU64, REFERENCE_IDENTIFIER_FIELD,
    STORAGE_ATTACHMENT_TABLE_FIELD, STORAGE_DROP_CAP_FIELD, STORAGE_IN_DOCUMENT_FIELD,
    STORAGE_KIND_FIELD, STORAGE_LANGUAGE_FIELD, STORAGE_LIST_STYLE_FIELD, STORAGE_PARA_BIDI_FIELD,
    STORAGE_PARA_DATA_FIELD, STORAGE_PARA_STARTS_FIELD, STORAGE_PARA_STYLE_FIELD,
    STORAGE_STYLESHEET_FIELD, STORAGE_TEXT_FIELD, TABLE_ENTRIES_FIELD, TEXTUAL_KIND_FIELD,
};

pub(super) fn canonical_marker_payload() -> Vec<u8> {
    let mut output = Vec::new();
    append_field_varint(&mut output, TEXTUAL_KIND_FIELD, FOOTNOTE_MARK_KIND as u64);
    output
}

pub(super) fn canonical_reference_payload(
    storage_identifier: NonZeroU64,
    custom_mark: Option<&str>,
) -> Vec<u8> {
    let textual = canonical_textual_payload();
    let reference = canonical_reference(storage_identifier);
    let mut output = Vec::new();
    append_field_bytes(&mut output, FOOTNOTE_REFERENCE_SUPER_FIELD, &textual);
    append_field_bytes(&mut output, FOOTNOTE_REFERENCE_STORAGE_FIELD, &reference);
    if let Some(custom_mark) = custom_mark {
        append_field_bytes(
            &mut output,
            FOOTNOTE_REFERENCE_CUSTOM_MARK_FIELD,
            custom_mark.as_bytes(),
        );
    }
    output
}

fn canonical_textual_payload() -> Vec<u8> {
    let mut output = Vec::new();
    append_field_varint(&mut output, TEXTUAL_KIND_FIELD, FOOTNOTE_MARK_KIND as u64);
    output
}

pub(super) fn canonical_reference(identifier: NonZeroU64) -> Vec<u8> {
    let mut output = Vec::new();
    append_field_varint(&mut output, REFERENCE_IDENTIFIER_FIELD, identifier.get());
    output
}

fn canonical_reference_size(identifier: NonZeroU64) -> usize {
    canonical_varint_field_size(REFERENCE_IDENTIFIER_FIELD, identifier.get())
}

pub(super) fn canonical_reference_payload_size(
    storage_identifier: NonZeroU64,
    custom_mark: Option<&str>,
) -> Result<usize, DecodeError> {
    let mut size = 0usize;
    add_size(
        &mut size,
        canonical_bytes_field_size(FOOTNOTE_REFERENCE_SUPER_FIELD, canonical_textual_size())?,
    )?;
    add_size(
        &mut size,
        canonical_bytes_field_size(
            FOOTNOTE_REFERENCE_STORAGE_FIELD,
            canonical_reference_size(storage_identifier),
        )?,
    )?;
    if let Some(custom_mark) = custom_mark {
        add_size(
            &mut size,
            canonical_bytes_field_size(FOOTNOTE_REFERENCE_CUSTOM_MARK_FIELD, custom_mark.len())?,
        )?;
    }
    Ok(size)
}

fn canonical_textual_size() -> usize {
    canonical_varint_field_size(TEXTUAL_KIND_FIELD, FOOTNOTE_MARK_KIND as u64)
}

pub(super) fn canonical_marker_payload_size() -> usize {
    canonical_textual_size()
}

fn canonical_object_attribute_table_size(
    object_identifier: Option<NonZeroU64>,
) -> Result<usize, DecodeError> {
    let mut entry_size = canonical_varint_field_size(BOUNDARY_CHARACTER_INDEX_FIELD, 0);
    if let Some(identifier) = object_identifier {
        add_size(
            &mut entry_size,
            canonical_bytes_field_size(
                BOUNDARY_OBJECT_FIELD,
                canonical_reference_size(identifier),
            )?,
        )?;
    }
    canonical_bytes_field_size(TABLE_ENTRIES_FIELD, entry_size)
}

fn canonical_para_data_table_size() -> Result<usize, DecodeError> {
    let entry_size = canonical_varint_field_size(BOUNDARY_CHARACTER_INDEX_FIELD, 0)
        .checked_add(canonical_varint_field_size(2, 0))
        .and_then(|value| value.checked_add(canonical_varint_field_size(3, 0)))
        .ok_or_else(|| DecodeError::wire("para-data size overflow"))?;
    canonical_bytes_field_size(TABLE_ENTRIES_FIELD, entry_size)
}

fn canonical_language_table_size(language: &str) -> Result<usize, DecodeError> {
    let entry_size = canonical_varint_field_size(BOUNDARY_CHARACTER_INDEX_FIELD, 0)
        .checked_add(canonical_bytes_field_size(2, language.len())?)
        .ok_or_else(|| DecodeError::wire("language table size overflow"))?;
    canonical_bytes_field_size(TABLE_ENTRIES_FIELD, entry_size)
}

pub(super) fn canonical_storage_payload_size(
    text_len: usize,
    write: FootnoteGraphWrite<'_>,
) -> Result<usize, DecodeError> {
    let mut size = canonical_varint_field_size(STORAGE_KIND_FIELD, FOOTNOTE_KIND);
    if let Some(identifier) = write.stylesheet_identifier() {
        add_size(
            &mut size,
            canonical_bytes_field_size(
                STORAGE_STYLESHEET_FIELD,
                canonical_reference_size(identifier),
            )?,
        )?;
    }
    add_size(
        &mut size,
        canonical_bytes_field_size(STORAGE_TEXT_FIELD, text_len)?,
    )?;
    add_size(
        &mut size,
        canonical_bytes_field_size(
            STORAGE_PARA_STYLE_FIELD,
            canonical_object_attribute_table_size(write.paragraph_style_identifier())?,
        )?,
    )?;
    let para_data_size = canonical_para_data_table_size()?;
    add_size(
        &mut size,
        canonical_bytes_field_size(STORAGE_PARA_DATA_FIELD, para_data_size)?,
    )?;
    add_size(
        &mut size,
        canonical_bytes_field_size(
            STORAGE_LIST_STYLE_FIELD,
            canonical_object_attribute_table_size(write.list_style_identifier())?,
        )?,
    )?;
    add_size(
        &mut size,
        canonical_bytes_field_size(
            STORAGE_ATTACHMENT_TABLE_FIELD,
            canonical_object_attribute_table_size(Some(write.marker_identifier()))?,
        )?,
    )?;
    add_size(
        &mut size,
        canonical_varint_field_size(STORAGE_IN_DOCUMENT_FIELD, 1),
    )?;
    add_size(
        &mut size,
        canonical_bytes_field_size(STORAGE_PARA_STARTS_FIELD, para_data_size)?,
    )?;
    if let Some(language) = write.language() {
        add_size(
            &mut size,
            canonical_bytes_field_size(
                STORAGE_LANGUAGE_FIELD,
                canonical_language_table_size(language)?,
            )?,
        )?;
    }
    add_size(
        &mut size,
        canonical_bytes_field_size(STORAGE_PARA_BIDI_FIELD, para_data_size)?,
    )?;
    add_size(
        &mut size,
        canonical_bytes_field_size(
            STORAGE_DROP_CAP_FIELD,
            canonical_object_attribute_table_size(None)?,
        )?,
    )?;
    Ok(size)
}

fn canonical_entry_payload_size(
    character_index: u32,
    reference_identifier: NonZeroU64,
) -> Result<usize, DecodeError> {
    canonical_varint_field_size(BOUNDARY_CHARACTER_INDEX_FIELD, u64::from(character_index))
        .checked_add(canonical_bytes_field_size(
            BOUNDARY_OBJECT_FIELD,
            canonical_reference_size(reference_identifier),
        )?)
        .ok_or_else(|| DecodeError::wire("body footnote entry size overflow"))
}

pub(super) fn canonical_body_entry_payload_size(
    character_index: u32,
    reference_identifier: NonZeroU64,
) -> Result<usize, DecodeError> {
    canonical_bytes_field_size(
        TABLE_ENTRIES_FIELD,
        canonical_entry_payload_size(character_index, reference_identifier)?,
    )
}

fn canonical_varint_field_size(number: u32, value: u64) -> usize {
    varint_len(u64::from(number) << 3) + varint_len(value)
}

fn canonical_bytes_field_size(number: u32, payload_len: usize) -> Result<usize, DecodeError> {
    let payload_len_u64 = u64::try_from(payload_len)
        .map_err(|_| DecodeError::wire("length-delimited field size overflow"))?;
    varint_len((u64::from(number) << 3) | 2)
        .checked_add(varint_len(payload_len_u64))
        .and_then(|value| value.checked_add(payload_len))
        .ok_or_else(|| DecodeError::wire("length-delimited field size overflow"))
}

fn add_size(total: &mut usize, amount: usize) -> Result<(), DecodeError> {
    *total = total
        .checked_add(amount)
        .ok_or_else(|| DecodeError::wire("canonical payload size overflow"))?;
    Ok(())
}

pub(super) fn canonical_storage_payload(text: &[u8], write: FootnoteGraphWrite<'_>) -> Vec<u8> {
    let attachment_table = canonical_storage_marker_table(write.marker_identifier());

    let mut output = Vec::new();
    append_field_varint(&mut output, STORAGE_KIND_FIELD, FOOTNOTE_KIND);
    if let Some(stylesheet_identifier) = write.stylesheet_identifier() {
        let stylesheet = canonical_reference(stylesheet_identifier);
        append_field_bytes(&mut output, STORAGE_STYLESHEET_FIELD, &stylesheet);
    }
    append_field_bytes(&mut output, STORAGE_TEXT_FIELD, text);

    let paragraph_style = canonical_object_attribute_table(write.paragraph_style_identifier());
    append_field_bytes(&mut output, STORAGE_PARA_STYLE_FIELD, &paragraph_style);
    let para_data = canonical_para_data_table();
    append_field_bytes(&mut output, STORAGE_PARA_DATA_FIELD, &para_data);
    let list_style = canonical_object_attribute_table(write.list_style_identifier());
    append_field_bytes(&mut output, STORAGE_LIST_STYLE_FIELD, &list_style);
    append_field_bytes(
        &mut output,
        STORAGE_ATTACHMENT_TABLE_FIELD,
        &attachment_table,
    );
    append_field_varint(&mut output, STORAGE_IN_DOCUMENT_FIELD, 1);
    append_field_bytes(&mut output, STORAGE_PARA_STARTS_FIELD, &para_data);
    if let Some(language) = write.language() {
        let language_table = canonical_language_table(language);
        append_field_bytes(&mut output, STORAGE_LANGUAGE_FIELD, &language_table);
    }
    append_field_bytes(&mut output, STORAGE_PARA_BIDI_FIELD, &para_data);
    let drop_cap = canonical_object_attribute_table(None);
    append_field_bytes(&mut output, STORAGE_DROP_CAP_FIELD, &drop_cap);
    output
}

fn canonical_object_attribute_table(object_identifier: Option<NonZeroU64>) -> Vec<u8> {
    let mut entry = Vec::new();
    append_field_varint(&mut entry, BOUNDARY_CHARACTER_INDEX_FIELD, 0);
    if let Some(identifier) = object_identifier {
        let reference = canonical_reference(identifier);
        append_field_bytes(&mut entry, BOUNDARY_OBJECT_FIELD, &reference);
    }
    let mut output = Vec::new();
    append_field_bytes(&mut output, TABLE_ENTRIES_FIELD, &entry);
    output
}

fn canonical_para_data_table() -> Vec<u8> {
    let mut entry = Vec::new();
    append_field_varint(&mut entry, BOUNDARY_CHARACTER_INDEX_FIELD, 0);
    append_field_varint(&mut entry, 2, 0);
    append_field_varint(&mut entry, 3, 0);
    let mut output = Vec::new();
    append_field_bytes(&mut output, TABLE_ENTRIES_FIELD, &entry);
    output
}

fn canonical_language_table(language: &str) -> Vec<u8> {
    let mut entry = Vec::new();
    append_field_varint(&mut entry, BOUNDARY_CHARACTER_INDEX_FIELD, 0);
    append_field_bytes(&mut entry, 2, language.as_bytes());
    let mut output = Vec::new();
    append_field_bytes(&mut output, TABLE_ENTRIES_FIELD, &entry);
    output
}

fn canonical_storage_marker_table(marker_identifier: NonZeroU64) -> Vec<u8> {
    let marker_reference = canonical_reference(marker_identifier);
    let mut marker_entry = Vec::new();
    append_field_varint(&mut marker_entry, BOUNDARY_CHARACTER_INDEX_FIELD, 0);
    append_field_bytes(&mut marker_entry, BOUNDARY_OBJECT_FIELD, &marker_reference);
    let mut attachment_table = Vec::new();
    append_field_bytes(&mut attachment_table, TABLE_ENTRIES_FIELD, &marker_entry);
    attachment_table
}

pub(super) fn canonical_graph_field_count(write: FootnoteGraphWrite<'_>) -> usize {
    let reference_fields = 4usize + usize::from(write.custom_mark().is_some());
    let object_table_fields = |object_identifier: Option<NonZeroU64>| {
        2usize + usize::from(object_identifier.is_some()) * 2
    };
    let storage_fields = 1usize
        + usize::from(write.stylesheet_identifier().is_some()) * 2
        + 1
        + object_table_fields(write.paragraph_style_identifier())
        + 4
        + object_table_fields(write.list_style_identifier())
        + 4
        + 1
        + 4
        + usize::from(write.language().is_some()) * 3
        + 4
        + 2;
    let marker_fields = 1usize;
    let body_entry_fields = 4usize;
    reference_fields + storage_fields + marker_fields + body_entry_fields
}

pub(super) fn canonical_entry_payload(
    character_index: u32,
    reference_identifier: NonZeroU64,
) -> Vec<u8> {
    let reference = canonical_reference(reference_identifier);
    let mut payload = Vec::new();
    append_field_varint(
        &mut payload,
        BOUNDARY_CHARACTER_INDEX_FIELD,
        u64::from(character_index),
    );
    append_field_bytes(&mut payload, BOUNDARY_OBJECT_FIELD, &reference);
    payload
}

pub(super) fn canonical_body_entry_payload(
    character_index: u32,
    reference_identifier: NonZeroU64,
) -> Vec<u8> {
    let payload = canonical_entry_payload(character_index, reference_identifier);
    let mut output = Vec::new();
    append_field_bytes(&mut output, TABLE_ENTRIES_FIELD, &payload);
    output
}

pub(super) fn append_field_varint(output: &mut Vec<u8>, number: u32, value: u64) {
    put_varint(output, u64::from(number) << 3);
    put_varint(output, value);
}

pub(super) fn field_bytes_len(number: u32, payload_len: usize) -> Result<usize, DecodeError> {
    let payload_len = u64::try_from(payload_len)
        .map_err(|_| DecodeError::wire("length-delimited field size overflow"))?;
    varint_len((u64::from(number) << 3) | 2)
        .checked_add(varint_len(payload_len))
        .and_then(|value| value.checked_add(payload_len as usize))
        .ok_or_else(|| DecodeError::wire("length-delimited field size overflow"))
}

fn varint_len(mut value: u64) -> usize {
    let mut length = 1usize;
    while value >= 0x80 {
        value >>= 7;
        length += 1;
    }
    length
}

pub(super) fn append_field_bytes(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    put_varint(output, (u64::from(number) << 3) | 2);
    put_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

pub(super) fn put_varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
        value >>= 7;
        if value != 0 {
            byte |= 0x80;
        }
        output.push(byte);
        if value == 0 {
            return;
        }
    }
}
