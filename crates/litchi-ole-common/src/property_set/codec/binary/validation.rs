//! Section and stream structure validation and serialization.

use super::super::super::model::{
    CodePage, DEFAULT_CODEPAGE, DOCUMENT_SUMMARY_INFORMATION_FMTID, Guid, OpaqueDictionary,
    PID_CODEPAGE, PID_DICTIONARY, SUMMARY_INFORMATION_FMTID, Section, Stream, UNICODE_CODEPAGE,
    USER_DEFINED_PROPERTIES_FMTID, Value, align4_len, checked_add, checked_mul, checked_u32,
    invalid, try_clone_vec, try_hash_map_with_capacity, try_hash_set_with_capacity,
    try_vec_with_capacity, valid_named_property_identifier, valid_property_identifier,
};
use super::super::semantic::{MAX_PROPERTY_COUNT, validate_section};
use super::super::support::allocation;
use super::semantic::{
    append_typed_for_property, serialize_typed_for_property,
    serialize_typed_for_property_with_limit,
};
use super::wire::{
    ByteSink, ByteWriter, CountingWriter, ValueReader, ansi_text_end, append_ansi, append_bytes,
    append_u32, checked_range, decode_ansi_lossy, decode_utf16_lossy, encoded_ansi_len, pad4,
    read_guid, read_u16, read_u32, reserve_bytes, utf16_text_end,
};
use super::{Repairs, parse_typed_property_for_property};
use crate::leniency::{PropertyDefect, StreamDefect, StringDefect, ToleranceReport};
use litchi_cfb::OleError;
use litchi_cfb::consts::VT_I2;
use std::collections::HashMap;

const PROPERTY_SET_HEADER_SIZE: usize = 28;
const SECTION_DESCRIPTOR_SIZE: usize = 20;
const SECTION_HEADER_SIZE: usize = 8;
const PROPERTY_DESCRIPTOR_SIZE: usize = 8;

pub(super) fn parse_stream(data: &[u8]) -> Result<Stream, OleError> {
    parse_stream_with_mode(data, false)
}

pub(super) fn parse_non_simple_stream(data: &[u8]) -> Result<Stream, OleError> {
    parse_stream_with_mode(data, true)
}

fn parse_stream_with_mode(data: &[u8], allow_indirect: bool) -> Result<Stream, OleError> {
    // A stream of zeros is a placeholder that was never written; it holds
    // no property set rather than a corrupt one.
    if data.iter().all(|byte| *byte == 0) {
        return Ok(empty_stream(
            data.len(),
            Stream::VERSION_0,
            0,
            Guid::from_bytes([0; 16]),
        ));
    }
    if data.len() < PROPERTY_SET_HEADER_SIZE {
        return Err(invalid("Property Set stream is too short"));
    }
    if read_u16(data, 0, "byte order")? != 0xfffe {
        return Err(invalid("Property Set byte order must be 0xFFFE"));
    }
    let version = read_u16(data, 2, "version")?;
    if !matches!(version, Stream::VERSION_0 | Stream::VERSION_1) {
        return Err(invalid(format!(
            "Unsupported Property Set version {version}"
        )));
    }
    let system_identifier = read_u32(data, 4, "system identifier")?;
    let class_identifier = read_guid(data, 8, "class identifier")?;
    let section_count = usize::try_from(read_u32(data, 24, "section count")?)
        .map_err(|_conversion_error| invalid("Property Set section count is too large"))?;
    if section_count == 0 {
        // Some converters write a bare header that declares no section.
        return Ok(empty_stream(
            data.len(),
            version,
            system_identifier,
            class_identifier,
        ));
    }
    if data.len() < PROPERTY_SET_HEADER_SIZE + SECTION_DESCRIPTOR_SIZE {
        return Err(invalid("Property Set stream is too short"));
    }
    if !(1..=2).contains(&section_count) {
        return Err(invalid(format!(
            "Property Set section count {section_count} is outside 1..=2"
        )));
    }
    let descriptor_end = section_count
        .checked_mul(SECTION_DESCRIPTOR_SIZE)
        .and_then(|size| PROPERTY_SET_HEADER_SIZE.checked_add(size))
        .ok_or_else(|| invalid("Property Set descriptor table overflow"))?;
    checked_range(data, 0, descriptor_end, "descriptor table")?;

    let mut descriptors = try_vec_with_capacity(section_count, "property-set descriptors")?;
    let mut format_ids = try_hash_set_with_capacity(section_count, "property-set format IDs")?;
    let mut offsets = try_hash_set_with_capacity(section_count, "property-set offsets")?;
    for index in 0..section_count {
        let descriptor = checked_add(
            PROPERTY_SET_HEADER_SIZE,
            checked_mul(index, SECTION_DESCRIPTOR_SIZE, "section descriptor")?,
            "section descriptor",
        )?;
        let format_identifier = read_guid(data, descriptor, "section format identifier")?;
        let offset_field = checked_add(descriptor, 16, "section descriptor")?;
        let offset = usize::try_from(read_u32(data, offset_field, "section offset")?)
            .map_err(|_conversion_error| invalid("Property Set section offset is too large"))?;
        if offset < descriptor_end || offset % 4 != 0 || offset >= data.len() {
            return Err(invalid(format!(
                "Invalid Property Set section offset {offset}"
            )));
        }
        if !format_ids.insert(format_identifier) || !offsets.insert(offset) {
            return Err(invalid("Duplicate Property Set section descriptor"));
        }
        let size = usize::try_from(read_u32(data, offset, "section size")?)
            .map_err(|_conversion_error| invalid("Property Set section size is too large"))?;
        let end = offset.saturating_add(size);
        descriptors.push((format_identifier, offset, end));
    }

    let mut tolerance = ToleranceReport::default();
    repair_byte_swapped_format_identifiers(&mut descriptors, &mut tolerance);

    // The descriptor offsets, not the size fields, locate the sections: a
    // section's implied range ends at the next section's offset or at the
    // stream end. POI and LibreOffice read sections by offset; a size field
    // that overruns that range (padding-aware writers round it up) is
    // clamped to it and recorded. Offsets themselves
    // stay strictly validated above.
    let mut starts = try_vec_with_capacity(descriptors.len(), "property-set section ranges")?;
    starts.extend(descriptors.iter().map(|(_, start, _)| *start));
    starts.sort_unstable();
    let mut sections = try_vec_with_capacity(section_count, "property-set sections")?;
    for (index, (format_identifier, start, end)) in descriptors.into_iter().enumerate() {
        let index = u32::try_from(index).unwrap_or(u32::MAX);
        let implied_end = starts
            .iter()
            .copied()
            .find(|other| *other > start)
            .unwrap_or(data.len());
        let mut end = end;
        if end > implied_end {
            end = implied_end;
            tolerance.record(StreamDefect::SectionSizeMismatch, index);
        }
        let implied = &data[start..implied_end];
        let extent = section_extent(implied, end - start);
        if extent > end - start {
            // A size field that stops short of the section's own property
            // table or values is wrong; the offsets locate the values, as
            // LibreOffice reads them.
            tolerance.record(StreamDefect::SectionSizeShort, index);
        }
        sections.push(parse_section(
            &implied[..extent],
            format_identifier,
            version,
            allow_indirect,
            &mut tolerance,
        )?);
    }
    Ok(Stream {
        version,
        system_identifier,
        class_identifier,
        sections,
        tolerance,
    })
}

/// The standard FMTIDs a byte-swapped section identifier is read as.
const SWAPPABLE_FORMAT_IDENTIFIERS: [Guid; 3] = [
    SUMMARY_INFORMATION_FMTID,
    DOCUMENT_SUMMARY_INFORMATION_FMTID,
    USER_DEFINED_PROPERTIES_FMTID,
];

/// `guid` with its `Data1`, `Data2` and `Data3` fields byte-reversed: the
/// [MS-DTYP] 2.3.4.2 packet form read as if those fields were big-endian.
fn byte_swapped(guid: Guid) -> Guid {
    let bytes = guid.as_bytes();
    let mut swapped = *bytes;
    swapped[..4].reverse();
    swapped[4..6].reverse();
    swapped[6..8].reverse();
    Guid::from_bytes(swapped)
}

/// Reads a section whose FMTID is a standard metadata FMTID stored with
/// big-endian `Data1`..`Data3` fields as that standard FMTID, recorded as
/// [`StreamDefect::ByteSwappedFormatIdentifier`].
///
/// [MS-OLEPS] 2.21 stores FMTIDs in the [MS-DTYP] 2.3.4.2 little-endian
/// packet form; Macintosh Word 6 wrote the `SummaryInformation` FMTID in
/// its native byte order. The swapped value is no registered FMTID, so the
/// substitute is unambiguous. A stream that already holds the standard
/// FMTID keeps both sections as stored.
fn repair_byte_swapped_format_identifiers(
    descriptors: &mut [(Guid, usize, usize)],
    tolerance: &mut ToleranceReport,
) {
    for index in 0..descriptors.len() {
        let stored = descriptors[index].0;
        let Some(standard) = SWAPPABLE_FORMAT_IDENTIFIERS
            .into_iter()
            .find(|standard| byte_swapped(*standard) == stored)
        else {
            continue;
        };
        if descriptors.iter().any(|(other, _, _)| *other == standard) {
            continue;
        }
        descriptors[index].0 = standard;
        tolerance.record(
            StreamDefect::ByteSwappedFormatIdentifier,
            u32::try_from(index).unwrap_or(u32::MAX),
        );
    }
}

/// A parsed stream that holds no section, recorded as
/// [`StreamDefect::EmptyStream`].
fn empty_stream(
    length: usize,
    version: u16,
    system_identifier: u32,
    class_identifier: Guid,
) -> Stream {
    let mut tolerance = ToleranceReport::default();
    tolerance.record(
        StreamDefect::EmptyStream,
        u32::try_from(length).unwrap_or(u32::MAX),
    );
    Stream {
        version,
        system_identifier,
        class_identifier,
        sections: Vec::new(),
        tolerance,
    }
}

/// The byte length a section is parsed over: its declared size, or the
/// whole descriptor-implied range when the size ends before the property
/// table or a property offset that the implied range still holds.
fn section_extent(implied: &[u8], declared: usize) -> usize {
    let short = || -> Option<bool> {
        if declared < SECTION_HEADER_SIZE {
            return Some(true);
        }
        let count = usize::try_from(read_u32(implied, 4, "property count").ok()?).ok()?;
        let table_end = count
            .checked_mul(PROPERTY_DESCRIPTOR_SIZE)?
            .checked_add(SECTION_HEADER_SIZE)?;
        if table_end > implied.len() {
            return None;
        }
        if table_end > declared {
            return Some(true);
        }
        Some((0..count).any(|index| {
            let field = SECTION_HEADER_SIZE + index * PROPERTY_DESCRIPTOR_SIZE + 4;
            read_u32(implied, field, "property offset")
                .ok()
                .and_then(|offset| usize::try_from(offset).ok())
                .is_some_and(|offset| offset >= declared && offset < implied.len())
        }))
    };
    if short().unwrap_or(false) {
        implied.len()
    } else {
        declared
    }
}

pub(super) fn serialize_stream(stream: &Stream) -> Result<Vec<u8>, OleError> {
    let descriptor_end = validate_stream(stream)?;
    serialize_stream_impl(stream, descriptor_end, None)
}

pub(super) fn serialize_stream_with_limit(
    stream: &Stream,
    maximum: u64,
) -> Result<Vec<u8>, OleError> {
    let descriptor_end = validate_stream(stream)?;
    let expected = serialized_stream_len(stream, descriptor_end)?;
    ensure_limit(expected, maximum, "serialized Property Set stream")?;
    serialize_stream_impl(stream, descriptor_end, Some(maximum))
}

fn validate_stream(stream: &Stream) -> Result<usize, OleError> {
    if !matches!(stream.version, Stream::VERSION_0 | Stream::VERSION_1)
        || !(1..=2).contains(&stream.sections.len())
    {
        return Err(invalid(
            "Property Set must have version zero or one and one or two sections",
        ));
    }
    let mut ids = try_hash_set_with_capacity(stream.sections.len(), "property-set format IDs")?;
    for section in &stream.sections {
        if !ids.insert(section.format_identifier) {
            return Err(invalid("Duplicate section format identifier"));
        }
        validate_section(section, stream.version)?;
    }
    checked_add(
        PROPERTY_SET_HEADER_SIZE,
        checked_mul(
            stream.sections.len(),
            SECTION_DESCRIPTOR_SIZE,
            "Property Set descriptor table",
        )?,
        "Property Set descriptor table",
    )
}

fn serialize_stream_impl(
    stream: &Stream,
    descriptor_end: usize,
    maximum: Option<u64>,
) -> Result<Vec<u8>, OleError> {
    let mut sections = try_vec_with_capacity(stream.sections.len(), "serialized sections")?;
    for section in &stream.sections {
        sections.push(serialize_section(section, maximum)?);
    }
    let descriptor_size = align4_len(descriptor_end, "Property Set descriptor table")?;
    let mut offsets = try_vec_with_capacity(sections.len(), "section offsets")?;
    let mut cursor = descriptor_size;
    for section in &sections {
        offsets.push(cursor);
        cursor = align4_len(
            checked_add(cursor, section.len(), "Property Set size")?,
            "Property Set size",
        )?;
    }
    let mut out = ByteWriter::zeroed(cursor, maximum, "serialized Property Set stream")?;
    let bytes = out.as_mut_slice();
    bytes[0..2].copy_from_slice(&0xfffeu16.to_le_bytes());
    bytes[2..4].copy_from_slice(&stream.version.to_le_bytes());
    bytes[4..8].copy_from_slice(&stream.system_identifier.to_le_bytes());
    bytes[8..24].copy_from_slice(stream.class_identifier.as_bytes());
    bytes[24..28]
        .copy_from_slice(&checked_u32(stream.sections.len(), "section count")?.to_le_bytes());
    for (index, section) in stream.sections.iter().enumerate() {
        let base = checked_add(
            PROPERTY_SET_HEADER_SIZE,
            checked_mul(index, SECTION_DESCRIPTOR_SIZE, "section descriptor")?,
            "section descriptor",
        )?;
        bytes[base..base + 16].copy_from_slice(section.format_identifier.as_bytes());
        bytes[base + 16..base + 20]
            .copy_from_slice(&checked_u32(offsets[index], "Section offset")?.to_le_bytes());
    }
    for (index, section) in sections.iter().enumerate() {
        let start = offsets[index];
        let end = checked_add(start, section.len(), "Property Set section")?;
        bytes[start..end].copy_from_slice(section);
    }
    Ok(out.into_bytes())
}

fn serialization_order(section: &Section) -> Result<Vec<u32>, OleError> {
    let properties = &section.properties;
    let has_dictionary = !section.dictionary.is_empty() || section.opaque_dictionary.is_some();
    let mut order = try_clone_vec(&section.property_order, "property order")?;
    order
        .try_reserve(properties.len().saturating_add(1))
        .map_err(|source| allocation("property order", source))?;
    // Membership is tracked in a set, so building the order stays linear in
    // the property count.
    let mut present = try_hash_set_with_capacity(
        order.len().saturating_add(properties.len()),
        "property order set",
    )?;
    present.extend(order.iter().copied());
    if has_dictionary && present.insert(PID_DICTIONARY) {
        order.insert(0, PID_DICTIONARY);
    }
    for id in properties.keys() {
        if present.insert(*id) {
            order.push(*id);
        }
    }
    order.retain(|id| *id == PID_DICTIONARY && has_dictionary || properties.contains_key(id));
    let mut order_ids = try_hash_set_with_capacity(order.len(), "property order set")?;
    for identifier in order.iter().copied() {
        if !order_ids.insert(identifier) {
            return Err(invalid("Duplicate property order identifier"));
        }
    }
    Ok(order)
}

fn serialize_section(section: &Section, maximum: Option<u64>) -> Result<Vec<u8>, OleError> {
    let order = serialization_order(section)?;
    let table_end = checked_add(
        SECTION_HEADER_SIZE,
        checked_mul(
            order.len(),
            PROPERTY_DESCRIPTOR_SIZE,
            "property descriptor table",
        )?,
        "property descriptor table",
    )?;
    let mut values = try_vec_with_capacity(order.len(), "serialized property values")?;
    let codepage = section.codepage.unwrap_or(CodePage::WINDOWS_1252).id();
    for id in &order {
        values.push(if *id == PID_DICTIONARY {
            serialize_dictionary(section, codepage, maximum)?
        } else {
            let value = section
                .properties
                .get(id)
                .ok_or_else(|| invalid(format!("Property order references missing PID {id}")))?;
            match maximum {
                Some(maximum) => {
                    serialize_typed_for_property_with_limit(*id, value, codepage, maximum)?
                },
                None => serialize_typed_for_property(*id, value, codepage)?,
            }
        });
    }
    let table_size = align4_len(table_end, "property descriptor table")?;
    let mut offsets = try_vec_with_capacity(values.len(), "property offsets")?;
    let mut cursor = table_size;
    for value in &values {
        offsets.push(cursor);
        cursor = align4_len(
            checked_add(cursor, value.len(), "Property Set section size")?,
            "Property Set section size",
        )?;
    }
    let mut out = ByteWriter::zeroed(cursor, maximum, "serialized Property Set section")?;
    let bytes = out.as_mut_slice();
    bytes[4..8].copy_from_slice(&checked_u32(order.len(), "property count")?.to_le_bytes());
    for (index, id) in order.iter().enumerate() {
        let base = checked_add(
            SECTION_HEADER_SIZE,
            checked_mul(index, PROPERTY_DESCRIPTOR_SIZE, "property descriptor")?,
            "property descriptor",
        )?;
        bytes[base..base + 4].copy_from_slice(&id.to_le_bytes());
        bytes[base + 4..base + 8]
            .copy_from_slice(&checked_u32(offsets[index], "Property offset")?.to_le_bytes());
    }
    for (index, value) in values.iter().enumerate() {
        let start = offsets[index];
        let end = checked_add(start, value.len(), "Property Set value")?;
        bytes[start..end].copy_from_slice(value);
    }
    let section_len = checked_u32(bytes.len(), "Section length")?;
    bytes[0..4].copy_from_slice(&section_len.to_le_bytes());
    Ok(out.into_bytes())
}

fn append_dictionary<S: ByteSink + ?Sized>(
    out: &mut S,
    section: &Section,
    codepage: u16,
) -> Result<(), OleError> {
    let mut order = try_clone_vec(&section.dictionary_order, "dictionary order")?;
    order
        .try_reserve(section.dictionary.len())
        .map_err(|source| allocation("dictionary order", source))?;
    for id in section.dictionary.keys() {
        if !order.contains(id) {
            order.push(*id);
        }
    }
    order.retain(|id| section.dictionary.contains_key(id));
    let mut order_ids = try_hash_set_with_capacity(order.len(), "dictionary order set")?;
    for identifier in order.iter().copied() {
        order_ids.insert(identifier);
    }
    if order_ids.len() != order.len() {
        return Err(invalid("Duplicate dictionary order identifier"));
    }
    append_u32(
        out,
        checked_u32(order.len(), "dictionary entry count")?,
        "serialized property dictionary",
    )?;
    for id in order {
        let name = section
            .dictionary
            .get(&id)
            .ok_or_else(|| invalid(format!("Dictionary order references missing PID {id}")))?;
        append_u32(out, id, "serialized property dictionary")?;
        if codepage == UNICODE_CODEPAGE {
            let units = checked_add(name.encode_utf16().count(), 1, "Dictionary name length")?;
            let byte_len = checked_mul(units, 2, "Dictionary name length")?;
            append_u32(
                out,
                checked_u32(units, "Dictionary name length")?,
                "serialized property dictionary",
            )?;
            reserve_bytes(out, byte_len, "serialized property dictionary")?;
            for unit in name.encode_utf16() {
                append_bytes(out, &unit.to_le_bytes(), "serialized property dictionary")?;
            }
            append_bytes(out, &0u16.to_le_bytes(), "serialized property dictionary")?;
            pad4(out)?;
        } else {
            let byte_len = checked_add(
                encoded_ansi_len(name, codepage)?,
                1,
                "Dictionary name length",
            )?;
            append_u32(
                out,
                checked_u32(byte_len, "Dictionary name length")?,
                "serialized property dictionary",
            )?;
            reserve_bytes(out, byte_len, "serialized property dictionary")?;
            append_ansi(out, name, codepage, "serialized property dictionary")?;
            out.push_zero("serialized property dictionary")?;
        }
    }
    Ok(())
}

fn serialize_dictionary(
    section: &Section,
    codepage: u16,
    maximum: Option<u64>,
) -> Result<Vec<u8>, OleError> {
    let mut out = ByteWriter::new(4, maximum, "serialized property dictionary")?;
    if let Some(opaque) = &section.opaque_dictionary {
        append_bytes(&mut out, &opaque.bytes, "serialized property dictionary")?;
        return Ok(out.into_bytes());
    }
    append_dictionary(&mut out, section, codepage)?;
    Ok(out.into_bytes())
}

fn serialized_stream_len(stream: &Stream, descriptor_end: usize) -> Result<usize, OleError> {
    serialized_stream_layout_len(
        stream.sections.len(),
        descriptor_end,
        stream.sections.iter().map(serialized_section_len),
    )
}

fn serialized_section_len(section: &Section) -> Result<usize, OleError> {
    let order = serialization_order(section)?;
    let table_end = checked_add(
        SECTION_HEADER_SIZE,
        checked_mul(
            order.len(),
            PROPERTY_DESCRIPTOR_SIZE,
            "property descriptor table",
        )?,
        "property descriptor table",
    )?;
    let codepage = section.codepage.unwrap_or(CodePage::WINDOWS_1252).id();
    serialized_section_layout_len(
        order.len(),
        table_end,
        order.into_iter().map(|id| {
            if id == PID_DICTIONARY {
                serialized_dictionary_len(section, codepage)
            } else {
                let value = section.properties.get(&id).ok_or_else(|| {
                    invalid(format!("Property order references missing PID {id}"))
                })?;
                serialized_typed_for_property_len(id, value, codepage)
            }
        }),
    )
}

pub(super) fn serialized_stream_layout_len<I>(
    section_count: usize,
    descriptor_end: usize,
    section_lengths: I,
) -> Result<usize, OleError>
where
    I: IntoIterator<Item = Result<usize, OleError>>,
{
    checked_u32(section_count, "section count")?;
    let descriptor_size = align4_len(descriptor_end, "Property Set descriptor table")?;
    let mut cursor = descriptor_size;
    let mut seen = 0usize;
    for section_len in section_lengths {
        let section_len = section_len?;
        checked_u32(cursor, "Section offset")?;
        cursor = align4_len(
            checked_add(cursor, section_len, "Property Set size")?,
            "Property Set size",
        )?;
        seen = checked_add(seen, 1, "Property Set section count")?;
    }
    if seen != section_count {
        return Err(invalid("Property Set section length count mismatch"));
    }
    Ok(cursor)
}

pub(super) fn serialized_section_layout_len<I>(
    property_count: usize,
    table_end: usize,
    value_lengths: I,
) -> Result<usize, OleError>
where
    I: IntoIterator<Item = Result<usize, OleError>>,
{
    checked_u32(property_count, "property count")?;
    let mut cursor = align4_len(table_end, "property descriptor table")?;
    let mut seen = 0usize;
    for value_len in value_lengths {
        let value_len = value_len?;
        checked_u32(cursor, "Property offset")?;
        cursor = align4_len(
            checked_add(cursor, value_len, "Property Set section size")?,
            "Property Set section size",
        )?;
        seen = checked_add(seen, 1, "Property count")?;
    }
    if seen != property_count {
        return Err(invalid("Property value length count mismatch"));
    }
    checked_u32(cursor, "Section length")?;
    Ok(cursor)
}

fn serialized_dictionary_len(section: &Section, codepage: u16) -> Result<usize, OleError> {
    if let Some(opaque) = &section.opaque_dictionary {
        return Ok(opaque.bytes.len());
    }
    let mut out = CountingWriter::new();
    append_dictionary(&mut out, section, codepage)?;
    Ok(out.len())
}

fn serialized_typed_for_property_len(
    property_identifier: u32,
    value: &Value,
    codepage: u16,
) -> Result<usize, OleError> {
    let mut out = CountingWriter::new();
    append_typed_for_property(&mut out, property_identifier, value, codepage)?;
    Ok(out.len())
}

fn ensure_limit(observed: usize, maximum: u64, resource: &'static str) -> Result<(), OleError> {
    let observed = u64::try_from(observed).unwrap_or(u64::MAX);
    if observed > maximum {
        return Err(OleError::LimitExceeded {
            resource,
            observed,
            maximum,
        });
    }
    Ok(())
}

fn parse_section(
    data: &[u8],
    format_identifier: Guid,
    version: u16,
    allow_indirect: bool,
    tolerance: &mut ToleranceReport,
) -> Result<Section, OleError> {
    checked_range(data, 0, SECTION_HEADER_SIZE, "section header")?;
    // The caller derived this range from the section size field, clamped to
    // the section's descriptor-implied range.
    read_u32(data, 0, "section size")?;
    let property_count = usize::try_from(read_u32(data, 4, "property count")?)
        .map_err(|_conversion_error| invalid("Property count is too large"))?;
    // A count whose table does not fit the section is a grammar error, not
    // a resource limit: only a table that is really present can exceed the
    // safety ceiling.
    let table_end = property_count
        .checked_mul(PROPERTY_DESCRIPTOR_SIZE)
        .and_then(|size| SECTION_HEADER_SIZE.checked_add(size))
        .ok_or_else(|| invalid("Property table size overflow"))?;
    if table_end > data.len() {
        return Err(invalid("Property table exceeds its section"));
    }
    if property_count > MAX_PROPERTY_COUNT {
        return Err(property_count_limit(
            "property-set section properties",
            property_count,
        ));
    }

    let mut identifiers = try_hash_set_with_capacity(property_count, "property identifiers")?;
    let mut offsets = try_hash_set_with_capacity(property_count, "property offsets")?;
    let mut descriptors = try_vec_with_capacity(property_count, "property descriptors")?;
    for index in 0..property_count {
        let descriptor = checked_add(
            SECTION_HEADER_SIZE,
            checked_mul(index, PROPERTY_DESCRIPTOR_SIZE, "property descriptor")?,
            "property descriptor",
        )?;
        let identifier = read_u32(data, descriptor, "property identifier")?;
        if !valid_property_identifier(identifier) {
            return Err(invalid(format!(
                "Property identifier {identifier} is outside the Property Set range"
            )));
        }
        let offset_field = checked_add(descriptor, 4, "property descriptor")?;
        let offset = usize::try_from(read_u32(data, offset_field, "property offset")?)
            .map_err(|_conversion_error| invalid("Property offset is too large"))?;
        if offset < table_end || offset >= data.len() {
            return Err(invalid(format!("Invalid property offset {offset}")));
        }
        // [MS-OLEPS] 2.19 asks for offsets that are multiples of 4, but
        // Office itself places the property after a [MS-OSHARED] 2.3.3.1.10
        // VtVecUnalignedLpstr at the unpadded end of that vector, and
        // Macintosh Word 6 packs every value. The offset table locates each
        // value, so it is read where it points with nothing substituted and
        // nothing to record; bounds and uniqueness remain mandatory.
        if !identifiers.insert(identifier) {
            return Err(invalid(format!(
                "Duplicate property identifier {identifier}"
            )));
        }
        if !offsets.insert(offset) {
            return Err(invalid(format!("Duplicate property offset {offset}")));
        }
        descriptors.push((offset, identifier));
    }
    descriptors.sort_unstable();

    let property_slice = |identifier: u32| -> Result<Option<(usize, &[u8])>, OleError> {
        let Some(index) = descriptors.iter().position(|(_, id)| *id == identifier) else {
            return Ok(None);
        };
        let start = descriptors[index].0;
        let end = descriptors
            .get(index + 1)
            .map_or(data.len(), |(offset, _)| *offset);
        if end <= start {
            return Err(invalid("Property has an empty or inverted range"));
        }
        Ok(Some((start, &data[start..end])))
    };

    let (codepage, codepage_value) = match property_slice(PID_CODEPAGE)? {
        Some((offset, bytes)) => {
            if read_u16(bytes, 0, "codepage type")? != VT_I2
                || read_u16(bytes, 2, "codepage reserved field")? != 0
            {
                return Err(invalid("PID 1 must be a VT_I2 codepage"));
            }
            let (value, repairs) =
                parse_typed_property_for_property(bytes, DEFAULT_CODEPAGE, offset, PID_CODEPAGE)?;
            repairs.record(tolerance, PID_CODEPAGE);
            let Value::I2(signed) = value else {
                return Err(invalid("PID 1 must contain a VT_I2 codepage"));
            };
            let page = u16::from_ne_bytes(signed.to_ne_bytes());
            match CodePage::new(page) {
                Some(codepage) => (Some(codepage), Some(Value::I2(signed))),
                None => {
                    // MS-OLEPS 2.18 allows any Windows code page here, and
                    // Java/Linux producers write e.g. 28591 for Latin-1.
                    // Like LibreOffice (SfxOleTextEncoding::SetCodePage keeps
                    // its default on an unknown page), decode with the
                    // default used when PID 1 is absent, Windows-1252; the
                    // unrepresentable PID 1 is dropped from the model and
                    // the fallback recorded.
                    tolerance.record(StringDefect::UnsupportedCodePage, u32::from(page));
                    (None, None)
                },
            }
        },
        None => (None, None),
    };
    let effective_codepage = codepage.unwrap_or(CodePage::WINDOWS_1252).id();

    let mut opaque_dictionary = None;
    let (dictionary, dictionary_order) = match property_slice(PID_DICTIONARY)? {
        Some((offset, bytes)) => match parse_dictionary(bytes, effective_codepage, offset) {
            Ok((dictionary, order, repairs)) => {
                repairs.record(tolerance, PID_DICTIONARY);
                (dictionary, order)
            },
            // Producers that store a typed value under PID 0 are read as
            // POI reads them, without names, and the bytes are kept as they
            // are so a rewrite does not lose them. The safety limit is a
            // `LimitExceeded` error and stays fatal.
            Err(OleError::InvalidFormat(_)) => {
                opaque_dictionary = Some(OpaqueDictionary {
                    bytes: try_clone_vec(bytes, "opaque property dictionary")?,
                    codepage: codepage.unwrap_or(CodePage::WINDOWS_1252),
                });
                tolerance.record(PropertyDefect::OpaqueDictionary, PID_DICTIONARY);
                (HashMap::new(), Vec::new())
            },
            Err(error) => return Err(error),
        },
        None => (HashMap::new(), Vec::new()),
    };
    let mut properties =
        try_hash_map_with_capacity(property_count.saturating_sub(1), "property values")?;
    if let Some(value) = codepage_value {
        properties.insert(PID_CODEPAGE, value);
    }
    for (index, (start, identifier)) in descriptors.iter().enumerate() {
        if matches!(*identifier, PID_DICTIONARY | PID_CODEPAGE) {
            continue;
        }
        let end = descriptors
            .get(index + 1)
            .map_or(data.len(), |(offset, _)| *offset);
        let bytes = &data[*start..end];
        let parsed = if allow_indirect {
            super::parse_typed_property_for_non_simple_property(
                bytes,
                effective_codepage,
                *start,
                *identifier,
            )
        } else {
            parse_typed_property_for_property(bytes, effective_codepage, *start, *identifier)
        };
        match parsed {
            Ok((value, repairs)) => {
                repairs.record(tolerance, *identifier);
                properties.insert(*identifier, value);
            },
            // One malformed value no longer costs every other property in
            // the section: as POI resolves properties independently and Word
            // shows the readable ones, the property is dropped and recorded.
            // Only grammar failures degrade, and the per-value element-count
            // and nesting guards are grammar failures here: that value is
            // dropped and the stream becomes unrewritable. Allocation
            // failures propagate unchanged and stay fatal, as do the
            // section and dictionary ceilings checked above.
            Err(OleError::InvalidFormat(_)) => {
                tolerance.record(PropertyDefect::MalformedValue, *identifier);
            },
            Err(error) => return Err(error),
        }
    }
    let mut dictionary = dictionary;
    let mut dictionary_order = dictionary_order;
    // A dropped property's dictionary name would name nothing.
    dictionary.retain(|identifier, _| properties.contains_key(identifier));
    dictionary_order.retain(|identifier| dictionary.contains_key(identifier));
    let mut property_order = try_vec_with_capacity(descriptors.len(), "property order")?;
    property_order.extend(
        descriptors
            .iter()
            .map(|(_, identifier)| *identifier)
            // A PID 1 dropped by the code-page fallback, or a property
            // dropped as malformed, has no value.
            .filter(|identifier| {
                *identifier == PID_DICTIONARY || properties.contains_key(identifier)
            }),
    );
    let section = Section {
        format_identifier,
        codepage,
        dictionary,
        properties,
        property_order,
        dictionary_order,
        opaque_dictionary,
    };
    validate_section(&section, version)?;
    Ok(section)
}

/// The typed resource-limit error for a section or dictionary count above
/// [`MAX_PROPERTY_COUNT`]; unlike a grammar error it is never read past.
fn property_count_limit(resource: &'static str, observed: usize) -> OleError {
    OleError::LimitExceeded {
        resource,
        observed: u64::try_from(observed).unwrap_or(u64::MAX),
        maximum: u64::try_from(MAX_PROPERTY_COUNT).unwrap_or(u64::MAX),
    }
}

fn parse_dictionary(
    data: &[u8],
    codepage: u16,
    property_offset: usize,
) -> Result<(HashMap<u32, String>, Vec<u32>, Repairs), OleError> {
    let mut reader = ValueReader::new(data, property_offset);
    let count = usize::try_from(reader.read_u32("dictionary count")?)
        .map_err(|_conversion_error| invalid("Dictionary count is too large"))?;
    // As for the property table, a count the bytes cannot hold is a grammar
    // error before it is a resource limit.
    if count > reader.remaining_len() / 8 {
        return Err(invalid("Dictionary count exceeds its property range"));
    }
    if count > MAX_PROPERTY_COUNT {
        return Err(property_count_limit(
            "property-set dictionary entries",
            count,
        ));
    }
    let mut dictionary = try_hash_map_with_capacity(count, "property dictionary")?;
    let mut order = try_vec_with_capacity(count, "dictionary order")?;
    for _ in 0..count {
        let identifier = reader.read_u32("dictionary property identifier")?;
        if !valid_named_property_identifier(identifier) {
            return Err(invalid(format!(
                "Dictionary property identifier {identifier} is outside the normal range"
            )));
        }
        let length = usize::try_from(reader.read_u32("dictionary string length")?)
            .map_err(|_conversion_error| invalid("Dictionary string length is too large"))?;
        if length == 0 {
            return Err(invalid("Dictionary strings must include a terminator"));
        }
        // The declared length bounds the name and counts its terminator.
        // Like POI (`Section.readDictionary`) the name is read to that
        // length; a missing terminator is recorded, not rejected.
        let name = if codepage == UNICODE_CODEPAGE {
            let byte_len = length
                .checked_mul(2)
                .ok_or_else(|| invalid("Dictionary Unicode length overflow"))?;
            let raw = reader.take(byte_len, "dictionary Unicode string")?;
            let end = utf16_text_end(raw, &mut reader.repairs);
            let decoded = decode_utf16_lossy(
                &raw[..end],
                "dictionary Unicode string",
                &mut reader.repairs,
            )?;
            reader.align4(false, "dictionary Unicode padding")?;
            decoded
        } else {
            let raw = reader.take(length, "dictionary string")?;
            let end = ansi_text_end(raw, &mut reader.repairs);
            decode_ansi_lossy(
                &raw[..end],
                codepage,
                "dictionary string",
                &mut reader.repairs,
            )?
        };
        if dictionary.insert(identifier, name).is_some() {
            return Err(invalid(format!(
                "Duplicate dictionary property identifier {identifier}"
            )));
        }
        order.push(identifier);
    }
    reader.finish_padding();
    Ok((dictionary, order, reader.repairs))
}
