//! Byte comparisons for rewritten ZIP members.

use crate::package::Entry;

/// Check the local record outside the CRC, sizes and compressed payload.
#[must_use]
#[doc(hidden)]
pub fn selected_local_record_preserved(source: &Entry, candidate: &Entry) -> bool {
    const CRC_AND_SIZES: std::ops::Range<usize> = 14..26;
    let left = source.raw_record().local_record();
    let right = candidate.raw_record().local_record();
    let (Some(left_header), Some(right_header)) = (
        zip_local_header_length(left),
        zip_local_header_length(right),
    ) else {
        return false;
    };
    if left_header != right_header
        || left[..CRC_AND_SIZES.start] != right[..CRC_AND_SIZES.start]
        || left[CRC_AND_SIZES.end..left_header] != right[CRC_AND_SIZES.end..right_header]
    {
        return false;
    }
    let Some(left_end) = left_header
        .checked_add(source.raw_record().compressed_data().len())
        .filter(|end| *end <= left.len())
    else {
        return false;
    };
    let Some(right_end) = right_header
        .checked_add(candidate.raw_record().compressed_data().len())
        .filter(|end| *end <= right.len())
    else {
        return false;
    };
    selected_local_suffix_preserved(
        source.metadata().local().flags(),
        &left[left_end..],
        &right[right_end..],
    )
}

/// Return the length of a complete local header, including its name and extra fields.
#[must_use]
#[doc(hidden)]
pub fn zip_local_header_length(record: &[u8]) -> Option<usize> {
    if record.get(..4)? != b"PK\x03\x04" {
        return None;
    }
    let name = usize::from(u16::from_le_bytes(record.get(26..28)?.try_into().ok()?));
    let extra = usize::from(u16::from_le_bytes(record.get(28..30)?.try_into().ok()?));
    30usize
        .checked_add(name)?
        .checked_add(extra)
        .filter(|length| *length <= record.len())
}

/// Check bytes after the payload, allowing updated CRC and sizes in a data descriptor.
#[must_use]
#[doc(hidden)]
pub fn selected_local_suffix_preserved(flags: u16, source: &[u8], candidate: &[u8]) -> bool {
    if flags & 0x0008 == 0 {
        return source == candidate;
    }
    let left_prefix = usize::from(source.starts_with(b"PK\x07\x08")) * 4;
    let right_prefix = usize::from(candidate.starts_with(b"PK\x07\x08")) * 4;
    left_prefix == right_prefix
        && source.len() == candidate.len()
        && source.len() >= left_prefix + 12
        && source[..left_prefix] == candidate[..right_prefix]
        && source[left_prefix + 12..] == candidate[right_prefix + 12..]
}

/// Check the central record outside the CRC, sizes and local header offset.
#[must_use]
#[doc(hidden)]
pub fn selected_central_record_preserved(source: &[u8], candidate: &[u8]) -> bool {
    const CRC_AND_SIZES: std::ops::Range<usize> = 16..28;
    const OFFSET: std::ops::Range<usize> = 42..46;
    source.len() == candidate.len()
        && source.len() >= OFFSET.end
        && source[..CRC_AND_SIZES.start] == candidate[..CRC_AND_SIZES.start]
        && source[CRC_AND_SIZES.end..OFFSET.start] == candidate[CRC_AND_SIZES.end..OFFSET.start]
        && source[OFFSET.end..] == candidate[OFFSET.end..]
}

#[cfg(test)]
mod tests {
    use soapberry_zip::office::StreamingArchiveWriter;

    use super::*;
    use crate::package::Catalog;

    #[test]
    fn header_rejects_truncated_extra_fields() {
        let mut header = [0; 30];
        header[..4].copy_from_slice(b"PK\x03\x04");
        header[28] = 1;
        assert_eq!(zip_local_header_length(&header), None);
    }

    #[test]
    fn descriptor_requires_matching_signature_and_trailer() {
        let mut signed = [0; 16];
        signed[..4].copy_from_slice(b"PK\x07\x08");
        assert!(!selected_local_suffix_preserved(8, &signed, &[0; 16]));
        assert!(!selected_local_suffix_preserved(
            8,
            &signed[..15],
            &signed[..15]
        ));
        let mut trailer = [0; 13];
        trailer[12] = 1;
        assert!(!selected_local_suffix_preserved(8, &trailer, &[0; 13]));
        assert!(selected_local_suffix_preserved(8, &[1; 12], &[0; 12]));
        assert!(!selected_local_suffix_preserved(0, &[1; 12], &[0; 12]));
    }

    #[test]
    fn central_record_rejects_changes_after_offset() {
        let mut record = [0; 47];
        record[16] = 1;
        record[42] = 2;
        assert!(selected_central_record_preserved(&record, &[0; 47]));
        record[46] = 3;
        assert!(!selected_central_record_preserved(&record, &[0; 47]));
    }

    #[test]
    fn local_record_rejects_changed_name() -> crate::Result<()> {
        let mut writer = StreamingArchiveWriter::new(Default::default());
        writer.write_stored("a", b"payload")?;
        writer.write_stored("b", b"payload")?;
        let catalog = Catalog::from_bytes(&writer.finish_to_bytes()?, Default::default())?;
        let entries = catalog.iter().collect::<Vec<_>>();
        assert!(selected_local_record_preserved(entries[0], entries[0]));
        assert!(!selected_local_record_preserved(entries[0], entries[1]));
        Ok(())
    }
}
