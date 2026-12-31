//! Check the original record spans against the new complete persist directory.
use litchi_ppt::{PersistPtrHolder, Record, RecordType as T, SourceLimits};

pub(super) fn assert_saved_prefix(before: &[u8], after: &[u8], current_user: &[u8]) {
    if before == after {
        return;
    }
    let limits = SourceLimits::default();
    let word = |field: &[u8]| u32::from_le_bytes(field[..4].try_into().unwrap()) as usize;
    let edit = word(&current_user[16..]);
    let directory = word(&after[edit + 20..]);
    let holder =
        PersistPtrHolder::parse(&Record::parse(after, directory, &limits).unwrap().0).unwrap();
    let mut offset = 0;
    while offset < before.len() {
        let (record, len) = Record::parse(before, offset, &limits).unwrap();
        let mut expected = before[offset..offset + len].to_vec();
        if !holder
            .slide_locations()
            .values()
            .any(|&at| at as usize == offset)
        {
            match record.record_type {
                T::ExternalOleObjectStg => expected[8..].fill(0),
                T::Document => clear_samples(&record, &mut expected[8..]),
                _ => {},
            }
        }
        assert!(
            after[offset..offset + len] == expected,
            "unexpected change to {:?} at {offset}",
            record.record_type
        );
        offset += len;
    }
}

fn clear_samples(record: &Record, payload: &mut [u8]) {
    let mut start = 0;
    // The generic reader leaves SoundCollection opaque.
    while start < record.data.len() {
        let (child, span) = Record::parse(&record.data, start, &SourceLimits::default()).unwrap();
        let end = start + span;
        match child.record_type {
            T::SoundData => payload[start + 8..end].fill(0),
            T::SoundCollection | T::Sound => clear_samples(&child, &mut payload[start + 8..end]),
            _ => {},
        }
        start = end;
    }
}
