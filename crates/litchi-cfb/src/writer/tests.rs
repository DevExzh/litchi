//! Integration tests for OLE writer
//!
//! These tests verify that the OLE writer can create valid OLE2 files
//! that can be read back by the OLE reader.

use super::super::file::OleFile;
use super::core::OleWriter;
use crate::OleFileLimits;
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};

static TEST_DIRECTORY_COUNTER: AtomicU64 = AtomicU64::new(0);

fn create_test_directory(label: &str) -> PathBuf {
    let id = TEST_DIRECTORY_COUNTER.fetch_add(1, Ordering::Relaxed);
    let path = std::env::temp_dir().join(format!("litchi-cfb-{label}-{}-{id}", std::process::id()));
    std::fs::create_dir(&path).unwrap();
    path
}

fn remove_test_directory(path: &Path) {
    std::fs::remove_dir(path).unwrap();
}

#[test]
fn test_write_simple_ole_file() {
    // Create a simple OLE file with one stream
    let mut writer = OleWriter::new();
    writer
        .create_stream(&["TestStream"], b"Hello, World!")
        .unwrap();

    // Write to memory buffer
    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    // Read it back
    let data = buffer.into_inner();
    assert!(data.len() >= 1536); // Minimum OLE file size

    // Verify magic bytes
    assert_eq!(&data[0..8], b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1");

    // Try to open with reader
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    // Verify we can read the stream back
    let stream_data = ole.open_stream(&["TestStream"]).unwrap();
    assert_eq!(stream_data, b"Hello, World!");
}

#[test]
fn test_directory_state_and_filetimes_round_trip_without_clock_access() {
    let mut writer = OleWriter::new();
    writer.set_root_state_bits(0x1020_3040);
    writer.set_root_modified_time(0x0123_4567_89AB_CDEF);
    writer.create_storage(&["Storage"]).unwrap();
    writer
        .set_storage_metadata(
            &["Storage"],
            0xA5A5_5A5A,
            0xFEDC_BA98_7654_3210,
            0x0123_4567_89AB_CDEF,
        )
        .unwrap();
    writer
        .create_stream(&["Storage", "Payload"], b"payload")
        .unwrap();
    writer
        .set_stream_metadata(
            &["Storage", "Payload"],
            0x0BAD_CAFE,
            0x8877_6655_4433_2211,
            0x1100_FFEE_DDCC_BBAA,
        )
        .unwrap();
    writer
        .create_stream(&["Storage", "DefaultPayload"], b"default")
        .unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();
    let ole = OleFile::open(Cursor::new(buffer.into_inner()), OleFileLimits::default()).unwrap();

    let root = ole.root_entry().unwrap();
    assert_eq!(root.state_bits, 0x1020_3040);
    assert_eq!(root.creation_time, 0);
    assert_eq!(root.modified_time, 0x0123_4567_89AB_CDEF);
    let storage = ole
        .list_directory_entries(&[])
        .unwrap()
        .into_iter()
        .find(|entry| entry.name == "Storage")
        .unwrap();
    assert_eq!(storage.state_bits, 0xA5A5_5A5A);
    assert_eq!(storage.creation_time, 0xFEDC_BA98_7654_3210);
    assert_eq!(storage.modified_time, 0x0123_4567_89AB_CDEF);
    let stream = ole
        .list_directory_entries(&["Storage"])
        .unwrap()
        .into_iter()
        .find(|entry| entry.name == "Payload")
        .unwrap();
    assert_eq!(stream.state_bits, 0x0BAD_CAFE);
    assert_eq!(stream.creation_time, 0x8877_6655_4433_2211);
    assert_eq!(stream.modified_time, 0x1100_FFEE_DDCC_BBAA);
    let default_stream = ole
        .list_directory_entries(&["Storage"])
        .unwrap()
        .into_iter()
        .find(|entry| entry.name == "DefaultPayload")
        .unwrap();
    assert_eq!(default_stream.state_bits, 0);
    assert_eq!(default_stream.creation_time, 0);
    assert_eq!(default_stream.modified_time, 0);
}

#[test]
fn fresh_root_creation_time_is_checked_and_source_replay_is_explicit() {
    let mut fresh = OleWriter::new();
    assert!(fresh.set_root_creation_time(1).is_err());
    fresh.create_stream(&["Payload"], b"payload").unwrap();

    let mut output = Cursor::new(Vec::new());
    fresh.write_to(&mut output).unwrap();
    let fresh_file =
        OleFile::open(Cursor::new(output.into_inner()), OleFileLimits::default()).unwrap();
    assert_eq!(fresh_file.root_entry().unwrap().creation_time, 0);

    let expected = 0x0102_0304_0506_0708;
    let mut replay = OleWriter::new();
    replay.set_root_creation_time_from_source(expected);
    assert!(replay.set_root_creation_time(1).is_err());
    replay.create_stream(&["Payload"], b"payload").unwrap();
    let mut output = Cursor::new(Vec::new());
    replay.write_to(&mut output).unwrap();
    let replay_file =
        OleFile::open(Cursor::new(output.into_inner()), OleFileLimits::default()).unwrap();
    assert_eq!(replay_file.root_entry().unwrap().creation_time, expected);
}

#[test]
fn known_legacy_fixture_directory_metadata_round_trips_exactly() {
    const FIXTURE: &[u8] =
        include_bytes!("../../../../test-data/ole/doc/cfb-v3-uninitialized-size-high-word.doc");
    let mut source = OleFile::open(Cursor::new(FIXTURE), OleFileLimits::default()).unwrap();
    let root = source.root_entry().unwrap().clone();
    assert_ne!(root.creation_time, 0);
    assert_ne!(root.modified_time, 0);

    let paths = source.list_streams();
    assert!(!paths.is_empty());
    let mut writer = OleWriter::new();
    writer.set_root_state_bits(root.state_bits);
    writer.set_root_creation_time_from_source(root.creation_time);
    writer.set_root_modified_time(root.modified_time);
    for path in paths {
        assert_eq!(path.len(), 1, "fixture should contain root streams only");
        let refs = path.iter().map(String::as_str).collect::<Vec<_>>();
        let entry = source
            .list_directory_entries(&[])
            .unwrap()
            .into_iter()
            .find(|entry| entry.name == path[0])
            .unwrap();
        let metadata = (entry.state_bits, entry.creation_time, entry.modified_time);
        let bytes = source.open_stream(&refs).unwrap();
        writer.create_stream_owned(&refs, bytes).unwrap();
        writer
            .set_stream_metadata(&refs, metadata.0, metadata.1, metadata.2)
            .unwrap();
    }

    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let output = OleFile::open(Cursor::new(output.into_inner()), OleFileLimits::default()).unwrap();
    let output_root = output.root_entry().unwrap();
    assert_eq!(output_root.state_bits, root.state_bits);
    assert_eq!(output_root.creation_time, root.creation_time);
    assert_eq!(output_root.modified_time, root.modified_time);
    for path in source.list_streams() {
        let entry = source
            .list_directory_entries(&[])
            .unwrap()
            .into_iter()
            .find(|entry| entry.name == path[0])
            .unwrap();
        let round_tripped = output
            .list_directory_entries(&[])
            .unwrap()
            .into_iter()
            .find(|candidate| candidate.name == path[0])
            .unwrap();
        assert_eq!(round_tripped.state_bits, entry.state_bits);
        assert_eq!(round_tripped.creation_time, entry.creation_time);
        assert_eq!(round_tripped.modified_time, entry.modified_time);
    }
}

#[test]
fn test_write_multiple_streams() {
    let mut writer = OleWriter::new();

    // Add multiple streams of different sizes
    writer.create_stream(&["Small1"], b"Small").unwrap();
    writer.create_stream(&["Small2"], b"Data").unwrap();
    writer
        .create_stream(&["Large1"], &vec![0xAAu8; 5000])
        .unwrap();
    writer
        .create_stream(&["Large2"], &vec![0xBBu8; 10000])
        .unwrap();

    // Write to memory buffer
    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    // Read it back
    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    // Verify all streams
    let small1 = ole.open_stream(&["Small1"]).unwrap();
    assert_eq!(small1, b"Small");

    let small2 = ole.open_stream(&["Small2"]).unwrap();
    assert_eq!(small2, b"Data");

    let large1 = ole.open_stream(&["Large1"]).unwrap();
    assert_eq!(large1.len(), 5000);
    assert!(large1.iter().all(|&b| b == 0xAA));

    let large2 = ole.open_stream(&["Large2"]).unwrap();
    assert_eq!(large2.len(), 10000);
    assert!(large2.iter().all(|&b| b == 0xBB));
}

#[test]
fn test_write_owned_streams_round_trip() {
    let mut writer = OleWriter::new();
    writer
        .create_stream_owned(&["SmallOwned"], vec![0x2a; 127])
        .unwrap();
    writer
        .create_stream_owned(&["LargeOwned"], vec![0x7b; 5_003])
        .unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let mut ole =
        OleFile::open(Cursor::new(buffer.into_inner()), OleFileLimits::default()).unwrap();
    assert_eq!(ole.open_stream(&["SmallOwned"]).unwrap(), vec![0x2a; 127]);
    assert_eq!(ole.open_stream(&["LargeOwned"]).unwrap(), vec![0x7b; 5_003]);
}

#[test]
fn test_owned_streams_preserve_borrowed_wire_layout() {
    let small = vec![0x11; 73];
    let large = vec![0x22; 4_097];

    let mut borrowed = OleWriter::new();
    borrowed.create_stream(&["Small"], &small).unwrap();
    borrowed.create_stream(&["Large"], &large).unwrap();
    let mut borrowed_bytes = Cursor::new(Vec::new());
    borrowed.write_to(&mut borrowed_bytes).unwrap();

    let mut owned = OleWriter::new();
    owned.create_stream_owned(&["Small"], small).unwrap();
    owned.create_stream_owned(&["Large"], large).unwrap();
    let mut owned_bytes = Cursor::new(Vec::new());
    owned.write_to(&mut owned_bytes).unwrap();

    assert_eq!(owned_bytes.into_inner(), borrowed_bytes.into_inner());
}

#[test]
fn test_write_empty_stream() {
    let mut writer = OleWriter::new();
    writer.create_stream(&["Empty"], b"").unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    let empty = ole.open_stream(&["Empty"]).unwrap();
    assert_eq!(empty.len(), 0);
}

#[test]
fn test_write_with_minifat() {
    // Create streams smaller than 4096 bytes (should use MiniFAT)
    let mut writer = OleWriter::new();

    for i in 0..10 {
        let name = format!("Stream{i}");
        let data = vec![u8::try_from(i).unwrap(); 100 + i * 50]; // Different sizes < 4096
        writer.create_stream(&[&name], &data).unwrap();
    }

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    // Verify all streams
    for i in 0..10 {
        let name = format!("Stream{i}");
        let stream_data = ole.open_stream(&[&name]).unwrap();
        assert_eq!(stream_data.len(), 100 + i * 50);
        assert!(stream_data.iter().all(|&b| b == u8::try_from(i).unwrap()));
    }
}

#[test]
fn test_write_large_stream() {
    // Test with a large stream (> 64KB to test multiple sectors)
    let mut writer = OleWriter::new();
    let large_data = vec![0x42u8; 100_000];
    writer.create_stream(&["LargeStream"], &large_data).unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    let read_data = ole.open_stream(&["LargeStream"]).unwrap();
    assert_eq!(read_data.len(), 100_000);
    assert!(read_data.iter().all(|&b| b == 0x42));
}

#[test]
fn test_write_update_delete() {
    let mut writer = OleWriter::new();

    // Create initial stream
    writer.create_stream(&["Test"], b"Initial").unwrap();

    // Update it
    writer.create_stream(&["Test"], b"Updated").unwrap();

    // Create another stream
    writer.create_stream(&["Test2"], b"Data").unwrap();

    // Delete the first stream
    writer.delete_stream(&["Test"]).unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    // Test should not exist
    assert!(ole.open_stream(&["Test"]).is_err());

    // Test2 should exist
    let test2_data = ole.open_stream(&["Test2"]).unwrap();
    assert_eq!(test2_data, b"Data");
}

#[test]
fn test_delete_storage_removes_descendants_when_serialized() {
    let mut writer = OleWriter::new();
    writer.create_storage(&["Root"]).unwrap();
    writer.create_storage(&["Root", "Nested"]).unwrap();
    writer.create_storage(&["RootSibling"]).unwrap();
    writer.set_storage_clsid(&["Root"], [0x11; 16]).unwrap();
    writer
        .set_storage_clsid(&["Root", "Nested"], [0x22; 16])
        .unwrap();
    writer
        .set_storage_clsid(&["RootSibling"], [0x44; 16])
        .unwrap();

    writer
        .create_stream(&["Root", "Nested", "Removed"], b"removed")
        .unwrap();
    writer
        .create_stream(&["RootSibling", "Preserved"], b"preserved")
        .unwrap();
    writer.delete_storage(&["Root"]).unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let mut ole =
        OleFile::open(Cursor::new(buffer.into_inner()), OleFileLimits::default()).unwrap();
    assert!(!ole.directory_exists(&["Root"]));
    assert!(ole.directory_exists(&["RootSibling"]));
    assert!(ole.open_stream(&["Root", "Nested", "Removed"]).is_err());
    assert_eq!(
        ole.open_stream(&["RootSibling", "Preserved"]).unwrap(),
        b"preserved"
    );

    let root_entries = ole.list_directory_entries(&[]).unwrap();
    assert!(root_entries.iter().all(|entry| entry.name != "Root"));
    let preserved_storage = root_entries
        .iter()
        .find(|entry| entry.name == "RootSibling")
        .expect("same-prefix sibling storage");
    assert_eq!(
        preserved_storage.clsid,
        "44444444-4444-4444-4444-444444444444"
    );
}

#[test]
fn test_write_sector_size_4096() {
    let mut writer = OleWriter::with_sector_size(4096).unwrap();
    writer.create_stream(&["Test"], b"Hello, 4096!").unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();

    // Verify sector size in header (offset 0x1E, should be 12 for 4096 bytes)
    let sector_shift = u16::from_le_bytes([data[0x1E], data[0x1F]]);
    assert_eq!(sector_shift, 12);

    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    let stream_data = ole.open_stream(&["Test"]).unwrap();
    assert_eq!(stream_data, b"Hello, 4096!");
}

#[test]
fn test_list_streams_after_write() {
    let mut writer = OleWriter::new();
    writer.create_stream(&["Stream1"], b"Data1").unwrap();
    writer.create_stream(&["Stream2"], b"Data2").unwrap();
    writer.create_stream(&["Stream3"], b"Data3").unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    let streams = ole.list_streams();
    assert_eq!(streams.len(), 3);

    // Check that all streams are present (order may vary)
    let stream_names: Vec<&str> = streams.iter().map(|s| s[0].as_str()).collect();
    assert!(stream_names.contains(&"Stream1"));
    assert!(stream_names.contains(&"Stream2"));
    assert!(stream_names.contains(&"Stream3"));
}

#[test]
fn test_write_mixed_sizes() {
    // Test with a mix of small (MiniFAT) and large (FAT) streams
    let mut writer = OleWriter::new();

    // Small streams (< 4096 bytes, should use MiniFAT)
    writer.create_stream(&["Tiny"], b"tiny").unwrap();
    writer
        .create_stream(&["Small"], &vec![0x11u8; 1000])
        .unwrap();
    writer
        .create_stream(&["Medium"], &vec![0x22u8; 3000])
        .unwrap();

    // Large streams (>= 4096 bytes, should use FAT)
    writer
        .create_stream(&["Large"], &vec![0x33u8; 5000])
        .unwrap();
    writer
        .create_stream(&["Huge"], &vec![0x44u8; 20000])
        .unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    // Verify all streams
    assert_eq!(ole.open_stream(&["Tiny"]).unwrap(), b"tiny");

    let small = ole.open_stream(&["Small"]).unwrap();
    assert_eq!(small.len(), 1000);
    assert!(small.iter().all(|&b| b == 0x11));

    let medium = ole.open_stream(&["Medium"]).unwrap();
    assert_eq!(medium.len(), 3000);
    assert!(medium.iter().all(|&b| b == 0x22));

    let large = ole.open_stream(&["Large"]).unwrap();
    assert_eq!(large.len(), 5000);
    assert!(large.iter().all(|&b| b == 0x33));

    let huge = ole.open_stream(&["Huge"]).unwrap();
    assert_eq!(huge.len(), 20000);
    assert!(huge.iter().all(|&b| b == 0x44));
}

#[test]
fn test_invalid_sector_size() {
    assert!(OleWriter::with_sector_size(1024).is_err());
}

#[test]
fn test_write_to_file() {
    use std::env;
    use std::fs;

    let mut writer = OleWriter::new();
    writer
        .create_stream(&["TestFile"], b"File content")
        .unwrap();

    // Create a temporary file path
    let temp_dir = env::temp_dir();
    let temp_path = temp_dir.join("litchi_test_ole_file.ole");

    // Write to file
    writer.save(&temp_path).unwrap();

    // Read back from file
    let file = fs::File::open(&temp_path).unwrap();
    let mut ole = OleFile::open(file, OleFileLimits::default()).unwrap();

    let data = ole.open_stream(&["TestFile"]).unwrap();
    assert_eq!(data, b"File content");

    // Clean up
    drop(fs::remove_file(&temp_path));
}

#[test]
fn test_save_atomically_overwrites_existing_file() {
    let directory = create_test_directory("overwrite");
    let destination = directory.join("document.ole");
    std::fs::write(&destination, b"old contents").unwrap();

    let mut writer = OleWriter::new();
    writer
        .create_stream(&["Document"], b"new contents")
        .unwrap();
    writer.save(&destination).unwrap();

    let mut ole = OleFile::open(
        std::fs::File::open(&destination).unwrap(),
        OleFileLimits::default(),
    )
    .unwrap();
    assert_eq!(ole.open_stream(&["Document"]).unwrap(), b"new contents");
    assert_eq!(std::fs::read_dir(&directory).unwrap().count(), 1);

    std::fs::remove_file(&destination).unwrap();
    remove_test_directory(&directory);
}

#[test]
fn test_save_preserves_directory_when_atomic_replace_fails() {
    let directory = create_test_directory("replace-failure");
    let destination = directory.join("document.ole");
    std::fs::create_dir(&destination).unwrap();

    let mut writer = OleWriter::new();
    writer.create_stream(&["Document"], b"contents").unwrap();

    assert!(writer.save(&destination).is_err());
    assert!(destination.is_dir());
    assert_eq!(std::fs::read_dir(&directory).unwrap().count(), 1);

    remove_test_directory(&destination);
    remove_test_directory(&directory);
}

#[test]
fn test_boundary_conditions() {
    let mut writer = OleWriter::new();

    // Test exactly at MiniFAT cutoff boundary (4095 and 4096 bytes)
    writer
        .create_stream(&["JustUnder"], &vec![0xAAu8; 4095])
        .unwrap();
    writer
        .create_stream(&["Exactly"], &vec![0xBBu8; 4096])
        .unwrap();
    writer
        .create_stream(&["JustOver"], &vec![0xCCu8; 4097])
        .unwrap();

    let mut buffer = Cursor::new(Vec::new());
    writer.write_to(&mut buffer).unwrap();

    let data = buffer.into_inner();
    let cursor = Cursor::new(data);
    let mut ole = OleFile::open(cursor, OleFileLimits::default()).unwrap();

    let under = ole.open_stream(&["JustUnder"]).unwrap();
    assert_eq!(under.len(), 4095);

    let exactly = ole.open_stream(&["Exactly"]).unwrap();
    assert_eq!(exactly.len(), 4096);

    let over = ole.open_stream(&["JustOver"]).unwrap();
    assert_eq!(over.len(), 4097);
}

/// A source-adopting rebuild that writes streams only must still place the
/// source CLSIDs of storages that exist only as ancestors of those streams.
#[test]
fn adopted_storage_class_ids_reach_storages_created_by_stream_paths() {
    let mut source = OleWriter::new();
    source.create_storage(&["ObjectPool"]).unwrap();
    source.create_storage(&["ObjectPool", "_1"]).unwrap();
    // An empty storage the rebuild below does not reproduce, so the source
    // layout cannot be reused and the from-scratch serializer runs.
    source
        .create_storage(&["ObjectPool", "_1", "Empty"])
        .unwrap();
    source
        .set_storage_clsid(&["ObjectPool"], [0x11; 16])
        .unwrap();
    source
        .set_storage_clsid(&["ObjectPool", "_1"], [0x22; 16])
        .unwrap();
    source.create_stream(&["Host"], b"host").unwrap();
    source
        .create_stream(&["ObjectPool", "_1", "Data"], b"data")
        .unwrap();
    let mut buffer = Cursor::new(Vec::new());
    source.write_to(&mut buffer).unwrap();
    let source = buffer.into_inner();

    let mut rebuild = OleWriter::new();
    assert!(
        rebuild
            .adopt_source_layout(&source, OleFileLimits::default())
            .unwrap()
    );
    rebuild.create_stream(&["Host"], b"longer host").unwrap();
    rebuild
        .create_stream(&["ObjectPool", "_1", "Data"], b"data")
        .unwrap();
    let mut buffer = Cursor::new(Vec::new());
    rebuild
        .write_to(&mut buffer)
        .expect("stream-implied storages receive their adopted CLSIDs");

    let mut ole =
        OleFile::open(Cursor::new(buffer.into_inner()), OleFileLimits::default()).unwrap();
    assert_eq!(ole.open_stream(&["Host"]).unwrap(), b"longer host");
    let pool = ole.list_directory_entries(&[]).unwrap();
    let pool = pool
        .iter()
        .find(|entry| entry.name == "ObjectPool")
        .unwrap();
    assert_eq!(pool.clsid, "11111111-1111-1111-1111-111111111111");
    let nested = ole.list_directory_entries(&["ObjectPool"]).unwrap();
    assert_eq!(nested[0].clsid, "22222222-2222-2222-2222-222222222222");
}

/// The byte offset of the directory entry named `name` in a small image.
fn directory_entry_offset(bytes: &[u8], name: &str) -> usize {
    let mut encoded: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
    encoded.extend([0, 0]);
    let length = u16::try_from(encoded.len()).unwrap().to_le_bytes();
    (512..bytes.len() - 128)
        .step_by(128)
        .find(|&offset| {
            bytes[offset..].starts_with(&encoded) && bytes[offset + 64..offset + 66] == length
        })
        .unwrap()
}

/// A source whose only defect is a stream CLSID cannot lend its layout,
/// but a rebuild that writes only its streams and storages still keeps the
/// root and storage class IDs, state bits and FILETIMEs.
#[test]
fn a_source_refused_for_layout_reuse_still_lends_its_directory_identity() {
    const MODIFIED: u64 = 0x01D0_1234_5678_9ABC;
    let word = [
        0x06, 0x09, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x46,
    ];
    let mut source = OleWriter::new();
    source.set_root_clsid(word);
    source.set_root_modified_time(MODIFIED);
    source.create_stream(&["WordDocument"], b"host").unwrap();
    source.create_storage(&["ObjectPool"]).unwrap();
    source.create_storage(&["ObjectPool", "_1"]).unwrap();
    source
        .set_storage_clsid(&["ObjectPool", "_1"], [0x22; 16])
        .unwrap();
    source
        .set_storage_metadata(&["ObjectPool"], 0x10, MODIFIED - 1, MODIFIED)
        .unwrap();
    source
        .create_stream(&["ObjectPool", "_1", "Contents"], b"object")
        .unwrap();
    let mut buffer = Cursor::new(Vec::new());
    source.write_to(&mut buffer).unwrap();
    let mut source = buffer.into_inner();
    let host = directory_entry_offset(&source, "WordDocument");
    source[host + 80..host + 96].fill(0xA5);
    assert!(
        OleFile::open(Cursor::new(source.clone()), OleFileLimits::default())
            .unwrap()
            .tolerance_report()
            .contains(crate::DirectoryDefect::StreamClassId)
    );

    let mut rebuild = OleWriter::new();
    assert!(
        !rebuild
            .adopt_source_layout(&source, OleFileLimits::default())
            .unwrap(),
        "a repaired source lends no layout"
    );
    rebuild
        .create_stream(&["WordDocument"], b"edited host")
        .unwrap();
    rebuild.create_storage(&["ObjectPool"]).unwrap();
    rebuild.create_storage(&["ObjectPool", "_1"]).unwrap();
    rebuild
        .create_stream(&["ObjectPool", "_1", "Contents"], b"object")
        .unwrap();
    let mut buffer = Cursor::new(Vec::new());
    rebuild.write_to(&mut buffer).unwrap();

    let ole = OleFile::open(Cursor::new(buffer.into_inner()), OleFileLimits::default()).unwrap();
    assert!(ole.tolerance_report().is_clean());
    let root = ole.root_entry().unwrap();
    assert_eq!(root.clsid, "00020906-0000-0000-C000-000000000046");
    assert_eq!(root.modified_time, MODIFIED);
    let roots = ole.list_directory_entries(&[]).unwrap();
    let pool = roots
        .iter()
        .find(|entry| entry.name == "ObjectPool")
        .unwrap();
    assert_eq!(
        (pool.state_bits, pool.creation_time, pool.modified_time),
        (0x10, MODIFIED - 1, MODIFIED)
    );
    let host = roots
        .iter()
        .find(|entry| entry.name == "WordDocument")
        .unwrap();
    assert!(host.clsid.is_empty(), "the stream CLSID stays zero");
    let object = ole.list_directory_entries(&["ObjectPool"]).unwrap();
    assert_eq!(object[0].clsid, "22222222-2222-2222-2222-222222222222");
}

/// Supplied directory metadata stays authoritative: adopted values never
/// replace what a caller set, including an implicit all-zero default.
#[test]
fn supplied_directory_metadata_overrides_the_adopted_identity() {
    let mut source = OleWriter::new();
    source.create_storage(&["Store"]).unwrap();
    source
        .set_storage_metadata(&["Store"], 7, 0x11, 0x22)
        .unwrap();
    source.set_root_modified_time(0x33);
    source.create_stream(&["Store", "Data"], b"data").unwrap();
    let mut buffer = Cursor::new(Vec::new());
    source.write_to(&mut buffer).unwrap();
    let source = buffer.into_inner();

    let mut rebuild = OleWriter::new();
    rebuild.set_sector_layout_policy(crate::SectorLayoutPolicy::Rewrite);
    rebuild
        .adopt_source_layout(&source, OleFileLimits::default())
        .unwrap();
    rebuild.set_root_modified_time(0);
    rebuild.create_storage(&["Store"]).unwrap();
    rebuild.create_stream(&["Store", "Data"], b"data").unwrap();
    let mut buffer = Cursor::new(Vec::new());
    rebuild.write_to(&mut buffer).unwrap();

    let ole = OleFile::open(Cursor::new(buffer.into_inner()), OleFileLimits::default()).unwrap();
    assert_eq!(ole.root_entry().unwrap().modified_time, 0);
    let store = ole.list_directory_entries(&[]).unwrap();
    assert_eq!(
        (
            store[0].state_bits,
            store[0].creation_time,
            store[0].modified_time
        ),
        (0, 0, 0)
    );
}
