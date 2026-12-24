use super::{FIXTURE, Package, Position, SHAPE, SLIDE, open, store_entries, streams};

fn remove(bytes: &[u8]) -> Package {
    let package = open(bytes);
    let mut edit = package.edit_equations().unwrap();
    edit.remove(Position::new(SLIDE), SHAPE).unwrap();
    edit.commit().unwrap().into_parts().0
}

// The live document is the last of the fixture's incremental saves.
// Its FBSE places foDelay 36 bytes into the record.
fn slot(offset: u32) -> std::ops::Range<usize> {
    let at = FIXTURE
        .windows(4)
        .rposition(|p| p == offset.to_le_bytes())
        .unwrap();
    at - 36..at + 8
}

#[test]
fn stale_preview_size_does_not_cut_into_the_next_picture() {
    let clean = remove(FIXTURE);
    let mut bytes = FIXTURE.to_vec();
    bytes[slot(147699).start + 28] += 16;
    let package = open(&bytes);
    assert_eq!(store_entries(&package)[6].1, 417);
    let result = remove(&bytes);
    assert_eq!(streams(&result)["Pictures"], streams(&clean)["Pictures"]);
    assert_eq!(store_entries(&result), store_entries(&clean));
    assert!(
        result
            .presentation()
            .unwrap()
            .image_at(8)
            .unwrap()
            .is_some()
    );
}

#[test]
fn an_undercounted_preview_stays_available_to_the_other_frame() {
    let mut bytes = FIXTURE.to_vec();
    let at = bytes
        .windows(6)
        .position(|p| p == [4, 0x41, 8, 0, 0, 0])
        .unwrap();
    bytes[at + 2] = 7;
    let result = remove(&bytes);
    assert_eq!(
        streams(&result)["Pictures"],
        streams(&open(&bytes))["Pictures"]
    );
    assert_eq!(store_entries(&result)[6].2, 1);
    assert!(
        result
            .presentation()
            .unwrap()
            .image_at(7)
            .unwrap()
            .is_some()
    );
}

#[test]
fn distinct_slots_can_point_to_the_same_delayed_record() {
    let mut bytes = FIXTURE.to_vec();
    bytes[slot(148100)].copy_from_slice(&FIXTURE[slot(147699)]);
    let package = open(&bytes);
    let entries = store_entries(&package);
    assert_eq!(entries[6], entries[7]);
    let result = remove(&bytes);
    assert_eq!(streams(&result)["Pictures"], streams(&package)["Pictures"]);
    assert_eq!(store_entries(&result)[7], entries[7]);
    assert!(
        result
            .presentation()
            .unwrap()
            .image_at(8)
            .unwrap()
            .is_some()
    );
}
