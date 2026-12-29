use super::*;

fn options() -> DecodeOptions {
    DecodeOptions::bounded()
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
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

fn field_varint(output: &mut Vec<u8>, field: u32, value: u64) {
    push_varint(output, u64::from(field) << 3);
    push_varint(output, value);
}

fn field_bytes(output: &mut Vec<u8>, field: u32, payload: &[u8]) {
    push_varint(output, (u64::from(field) << 3) | 2);
    push_varint(
        output,
        u64::try_from(payload.len()).expect("test payload length fits"),
    );
    output.extend_from_slice(payload);
}

fn field_fixed32(output: &mut Vec<u8>, field: u32, value: u32) {
    push_varint(output, (u64::from(field) << 3) | 5);
    output.extend_from_slice(&value.to_le_bytes());
}

fn group_field(field: u32, body: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    push_varint(&mut output, (u64::from(field) << 3) | 3);
    output.extend_from_slice(body);
    push_varint(&mut output, (u64::from(field) << 3) | 4);
    output
}

fn tile_row(index: u32, marker: u8) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, u64::from(index));
    field_varint(&mut output, 2, 1);
    field_bytes(&mut output, 3, &[marker]);
    field_bytes(&mut output, 4, &[marker, 0x42]);
    // This extension is not part of the generated projection.  Its raw
    // bytes must remain attached to the row during a physical reorder.
    field_bytes(&mut output, 90, &[0xe0, marker]);
    output
}

fn tile_with_rows(rows: &[Vec<u8>]) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, 3);
    field_varint(&mut output, 2, 2);
    let row_count = u64::try_from(rows.len()).expect("test row count fits");
    field_varint(&mut output, 3, row_count);
    field_varint(&mut output, 4, row_count);
    field_bytes(&mut output, 90, b"tile-root-unknown");
    output.extend_from_slice(&group_field(91, &[0x08, 0x01]));
    for row in rows {
        field_bytes(&mut output, 5, row);
    }
    output
}

fn tile() -> Vec<u8> {
    tile_with_rows(&[tile_row(0, b'a'), tile_row(1, b'b')])
}

fn header(index: u32, marker: u8) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, u64::from(index));
    field_fixed32(&mut output, 2, u32::from(marker));
    field_varint(&mut output, 3, 0);
    field_varint(&mut output, 4, 1);
    field_bytes(&mut output, 5, &[0x10, marker]);
    field_bytes(&mut output, 6, &[0x20, marker]);
    field_bytes(&mut output, 77, &[0x70, marker]);
    output
}

fn header_bucket() -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, 4);
    field_bytes(&mut output, 90, b"header-root-unknown");
    output.extend_from_slice(&group_field(91, &[0x08, 0x02]));
    field_bytes(&mut output, 2, &header(0, b'x'));
    field_bytes(&mut output, 2, &header(1, b'y'));
    output
}

fn uuid(lower: u64, upper: u64) -> Vec<u8> {
    let mut output = Vec::new();
    field_varint(&mut output, 1, lower);
    field_varint(&mut output, 2, upper);
    field_bytes(&mut output, 90, b"uuid-unknown");
    output
}

fn uid_map() -> Vec<u8> {
    let mut output = Vec::new();
    for (lower, upper) in [(11, 101), (12, 102)] {
        field_bytes(&mut output, 1, &uuid(lower, upper));
    }
    for value in [0, 1] {
        field_varint(&mut output, 2, value);
        field_varint(&mut output, 3, value);
    }
    for (lower, upper) in [(21, 201), (22, 202)] {
        field_bytes(&mut output, 4, &uuid(lower, upper));
    }
    for value in [0, 1] {
        field_varint(&mut output, 5, value);
        field_varint(&mut output, 6, value);
    }
    output.extend_from_slice(&group_field(90, &[0x08, 0x01]));
    field_bytes(&mut output, 91, b"uid-root-unknown");
    output
}

fn contains_bytes(source: &[u8], needle: &[u8]) -> bool {
    !needle.is_empty() && source.windows(needle.len()).any(|window| window == needle)
}

#[track_caller]
fn rejected<T>(result: Result<T, DecodeError>) {
    assert!(
        result.is_err(),
        "malformed physical-sort source was accepted at {}",
        std::panic::Location::caller()
    );
}

#[test]
fn strict_mutable_roots_reject_duplicate_wrong_wire_and_noncanonical_fields() {
    let source = tile();

    let mut duplicate_tile = source.clone();
    field_varint(&mut duplicate_tile, 1, 4);
    rejected(plan_tile_rows_rewrite(&duplicate_tile, 8, &[], options()));

    let mut wrong_wire_tile = source.clone();
    field_bytes(&mut wrong_wire_tile, 1, &[4]);
    rejected(plan_tile_rows_rewrite(&wrong_wire_tile, 8, &[], options()));

    let mut duplicate_row = tile_row(0, b'a');
    field_varint(&mut duplicate_row, 1, 0);
    rejected(plan_tile_rows_rewrite(
        &tile_with_rows(&[duplicate_row, tile_row(1, b'b')]),
        8,
        &[],
        options(),
    ));

    let mut wrong_wire_row = tile_row(0, b'a');
    field_bytes(&mut wrong_wire_row, 1, &[0]);
    rejected(plan_tile_rows_rewrite(
        &tile_with_rows(&[wrong_wire_row, tile_row(1, b'b')]),
        8,
        &[],
        options(),
    ));

    // Field 90 is unknown to both the handwritten model and its lazy
    // projection, but its key, length, and scalar framing remain strict.
    let mut overlong_unknown_key = source.clone();
    overlong_unknown_key.extend_from_slice(&[0xd2, 0x85, 0x00, 0x00]);
    rejected(plan_tile_rows_rewrite(
        &overlong_unknown_key,
        8,
        &[],
        options(),
    ));
    let mut overlong_unknown_length = source.clone();
    overlong_unknown_length.extend_from_slice(&[0xd2, 0x05, 0x80, 0x00]);
    rejected(plan_tile_rows_rewrite(
        &overlong_unknown_length,
        8,
        &[],
        options(),
    ));
    let mut overlong_unknown_value = source.clone();
    overlong_unknown_value.extend_from_slice(&[0xd0, 0x05, 0x80, 0x00]);
    rejected(plan_tile_rows_rewrite(
        &overlong_unknown_value,
        8,
        &[],
        options(),
    ));
    let mut unsupported_unknown_wire = source;
    unsupported_unknown_wire.extend_from_slice(&[0xd6, 0x05, 0x00]);
    rejected(plan_tile_rows_rewrite(
        &unsupported_unknown_wire,
        8,
        &[],
        options(),
    ));

    let header_source = header_bucket();
    let mut duplicate_header = header_source.clone();
    field_varint(&mut duplicate_header, 1, 5);
    rejected(plan_header_storage_bucket_rows(
        &duplicate_header,
        8,
        &[],
        options(),
    ));
    let mut wrong_wire_header = header_source.clone();
    field_bytes(&mut wrong_wire_header, 1, &[5]);
    rejected(plan_header_storage_bucket_rows(
        &wrong_wire_header,
        8,
        &[],
        options(),
    ));
    let mut malformed_header = Vec::new();
    field_varint(&mut malformed_header, 1, 4);
    field_bytes(&mut malformed_header, 2, &[0x08, 0x00]);
    rejected(plan_header_storage_bucket_rows(
        &malformed_header,
        8,
        &[],
        options(),
    ));

    let uid_source = uid_map();
    let mut duplicate_uid_root = uid_source.clone();
    field_varint(&mut duplicate_uid_root, 5, 0);
    rejected(decode_column_row_uid_map(
        &duplicate_uid_root,
        1,
        2,
        options(),
    ));
    let mut wrong_wire_uid_root = uid_source.clone();
    field_bytes(&mut wrong_wire_uid_root, 5, &[0]);
    rejected(decode_column_row_uid_map(
        &wrong_wire_uid_root,
        1,
        2,
        options(),
    ));
    let mut duplicate_uuid = Vec::new();
    field_varint(&mut duplicate_uuid, 1, 11);
    field_varint(&mut duplicate_uuid, 1, 12);
    field_varint(&mut duplicate_uuid, 2, 101);
    let mut duplicate_uuid_map = Vec::new();
    field_bytes(&mut duplicate_uuid_map, 1, &duplicate_uuid);
    for value in [0, 1] {
        field_varint(&mut duplicate_uuid_map, 2, value);
        field_varint(&mut duplicate_uuid_map, 3, value);
    }
    for (lower, upper) in [(21, 201), (22, 202)] {
        field_bytes(&mut duplicate_uuid_map, 4, &uuid(lower, upper));
    }
    for value in [0, 1] {
        field_varint(&mut duplicate_uuid_map, 5, value);
        field_varint(&mut duplicate_uuid_map, 6, value);
    }
    rejected(decode_column_row_uid_map(
        &duplicate_uuid_map,
        1,
        2,
        options(),
    ));
}

#[test]
fn row_index_can_follow_other_fields_in_headers_and_tiles() {
    let bucket = |index| {
        let mut row = Vec::new();
        field_varint(&mut row, 3, 0);
        field_fixed32(&mut row, 2, 8.0f32.to_bits());
        field_varint(&mut row, 1, index);
        field_varint(&mut row, 4, 1);
        let mut source = Vec::new();
        field_varint(&mut source, 1, 7);
        field_bytes(&mut source, 2, &row);
        source
    };
    let source = bucket(32);
    let plan = plan_header_storage_bucket_rows(&source, 256, &[], options()).unwrap();
    let (unchanged, report) = execute_header_storage_bucket_rows(plan, options()).unwrap();
    assert_eq!(unchanged, source);
    assert_eq!(report.changed_records(), 0);
    let moved =
        rewrite_header_storage_bucket_rows(&source, 256, &[RowMove::new(32, 128)], options())
            .unwrap();
    assert_eq!(moved.0, bucket(128));
    assert_eq!(moved.1.changed_records(), 1);

    let tile = |index| {
        let mut row = Vec::new();
        field_varint(&mut row, 2, 1);
        field_bytes(&mut row, 3, b"a");
        field_varint(&mut row, 1, index);
        field_bytes(&mut row, 4, &[0, 0]);
        let mut source = Vec::new();
        field_varint(&mut source, 1, 3);
        field_varint(&mut source, 2, 255);
        field_varint(&mut source, 3, 1);
        field_varint(&mut source, 4, index + 1);
        field_bytes(&mut source, 5, &row);
        source
    };
    let source = tile(32);
    let (unchanged, report) = rewrite_tile_rows(&source, 256, &[], options()).unwrap();
    assert_eq!(unchanged, source);
    assert_eq!(report.changed_records(), 0);
    let moved = rewrite_tile_rows(&source, 256, &[RowMove::new(32, 128)], options()).unwrap();
    assert_eq!(moved.0, tile(128));
    assert_eq!(moved.1.changed_records(), 1);
}

#[test]
fn unknown_mutable_fields_are_preserved_for_no_ops_and_rejected_for_rewrites() {
    let tile_source = tile();
    let tile_root_unknown = field_bytes_vec(90, b"tile-root-unknown");
    let tile_group_unknown = group_field(91, &[0x08, 0x01]);
    let (tile_no_op, tile_report) = rewrite_tile_rows(&tile_source, 8, &[], options())
        .expect("canonical tile with unknown roots should support a no-op");
    assert_eq!(tile_no_op, tile_source);
    assert_eq!(tile_report.changed_records(), 0);
    assert!(contains_bytes(&tile_no_op, &tile_root_unknown));
    assert!(contains_bytes(&tile_no_op, &tile_group_unknown));
    let tile_identity_moves = [RowMove::new(0, 0), RowMove::new(1, 1)];
    let (tile_identity, _) = rewrite_tile_rows(&tile_source, 8, &tile_identity_moves, options())
        .expect("identity tile moves should remain a no-op");
    assert_eq!(tile_identity, tile_source);
    assert!(
        rewrite_tile_rows(
            &tile_source,
            8,
            &[RowMove::new(0, 1), RowMove::new(1, 0)],
            options(),
        )
        .is_err()
    );
    let tile_plan = plan_tile_rows_rewrite(&tile_source, 8, &[], options())
        .expect("unknown tile should pass strict and lazy parity for a no-op");
    let rows: Vec<_> = tile_plan.row_records().collect();
    assert_eq!(rows[0].snapshot().cell_storage_buffer_pre_bnc()[0], b'a');
    assert_eq!(rows[1].snapshot().cell_storage_buffer_pre_bnc()[0], b'b');

    let header_source = header_bucket();
    let header_root_unknown = field_bytes_vec(90, b"header-root-unknown");
    let header_group_unknown = group_field(91, &[0x08, 0x02]);
    let (header_no_op, header_report) =
        rewrite_header_storage_bucket_rows(&header_source, 8, &[], options())
            .expect("canonical headers with unknown roots should support a no-op");
    assert_eq!(header_no_op, header_source);
    assert_eq!(header_report.changed_records(), 0);
    assert!(contains_bytes(&header_no_op, &header_root_unknown));
    assert!(contains_bytes(&header_no_op, &header_group_unknown));
    let header_identity_moves = [RowMove::new(0, 0), RowMove::new(1, 1)];
    let (header_identity, _) =
        rewrite_header_storage_bucket_rows(&header_source, 8, &header_identity_moves, options())
            .expect("identity header moves should remain a no-op");
    assert_eq!(header_identity, header_source);
    assert!(
        rewrite_header_storage_bucket_rows(
            &header_source,
            8,
            &[RowMove::new(0, 1), RowMove::new(1, 0)],
            options(),
        )
        .is_err()
    );
    plan_header_storage_bucket_rows(&header_source, 8, &[], options())
        .expect("rewritten headers should pass strict and lazy parity");

    let uid_source = uid_map();
    let uid_root_unknown = field_bytes_vec(91, b"uid-root-unknown");
    let uid_group_unknown = group_field(90, &[0x08, 0x01]);
    let identity = RowUidPermutation::identity(2).expect("identity row permutation");
    let (uid_no_op, uid_report) =
        rewrite_column_row_uid_map(&uid_source, 2, 2, &identity, options())
            .expect("canonical UID map with unknown roots should support a no-op");
    assert_eq!(uid_no_op, uid_source);
    assert_eq!(uid_report.changed_records(), 0);
    assert!(contains_bytes(&uid_no_op, &uid_root_unknown));
    assert!(contains_bytes(&uid_no_op, &uid_group_unknown));
    let permutation = RowUidPermutation::new(&[1, 0]).expect("valid row permutation");
    assert!(rewrite_column_row_uid_map(&uid_source, 2, 2, &permutation, options()).is_err());
    decode_column_row_uid_map(&uid_source, 2, 2, options())
        .expect("unknown UID map should pass strict and lazy parity for a no-op");
}

#[test]
fn lazy_buffa_parity_rejects_a_handwritten_snapshot_mismatch() {
    let source = tile();
    let mut budget = Budget::new(&source, options()).expect("bounded source budget");
    let snapshot = TileSnapshot {
        max_column: 999,
        max_row: 2,
        num_cells: 2,
        num_rows: 2,
        storage_version: None,
        last_saved_in_bnc: None,
        should_use_wide_rows: None,
    };
    assert!(parity_tile(&source, snapshot, &mut budget, 1).is_err());
}

fn field_bytes_vec(field: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    field_bytes(&mut output, field, payload);
    output
}
