//! Fixed wire payloads for tile, header and UID map rewrites.

const TILE_ROOT_UNKNOWN: &[u8] = b"physical-sort-tile-root-unknown";
const HEADER_ROOT_UNKNOWN: &[u8] = b"physical-sort-header-root-unknown";
const UNKNOWN_GROUP: &[u8] = &[0xdb, 0x05, 0x08, 0x01, 0xdc, 0x05];

fn push_varint_field(output: &mut Vec<u8>, number: u32, value: u64) {
    push_varint(output, u64::from(number) << 3);
    push_varint(output, value);
}

fn push_bytes_field(output: &mut Vec<u8>, number: u32, payload: &[u8]) {
    push_varint(output, (u64::from(number) << 3) | 2);
    push_varint(output, payload.len() as u64);
    output.extend_from_slice(payload);
}

fn push_fixed32_field(output: &mut Vec<u8>, number: u32, value: u32) {
    push_varint(output, (u64::from(number) << 3) | 5);
    output.extend_from_slice(&value.to_le_bytes());
}

fn push_varint(output: &mut Vec<u8>, mut value: u64) {
    while value >= 0x80 {
        output.push((value as u8 & 0x7f) | 0x80);
        value >>= 7;
    }
    output.push(value as u8);
}

fn tile_row(index: u32, marker: &[u8], include_unknown: bool) -> Vec<u8> {
    let mut row = Vec::new();
    push_varint_field(&mut row, 1, u64::from(index));
    push_varint_field(&mut row, 2, 1);
    push_bytes_field(&mut row, 3, &[0x11, index as u8]);
    push_bytes_field(&mut row, 4, &[0]);
    if include_unknown {
        push_bytes_field(&mut row, 90, marker);
    }
    row
}

pub(super) fn tile_fixtures() -> Vec<Vec<u8>> {
    let mut valid = Vec::new();
    push_varint_field(&mut valid, 1, 2);
    push_varint_field(&mut valid, 2, 2);
    push_varint_field(&mut valid, 3, 3);
    push_varint_field(&mut valid, 4, 3);
    push_bytes_field(&mut valid, 90, TILE_ROOT_UNKNOWN);
    valid.extend_from_slice(UNKNOWN_GROUP);
    for (index, marker) in [
        (0, b"tile-row-0-unknown"),
        (1, b"tile-row-1-unknown"),
        (2, b"tile-row-2-unknown"),
    ] {
        push_bytes_field(&mut valid, 5, &tile_row(index, marker, true));
    }
    push_varint_field(&mut valid, 6, 5);

    let mut clean = Vec::new();
    push_varint_field(&mut clean, 1, 2);
    push_varint_field(&mut clean, 2, 2);
    push_varint_field(&mut clean, 3, 3);
    push_varint_field(&mut clean, 4, 3);
    for (index, marker) in [
        (0, b"tile-row-0-clean"),
        (1, b"tile-row-1-clean"),
        (2, b"tile-row-2-clean"),
    ] {
        push_bytes_field(&mut clean, 5, &tile_row(index, marker, false));
    }
    push_varint_field(&mut clean, 6, 5);

    let mut duplicate_root = valid.clone();
    push_varint_field(&mut duplicate_root, 1, 2);
    let mut duplicate_row = valid.clone();
    let duplicate = tile_row(0, b"duplicate-index", true);
    push_bytes_field(&mut duplicate_row, 5, &duplicate);
    let mut wrong_wire = vec![0x0d, 0x01, 0x00, 0x00, 0x00];
    wrong_wire.extend_from_slice(&valid[5..]);
    let noncanonical = vec![0x08, 0x82, 0x00, 0x10, 0x82, 0x00, 0x18, 0x01, 0x20, 0x01];
    let truncated = vec![
        0x08, 0x02, 0x10, 0x02, 0x18, 0x03, 0x20, 0x03, 0x2a, 0x05, 0x08,
    ];
    let unterminated_group = [
        0x08, 0x02, 0x10, 0x02, 0x18, 0x03, 0x20, 0x03, 0xdb, 0x05, 0x08, 0x01,
    ];
    let mismatched_group = [
        0x08, 0x02, 0x10, 0x02, 0x18, 0x03, 0x20, 0x03, 0xdb, 0x05, 0x08, 0x01, 0xe4, 0x05,
    ];
    vec![
        valid,
        clean,
        duplicate_root,
        duplicate_row,
        wrong_wire,
        noncanonical,
        truncated,
        unterminated_group.to_vec(),
        mismatched_group.to_vec(),
    ]
}

fn header_record(index: u32, marker: &[u8], include_unknown: bool) -> Vec<u8> {
    let mut header = Vec::new();
    push_varint_field(&mut header, 1, u64::from(index));
    push_fixed32_field(&mut header, 2, 32.0f32.to_bits());
    push_varint_field(&mut header, 3, 0);
    push_varint_field(&mut header, 4, 1);
    if include_unknown {
        push_bytes_field(&mut header, 90, marker);
    }
    header
}

pub(super) fn header_fixtures() -> Vec<Vec<u8>> {
    let mut valid = Vec::new();
    push_varint_field(&mut valid, 1, 7);
    push_bytes_field(&mut valid, 90, HEADER_ROOT_UNKNOWN);
    valid.extend_from_slice(UNKNOWN_GROUP);
    push_bytes_field(&mut valid, 2, &header_record(0, b"header-0-unknown", true));
    push_bytes_field(&mut valid, 2, &header_record(2, b"header-2-unknown", true));

    let mut clean = Vec::new();
    push_varint_field(&mut clean, 1, 7);
    push_bytes_field(&mut clean, 2, &header_record(0, b"header-0-clean", false));
    push_bytes_field(&mut clean, 2, &header_record(2, b"header-2-clean", false));

    let mut duplicate_root = valid.clone();
    push_varint_field(&mut duplicate_root, 1, 7);
    let mut duplicate_header = valid.clone();
    push_bytes_field(
        &mut duplicate_header,
        2,
        &header_record(2, b"duplicate-index", true),
    );
    let wrong_wire = vec![0x0d, 0x07, 0x00, 0x00, 0x00, 0x00];
    let noncanonical = vec![0x08, 0x87, 0x00];
    let truncated = vec![0x08, 0x07, 0x12, 0x02, 0x08];
    let unterminated_group = vec![0x08, 0x07, 0xdb, 0x05, 0x08, 0x01];
    let mismatched_group = vec![0x08, 0x07, 0xdb, 0x05, 0x08, 0x01, 0xe4, 0x05];
    vec![
        valid,
        clean,
        duplicate_root,
        duplicate_header,
        wrong_wire,
        noncanonical,
        truncated,
        unterminated_group,
        mismatched_group,
    ]
}

fn uuid(lower: u64, upper: u64) -> Vec<u8> {
    let mut value = Vec::new();
    push_varint_field(&mut value, 1, lower);
    push_varint_field(&mut value, 2, upper);
    value
}

pub(super) fn uid_fixtures() -> Vec<Vec<u8>> {
    let mut valid = Vec::new();
    for (lower, upper) in [(1, 11), (2, 22)] {
        push_bytes_field(&mut valid, 1, &uuid(lower, upper));
    }
    push_varint_field(&mut valid, 2, 0);
    push_varint_field(&mut valid, 2, 1);
    push_varint_field(&mut valid, 3, 0);
    push_varint_field(&mut valid, 3, 1);
    for (lower, upper) in [(101, 111), (102, 122), (103, 133)] {
        push_bytes_field(&mut valid, 4, &uuid(lower, upper));
    }
    for value in [0, 1, 2] {
        push_varint_field(&mut valid, 5, value);
    }
    for value in [0, 1, 2] {
        push_varint_field(&mut valid, 6, value);
    }
    let clean = valid.clone();
    push_bytes_field(&mut valid, 90, b"uid-root-unknown");
    valid.extend_from_slice(UNKNOWN_GROUP);

    let mut duplicate = valid.clone();
    push_varint_field(&mut duplicate, 2, 1);
    let truncated = vec![0x0a, 0x02, 0x08];
    let wrong_wire = vec![0x09, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00];
    let noncanonical = vec![0x08, 0x81, 0x00];
    let mismatched = vec![0x0a, 0x02, 0x08, 0x01, 0x10, 0x00];
    let unterminated_group = vec![0xdb, 0x05, 0x08, 0x01];
    let mismatched_group = vec![0xdb, 0x05, 0x08, 0x01, 0xe4, 0x05];
    vec![
        valid,
        clean,
        duplicate,
        truncated,
        wrong_wire,
        noncanonical,
        mismatched,
        unterminated_group,
        mismatched_group,
    ]
}
