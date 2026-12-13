use crate::consts::{DIRENTRY_SIZE, NOSTREAM};
use crate::file::OleFile;
use crate::writer::DirectoryBuilder;
use std::io::Cursor;

fn valid_directory(count: u32) -> Vec<u8> {
    let mut builder = DirectoryBuilder::new(NOSTREAM, 0);
    for index in 0..count {
        builder
            .add_stream(format!("stream-{index:03}"), NOSTREAM, 0)
            .unwrap();
    }
    builder.generate_directory_stream().unwrap()
}

fn validate(data: &[u8]) -> Result<(), crate::OleError> {
    let report = OleFile::<Cursor<Vec<u8>>>::validate_directory(data, 512)?;
    assert!(report.is_clean(), "unexpected repair: {report:?}");
    Ok(())
}

fn report(data: &[u8]) -> crate::ToleranceReport {
    OleFile::<Cursor<Vec<u8>>>::validate_directory(data, 512).unwrap()
}

fn read_sid(data: &[u8], entry_sid: u32, offset: usize) -> u32 {
    let start = entry_sid as usize * DIRENTRY_SIZE + offset;
    u32::from_le_bytes(data[start..start + 4].try_into().unwrap())
}

#[test]
fn accepts_writer_generated_red_black_directories() {
    for count in 0..=64 {
        validate(&valid_directory(count)).unwrap();
    }
}

#[test]
fn accepts_interoperable_root_color_values() {
    for color in [0, 1] {
        let mut directory = valid_directory(3);
        directory[67] = color;
        validate(&directory).unwrap();
    }
}

#[test]
fn rejects_invalid_names_and_types_and_records_invalid_colors() {
    let mut invalid_name_length = valid_directory(1);
    invalid_name_length[DIRENTRY_SIZE + 64] = 3;
    assert!(validate(&invalid_name_length).is_err());

    let mut invalid_type = valid_directory(1);
    invalid_type[DIRENTRY_SIZE + 66] = 3;
    assert!(validate(&invalid_type).is_err());

    // An undefined color is a recorded default repair.
    let mut invalid_color = valid_directory(1);
    invalid_color[DIRENTRY_SIZE + 67] = 2;
    assert!(report(&invalid_color).contains(crate::DirectoryDefect::NodeColor));
}

#[test]
fn accepts_non_black_tree_roots_and_records_invalid_ordering() {
    let mut red_root = valid_directory(3);
    let tree_root = read_sid(&red_root, 0, 76);
    red_root[tree_root as usize * DIRENTRY_SIZE + 67] = 0;
    assert!(validate(&red_root).is_ok());

    let mut reversed = valid_directory(3);
    let reversed_root = read_sid(&reversed, 0, 76);
    let left = read_sid(&reversed, reversed_root, 68);
    let right = read_sid(&reversed, reversed_root, 72);
    let root_offset = reversed_root as usize * DIRENTRY_SIZE;
    reversed[root_offset + 68..root_offset + 72].copy_from_slice(&right.to_le_bytes());
    reversed[root_offset + 72..root_offset + 76].copy_from_slice(&left.to_le_bytes());
    // A name-ordering violation is a recorded default repair, not a
    // rejection.
    let report = OleFile::<Cursor<Vec<u8>>>::validate_directory(&reversed, 512).unwrap();
    assert!(report.contains(crate::DirectoryDefect::SiblingNameOrder));
}

#[test]
fn accepts_black_height_mismatch_and_records_stream_children() {
    let mut mismatched = valid_directory(3);
    let tree_root = read_sid(&mismatched, 0, 76);
    let left = read_sid(&mismatched, tree_root, 68);
    mismatched[left as usize * DIRENTRY_SIZE + 67] = 1;
    assert!(validate(&mismatched).is_ok());

    let mut stream_child = valid_directory(1);
    let stream_sid = read_sid(&stream_child, 0, 76);
    let offset = stream_sid as usize * DIRENTRY_SIZE + 76;
    stream_child[offset..offset + 4].copy_from_slice(&stream_sid.to_le_bytes());
    // A stream's child link is ignored and recorded.
    assert!(report(&stream_child).contains(crate::DirectoryDefect::StreamChildLink));
}

#[test]
fn child_and_sibling_indices_must_address_an_existing_entry() {
    let directory = valid_directory(1);
    let child = read_sid(&directory, 0, 76);
    let past_end = u32::try_from(directory.len() / DIRENTRY_SIZE).unwrap();
    for (entry, field) in [(0, 76), (child, 68), (child, 72)] {
        let mut data = directory.clone();
        let start = entry as usize * DIRENTRY_SIZE + field;
        data[start..start + 4].copy_from_slice(&past_end.to_le_bytes());
        assert!(
            matches!(validate(&data), Err(crate::OleError::CorruptedFile(message))
            if message == format!("invalid or empty CFB directory SID {past_end}"))
        );
    }
}

#[test]
fn sibling_branches_cannot_share_a_directory_entry() {
    let mut directory = valid_directory(3);
    let root = read_sid(&directory, 0, 76);
    let left = read_sid(&directory, root, 68);
    assert_ne!(left, NOSTREAM);
    let right_field = root as usize * DIRENTRY_SIZE + 72;
    directory[right_field..right_field + 4].copy_from_slice(&left.to_le_bytes());
    assert!(
        matches!(validate(&directory), Err(crate::OleError::CorruptedFile(message))
        if message.contains(&format!("repeated SID {left}")))
    );
}
