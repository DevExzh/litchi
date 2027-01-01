use super::{AxisEdit, remove_slot, splice_offsets, stroke_runs};
use crate::table_topology::wire::{bytes_field, push_varint_field};

#[test]
fn shift_moves_indices_at_or_after_the_edit() {
    assert_eq!(AxisEdit::Insert(2).shift(1).unwrap(), Some(1));
    assert_eq!(AxisEdit::Insert(2).shift(2).unwrap(), Some(3));
    assert_eq!(AxisEdit::Remove(2).shift(2).unwrap(), None);
    assert_eq!(AxisEdit::Remove(2).shift(3).unwrap(), Some(2));
}

#[test]
fn offsets_keep_capacity_and_refuse_a_stored_removed_cell() {
    let offsets = [0, 0, 0xff, 0xff, 4, 0, 0xff, 0xff];
    let inserted = splice_offsets(&offsets, 3, AxisEdit::Insert(1))
        .unwrap()
        .unwrap();
    assert_eq!(inserted, [0, 0, 0xff, 0xff, 0xff, 0xff, 4, 0]);
    let removed = splice_offsets(&offsets, 3, AxisEdit::Remove(1))
        .unwrap()
        .unwrap();
    assert_eq!(removed, [0, 0, 4, 0, 0xff, 0xff, 0xff, 0xff]);
    assert!(splice_offsets(&offsets, 3, AxisEdit::Remove(0)).is_err());
    // A stored cell leaves with its bytes; the next cell moves up.
    let storage = [1, 2, 3, 4, 9, 9];
    let (storage, offsets) = remove_slot(&storage, &offsets, 1, 0, 3).unwrap();
    assert_eq!(storage, [9, 9]);
    assert_eq!(offsets, [0xff, 0xff, 0, 0, 0xff, 0xff, 0xff, 0xff]);
    let exact = [0, 0, 4, 0];
    let grown = splice_offsets(&exact, 2, AxisEdit::Insert(2));
    assert_eq!(grown.unwrap(), None);
    let grown = splice_offsets(&exact, 2, AxisEdit::Insert(0))
        .unwrap()
        .unwrap();
    assert_eq!(grown, [0xff, 0xff, 0, 0, 4, 0]);
}

fn run(origin: u64, length: u64) -> Vec<u8> {
    let mut payload = Vec::new();
    push_varint_field(&mut payload, 1, origin).unwrap();
    push_varint_field(&mut payload, 2, length).unwrap();
    bytes_field(2, &payload).unwrap()
}

#[test]
fn perpendicular_runs_split_and_shorten() {
    let mut layer = Vec::new();
    push_varint_field(&mut layer, 1, 0).unwrap();
    layer.extend(run(1, 3));
    let split = stroke_runs(&layer, 5, AxisEdit::Insert(2))
        .unwrap()
        .unwrap();
    let mut expected = Vec::new();
    push_varint_field(&mut expected, 1, 0).unwrap();
    expected.extend(run(1, 1));
    expected.extend(run(3, 2));
    assert_eq!(split, expected);
    let shortened = stroke_runs(&layer, 5, AxisEdit::Remove(2))
        .unwrap()
        .unwrap();
    let mut expected = Vec::new();
    push_varint_field(&mut expected, 1, 0).unwrap();
    expected.extend(run(1, 2));
    assert_eq!(shortened, expected);
    assert_eq!(stroke_runs(&layer, 5, AxisEdit::Insert(4)).unwrap(), None);
}
