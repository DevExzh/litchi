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

#[test]
fn intervals_cover_exactly_the_permuted_indices() {
    for from in 0..7 {
        for to in 0..7 {
            for swap in [false, true] {
                let order = super::Reorder { from, to, swap };
                for lo in 0..7 {
                    for hi in lo..7 {
                        let mut indices = (lo..=hi).map(|i| order.apply(i)).collect::<Vec<_>>();
                        indices.sort_unstable();
                        let contiguous = indices.windows(2).all(|pair| pair[0] + 1 == pair[1]);
                        assert_eq!(
                            order.interval(lo, hi),
                            contiguous.then(|| (indices[0], *indices.last().unwrap())),
                            "{order:?} {lo}..={hi}"
                        );
                    }
                }
            }
        }
    }
}

#[test]
fn moving_a_border_splits_the_run_and_retains_its_fields() {
    let mut layer = run(1, 3);
    layer.extend(run(5, 1));
    let edit = AxisEdit::Reorder(super::Reorder {
        from: 2,
        to: 6,
        swap: false,
    });
    let moved = stroke_runs(&layer, 7, edit).unwrap().unwrap();
    assert_eq!(moved, [run(1, 1), run(2, 1), run(4, 1), run(6, 1)].concat());
}
