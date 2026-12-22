use super::*;

#[test]
fn matches_move_style_boundaries_and_refuse_linked_text() {
    let mut storage = StorageArchive {
        text: vec!["abcde abcde".into()],
        table_char_style: Some(object_table(&[
            (0, Some(1)),
            (2, Some(2)),
            (5, Some(3)),
            (8, Some(4)),
        ])),
        ..StorageArchive::default()
    };
    let apply = |storage: &StorageArchive| {
        rewrite_storage_text_matches(
            &storage.encode_to_vec(),
            0..11,
            "😀de 😀de",
            RewriteBehavior::PreserveOnEqualText,
            RewriteLimits::default(),
            &[0..3, 6..9],
        )
    };
    let result = apply(&storage).unwrap();
    assert_eq!(
        object_indices(&decode(result.bytes()).table_char_style),
        [0, 2, 4, 7]
    );
    storage.table_smartfield = Some(object_table(&[(0, None), (3, Some(5)), (6, None)]));
    let result = apply(&storage).unwrap();
    assert_eq!(
        object_indices(&decode(result.bytes()).table_smartfield),
        [0, 2, 5]
    );
    storage.table_smartfield = Some(object_table(&[(0, None), (1, Some(5)), (4, None)]));
    assert!(matches!(apply(&storage), Err(RewriteError::SmartField)));
}
