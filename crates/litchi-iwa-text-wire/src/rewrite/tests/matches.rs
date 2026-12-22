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

fn replace_matches(
    storage: &StorageArchive,
    range: Range<usize>,
    replacement: &str,
) -> RewriteResult<StorageRewrite> {
    let span = 0..range.len();
    rewrite_storage_text_matches(
        &storage.encode_to_vec(),
        range,
        replacement,
        RewriteBehavior::PreserveOnEqualText,
        RewriteLimits::default(),
        std::slice::from_ref(&span),
    )
}

#[test]
fn deleting_a_ranged_object_never_extends_it_to_the_right() {
    for field in [15, 21, 22, 23] {
        for (text, next) in [
            ("aa draft bb", None),
            ("aa draft", None),
            ("aa draft bb", Some(6)),
        ] {
            let mut storage = StorageArchive {
                text: vec![text.into()],
                ..Default::default()
            };
            let table = Some(object_table(&[(0, None), (3, Some(5)), (8, next)]));
            match field {
                15 => storage.table_bookmark = table,
                21 => storage.table_insertion = table,
                22 => storage.table_deletion = table,
                _ => storage.table_highlight = table,
            }
            assert!(
                replace_matches(&storage, 3..8, "").is_err(),
                "field {field}, {text:?}, {next:?}"
            );
        }
    }
}

#[test]
fn deleting_the_prefix_preserves_the_next_object() {
    for link in [false, true] {
        let mut storage = StorageArchive {
            text: vec!["aa draft bb".into()],
            ..Default::default()
        };
        let table = Some(object_table(&[(0, None), (3, Some(5)), (8, None)]));
        if link {
            storage.table_smartfield = table;
        } else {
            storage.table_highlight = table;
        }
        let result = replace_matches(&storage, 0..3, "").unwrap();
        let after = decode(result.bytes());
        let entries = after
            .table_smartfield
            .or(after.table_highlight)
            .unwrap()
            .entries;
        assert_eq!(entries[0].character_index, 0);
        assert_eq!(entries[0].object.as_ref().unwrap().identifier, 5);
        assert_eq!(entries[1].character_index, 5);
    }
}

#[test]
fn annotations_between_matches_move_with_their_text() {
    let annotations = OverlappingFieldAttributeTable {
        entries: vec![overlapping(6, 4, 9)],
    };
    let storage = StorageArchive {
        text: vec!["draft KEEP draft".into()],
        table_overlapping_highlight: Some(annotations.clone()),
        table_pencil_annotation: Some(annotations),
        ..Default::default()
    };
    let result = rewrite_storage_text_matches(
        &storage.encode_to_vec(),
        0..16,
        "X KEEP X",
        RewriteBehavior::PreserveOnEqualText,
        RewriteLimits::default(),
        &[0..5, 11..16],
    )
    .unwrap();
    let after = decode(result.bytes());
    for table in [
        after.table_overlapping_highlight,
        after.table_pencil_annotation,
    ] {
        let entries = table.unwrap().entries;
        assert_eq!(entries.len(), 1);
        assert_eq!((entries[0].range.location, entries[0].range.length), (2, 4));
    }
}
