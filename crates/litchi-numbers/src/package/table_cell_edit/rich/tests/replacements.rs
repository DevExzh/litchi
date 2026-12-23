use super::*;

#[test]
fn literal_replacement_preserves_the_style_of_the_cell_suffix() {
    let (storage, payload) = fixture_bytes("draft title");
    let mut decoded = tswp::StorageArchive::decode_from_slice(&storage).unwrap();
    decoded.table_char_style = Some(tswp::ObjectAttributeTable {
        entries: vec![tswp::object_attribute_table::ObjectAttribute {
            character_index: 3,
            object: Some(tsp::Reference {
                identifier: 40,
                ..Default::default()
            }),
        }],
    });
    let storage = decoded.encode_to_vec();
    let source = request(
        &storage,
        &payload,
        &[10, 20, 30, 40],
        &[30],
        &[],
        &[40],
        &[],
        EntryOwner::Root,
        1,
    );
    let span = 0..5;
    let plan = prepare_text(
        source,
        "🦀 title",
        Limits::default(),
        std::slice::from_ref(&span),
    )
    .unwrap();
    let requirements = plan.execution_requirements();
    let changed = plan.execute(requirements).unwrap();
    let result =
        tswp::StorageArchive::decode_from_slice(&changed.replacements()[0].payload).unwrap();
    assert_eq!(result.text, ["🦀 title"]);
    assert_eq!(
        result.table_char_style.unwrap().entries[0].character_index,
        2
    );
}
