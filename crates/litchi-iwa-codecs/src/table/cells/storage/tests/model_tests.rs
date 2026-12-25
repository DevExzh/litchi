use super::*;

#[test]
fn model_store_and_private_lazy_views_have_full_parity() {
    let store = minimal_store();
    let mut model = Vec::new();
    b(&mut model, 1, b"T-1");
    b(&mut model, 4, &store);
    v(&mut model, 6, 10);
    v(&mut model, 7, 20);
    b(&mut model, 8, b"Table");
    b(&mut model, 34, &reference(40));
    b(&mut model, 85, &reference(85));
    let (snapshot, report) = decode_table_model_with_report(&model, options(&model)).unwrap();
    assert_eq!(snapshot.table_id(), "T-1");
    assert_eq!(snapshot.table_name(), "Table");
    assert_eq!(snapshot.number_of_rows(), 10);
    assert_eq!(snapshot.number_of_columns(), 20);
    assert_eq!(snapshot.pivot_owner().unwrap().identifier(), 85);
    assert_eq!(report.source_bytes(), model.len());
    assert_eq!(report.references(), 7);
    assert_eq!(
        report.reference_bytes(),
        reference(7).len() * 5 + reference(40).len() + reference(85).len()
    );
    assert!(report.work_bytes() > model.len() * 2);
    assert_eq!(report.max_depth(), 3);
}

#[test]
fn combined_model_store_projection_streams_tiles_without_reparse() {
    let mut tile_record = Vec::new();
    v(&mut tile_record, 1, 3);
    b(&mut tile_record, 2, &reference(77));
    let mut tile_storage = Vec::new();
    b(&mut tile_storage, 1, &tile_record);
    v(&mut tile_storage, 2, 256);

    let mut store = minimal_store();
    let empty_tile_field = [0x1a, 0x00];
    let position = store
        .windows(empty_tile_field.len())
        .position(|window| window == empty_tile_field)
        .unwrap();
    store.splice(
        position..position + empty_tile_field.len(),
        core::iter::once(0x1a)
            .chain(core::iter::once(u8::try_from(tile_storage.len()).unwrap()))
            .chain(tile_storage.iter().copied()),
    );
    let mut model = Vec::new();
    b(&mut model, 1, b"T-1");
    b(&mut model, 4, &store);
    v(&mut model, 6, 10);
    v(&mut model, 7, 20);
    b(&mut model, 8, b"Table");

    #[derive(Default)]
    struct Routes(Vec<(u32, u64)>);
    impl StorageVisitor for Routes {
        fn visit_tile_reference(
            &mut self,
            record: TileReferenceRecord<'_>,
        ) -> Result<(), DecodeError> {
            self.0
                .push((record.tile_id(), record.reference().identifier()));
            Ok(())
        }
    }

    let mut routes = Routes::default();
    let (projection, report) =
        decode_table_model_with_data_store_and_visitor(&model, options(&model), &mut routes)
            .unwrap();
    assert_eq!(projection.model().table_name(), "Table");
    assert_eq!(projection.data_store().tiles(), tile_storage.as_slice());
    assert_eq!(projection.data_store().string_table().identifier(), 7);
    assert_eq!(routes.0, [(3, 77)]);
    assert_eq!(report.source_bytes(), model.len());
}

#[test]
fn strict_projection_exposes_all_table_owned_storage_roots() {
    let mut store = minimal_store();
    append_optional_store_references(&mut store);
    v(&mut store, 14, 4);

    let mut model = Vec::new();
    b(&mut model, 1, b"T-1");
    b(&mut model, 4, &store);
    v(&mut model, 6, 10);
    v(&mut model, 7, 20);
    b(&mut model, 8, b"Table");
    b(&mut model, 46, &reference(146));
    b(&mut model, 49, &reference(149));
    let before = model.clone();

    let (projection, _report) =
        decode_table_model_with_data_store_and_visitor(&model, options(&model), &mut ()).unwrap();
    let model_snapshot = projection.model();
    let store_snapshot = projection.data_store();

    assert_eq!(
        model_snapshot.base_column_row_uids().unwrap().identifier(),
        146
    );
    assert_eq!(model_snapshot.stroke_sidecar().unwrap().identifier(), 149);
    assert_eq!(store_snapshot.column_headers().identifier(), 7);
    assert_eq!(store_snapshot.string_table().identifier(), 7);
    assert_eq!(store_snapshot.style_table().identifier(), 7);
    assert_eq!(store_snapshot.formula_table().identifier(), 7);
    assert_eq!(store_snapshot.format_table_pre_bnc().identifier(), 7);
    assert_eq!(store_snapshot.storage_version_pre_bnc(), Some(4));
    assert_eq!(
        store_snapshot.formula_error_table().unwrap().identifier(),
        112
    );
    assert_eq!(store_snapshot.merge_region_map().unwrap().identifier(), 113);
    assert_eq!(
        store_snapshot
            .deprecated_custom_format_table()
            .unwrap()
            .identifier(),
        115
    );
    assert_eq!(
        store_snapshot
            .multiple_choice_list_format_table()
            .unwrap()
            .identifier(),
        116
    );
    assert_eq!(store_snapshot.rich_text_table().unwrap().identifier(), 117);
    assert_eq!(
        store_snapshot
            .conditional_style_table()
            .unwrap()
            .identifier(),
        118
    );
    assert_eq!(
        store_snapshot.comment_storage_table().unwrap().identifier(),
        119
    );
    assert_eq!(
        store_snapshot
            .import_warning_set_table()
            .unwrap()
            .identifier(),
        120
    );
    assert_eq!(
        store_snapshot
            .control_cell_spec_table()
            .unwrap()
            .identifier(),
        121
    );
    assert_eq!(store_snapshot.format_table().unwrap().identifier(), 122);
    assert_eq!(model, before);
}

#[test]
fn strict_model_requires_table_name_but_keeps_unknown_wire_opaque() {
    let store = minimal_store();
    let mut valid = strict_model(Some(b"Table"));
    // Keep the generated projection's high-numbered known `spill_owner`
    // field (93) out of this unknown-field matrix: `unknown_fields`
    // appends three additional field numbers after its base.
    unknown_fields(&mut valid, 100);
    let before = valid.clone();
    let (snapshot, _) = decode_table_model_with_report(&valid, options(&valid)).unwrap();
    assert_eq!(snapshot.table_name(), "Table");
    assert_eq!(snapshot.base_data_store(), store.as_slice());
    assert_eq!(valid, before);

    let missing = strict_model(None);
    assert!(decode_table_model_with_report(&missing, options(&missing)).is_err());

    let mut wrong_wire = strict_model(None);
    v(&mut wrong_wire, 8, 1);
    assert!(decode_table_model_with_report(&wrong_wire, options(&wrong_wire)).is_err());

    let mut duplicate = strict_model(Some(b"Table"));
    b(&mut duplicate, 8, b"Second");
    assert!(decode_table_model_with_report(&duplicate, options(&duplicate)).is_err());
}

#[test]
fn compatibility_model_store_projection_is_sparse_and_generated_free() {
    // The compatibility envelope intentionally omits the native proto2
    // required metadata and carries an opaque TileStorage payload.  The
    // selected sidecar references use both an empty nested message and a
    // zero identifier, matching generated proto2 defaults while retaining
    // borrowed source slices.
    let mut store = Vec::new();
    b(&mut store, 1, &[0xff]); // unselected/opaque HeaderStorage
    b(&mut store, 1, &[0x80]); // duplicate unselected key is skipped
    b(&mut store, 3, &[0xff]); // nested TileStorage is validated later
    b(&mut store, 4, &[]); // empty Reference => identifier 0
    b(&mut store, 6, &reference(0)); // explicit zero identifier
    b(&mut store, 12, &[]);
    b(&mut store, 17, &[]);
    b(&mut store, 19, &[]);
    unknown_group(&mut store, 90, 91, 0x9000);

    let mut model = Vec::new();
    b(&mut model, 4, &store);
    v(&mut model, 7, 3);
    b(&mut model, 8, b"Sparse");
    b(&mut model, 1, &[0xff]); // unselected table-id wire is opaque
    unknown_group(&mut model, 92, 93, 0x9200);

    let (snapshot, report) =
        decode_table_model_compatibility_with_report(&model, options(&model)).unwrap();
    assert_eq!(snapshot.table_id(), "");
    assert_eq!(snapshot.table_name(), "Sparse");
    assert_eq!(snapshot.number_of_rows(), 0);
    assert_eq!(snapshot.number_of_columns(), 3);
    assert_eq!(snapshot.base_data_store(), store.as_slice());
    assert!(report.fields() > 0);

    let store_options = options(&store);
    let (store_snapshot, _store_report) =
        decode_data_store_compatibility_with_report(&store, store_options).unwrap();
    assert_eq!(store_snapshot.tiles(), &[0xff]);
    assert_eq!(store_snapshot.string_table().identifier(), 0);
    assert_eq!(store_snapshot.formula_table().identifier(), 0);
    assert_eq!(
        store_snapshot
            .formula_error_table()
            .expect("explicit empty optional reference")
            .identifier(),
        0
    );
    assert_eq!(
        store_snapshot
            .rich_text_table()
            .expect("explicit empty optional reference")
            .identifier(),
        0
    );
    assert_eq!(
        store_snapshot
            .comment_storage_table()
            .expect("explicit empty optional reference")
            .identifier(),
        0
    );

    // Strict mode still preserves its required-field/Buffa parity
    // contract and therefore does not silently become the compatibility
    // route.
    assert!(decode_table_model_with_report(&model, options(&model)).is_err());

    // The graph-only compatibility route deliberately tightens the two
    // nested ownership containers; arbitrary opaque bodies admitted by
    // this legacy reader remain available only through this sparse API.
    assert!(
        decode_table_model_compatibility_with_strict_storage_and_visitor(
            &model,
            options(&model),
            &mut (),
        )
        .is_err()
    );
}

#[test]
fn compatibility_projection_exposes_optional_storage_roots_and_model_sidecars() {
    let mut store = minimal_store();
    append_optional_store_references(&mut store);
    v(&mut store, 14, 4);

    let mut model = Vec::new();
    b(&mut model, 4, &store);
    v(&mut model, 7, 20);
    b(&mut model, 8, b"Compatibility");
    b(&mut model, 46, &reference(246));
    b(&mut model, 49, &reference(249));
    let before = model.clone();

    let (projection, _report) = decode_table_model_compatibility_with_data_store_and_visitor(
        &model,
        options(&model),
        &mut (),
    )
    .unwrap();
    let model_snapshot = projection.model();
    let store_snapshot = projection.data_store();

    assert_eq!(
        model_snapshot.base_column_row_uids().unwrap().identifier(),
        246
    );
    assert_eq!(model_snapshot.stroke_sidecar().unwrap().identifier(), 249);
    assert_eq!(store_snapshot.column_headers().identifier(), 7);
    assert_eq!(store_snapshot.string_table().identifier(), 7);
    assert_eq!(store_snapshot.style_table().identifier(), 7);
    assert_eq!(store_snapshot.formula_table().identifier(), 7);
    assert_eq!(store_snapshot.format_table_pre_bnc().identifier(), 7);
    assert_eq!(store_snapshot.storage_version_pre_bnc(), Some(4));
    assert_eq!(
        store_snapshot.formula_error_table().unwrap().identifier(),
        112
    );
    assert_eq!(store_snapshot.merge_region_map().unwrap().identifier(), 113);
    assert_eq!(
        store_snapshot
            .deprecated_custom_format_table()
            .unwrap()
            .identifier(),
        115
    );
    assert_eq!(
        store_snapshot
            .multiple_choice_list_format_table()
            .unwrap()
            .identifier(),
        116
    );
    assert_eq!(store_snapshot.rich_text_table().unwrap().identifier(), 117);
    assert_eq!(
        store_snapshot
            .conditional_style_table()
            .unwrap()
            .identifier(),
        118
    );
    assert_eq!(
        store_snapshot.comment_storage_table().unwrap().identifier(),
        119
    );
    assert_eq!(
        store_snapshot
            .import_warning_set_table()
            .unwrap()
            .identifier(),
        120
    );
    assert_eq!(
        store_snapshot
            .control_cell_spec_table()
            .unwrap()
            .identifier(),
        121
    );
    assert_eq!(store_snapshot.format_table().unwrap().identifier(), 122);
    assert_eq!(model, before);
}

#[test]
fn compatibility_graph_projection_streams_header_and_tile_references() {
    let mut headers = Vec::new();
    v(&mut headers, 1, 3);
    b(&mut headers, 2, &reference(707));

    let mut tile_record = Vec::new();
    v(&mut tile_record, 1, 3);
    b(&mut tile_record, 2, &reference(777));
    let mut tiles = Vec::new();
    b(&mut tiles, 1, &tile_record);
    v(&mut tiles, 2, 256);

    let mut store = Vec::new();
    b(&mut store, 1, &headers);
    b(&mut store, 2, &reference(7));
    b(&mut store, 3, &tiles);
    for field in 4..=6 {
        b(&mut store, field, &reference(7));
    }
    v(&mut store, 7, 1);
    v(&mut store, 8, 2);
    b(&mut store, 9, &[]);
    b(&mut store, 10, &[]);
    b(&mut store, 11, &reference(7));

    let mut model = Vec::new();
    b(&mut model, 4, &store);
    v(&mut model, 6, 10);
    v(&mut model, 7, 20);
    b(&mut model, 8, b"Compatibility graph");
    b(&mut model, 46, &reference(246));
    b(&mut model, 49, &reference(249));
    let before = model.clone();

    #[derive(Default)]
    struct Routes {
        headers: Vec<u64>,
        tiles: Vec<u64>,
    }
    impl StorageVisitor for Routes {
        fn visit_header_bucket(&mut self, record: ReferenceRecord<'_>) -> Result<(), DecodeError> {
            self.headers.push(record.reference().identifier());
            Ok(())
        }

        fn visit_tile_reference(
            &mut self,
            record: TileReferenceRecord<'_>,
        ) -> Result<(), DecodeError> {
            self.tiles.push(record.reference().identifier());
            Ok(())
        }
    }

    let mut routes = Routes::default();
    let (projection, report) = decode_table_model_compatibility_with_strict_storage_and_visitor(
        &model,
        options(&model),
        &mut routes,
    )
    .unwrap();
    assert_eq!(routes.headers, [707]);
    assert_eq!(routes.tiles, [777]);
    assert_eq!(
        projection
            .model()
            .base_column_row_uids()
            .unwrap()
            .identifier(),
        246
    );
    assert_eq!(
        projection.model().stroke_sidecar().unwrap().identifier(),
        249
    );
    assert!(report.references() >= 9);
    assert_eq!(model, before);
}

#[test]
fn rich_text_payload_projection_exposes_nested_storage_reference() {
    let mut source = rich_text_payload(707);
    let mut range = Vec::new();
    v(&mut range, 1, 8);
    v(&mut range, 2, 2);
    b(&mut source, 2, &range);
    let before = source.clone();

    let (snapshot, report) =
        decode_rich_text_payload_with_report(&source, options(&source)).unwrap();
    assert_eq!(snapshot.storage().identifier(), 707);
    assert_eq!(snapshot.range(), Some(range.as_slice()));
    assert_eq!(snapshot.cell_owner(), &[]);
    assert_eq!(report.references(), 1);
    assert_eq!(source, before);

    let mut duplicate = source.clone();
    b(&mut duplicate, 1, &reference(708));
    assert!(decode_rich_text_payload(&duplicate, options(&duplicate)).is_err());

    let mut wrong_wire = rich_text_payload(707);
    v(&mut wrong_wire, 1, 707);
    assert!(decode_rich_text_payload(&wrong_wire, options(&wrong_wire)).is_err());

    let mut missing_cell = Vec::new();
    b(&mut missing_cell, 1, &reference(707));
    assert!(decode_rich_text_payload(&missing_cell, options(&missing_cell)).is_err());

    let zero_storage = rich_text_payload(0);
    assert!(decode_rich_text_payload(&zero_storage, options(&zero_storage)).is_err());
}

#[test]
fn newly_projected_storage_roots_keep_duplicate_and_wire_checks() {
    let mut duplicate_model = strict_model(Some(b"Table"));
    b(&mut duplicate_model, 46, &reference(146));
    b(&mut duplicate_model, 46, &reference(147));
    assert!(decode_table_model_with_report(&duplicate_model, options(&duplicate_model)).is_err());

    let mut wrong_model = strict_model(Some(b"Table"));
    v(&mut wrong_model, 49, 1);
    assert!(decode_table_model_with_report(&wrong_model, options(&wrong_model)).is_err());

    let mut duplicate_store = minimal_store();
    b(&mut duplicate_store, 13, &reference(113));
    b(&mut duplicate_store, 13, &reference(114));
    assert!(decode_data_store_with_report(&duplicate_store, options(&duplicate_store)).is_err());

    let mut wrong_store = minimal_store();
    v(&mut wrong_store, 15, 1);
    assert!(decode_data_store_with_report(&wrong_store, options(&wrong_store)).is_err());

    let mut compatibility_wrong_store = Vec::new();
    v(&mut compatibility_wrong_store, 13, 1);
    assert!(
        decode_data_store_compatibility_with_report(
            &compatibility_wrong_store,
            options(&compatibility_wrong_store)
        )
        .is_err()
    );
}

#[test]
fn compatibility_selected_duplicates_and_wrong_wires_fail() {
    let mut store = Vec::new();
    b(&mut store, 4, &[]);
    b(&mut store, 4, &[]);
    let mut model = Vec::new();
    b(&mut model, 4, &store);
    assert!(decode_table_model_compatibility_with_report(&model, options(&model)).is_err());

    let mut wrong_store = Vec::new();
    v(&mut wrong_store, 4, 0);
    let mut wrong_model = Vec::new();
    b(&mut wrong_model, 4, &wrong_store);
    assert!(
        decode_table_model_compatibility_with_report(&wrong_model, options(&wrong_model)).is_err()
    );
}

#[test]
fn dense_native_keeps_required_and_selected_references_strict() {
    for field in [2, 4, 5, 6, 11] {
        let source = minimal_store_without(field);
        assert!(
            decode_data_store_dense_native_with_report(&source, options(&source)).is_err(),
            "dense-native accepted omitted required datastore field {field}"
        );
    }

    for field in [4, 12, 17, 19] {
        let mut source = minimal_store();
        b(&mut source, field, &[0x80]);
        assert!(
            decode_data_store_dense_native_with_report(&source, options(&source)).is_err(),
            "dense-native accepted malformed selected datastore reference {field}"
        );
    }
}

#[test]
fn dense_native_accepts_valid_store() {
    let source = minimal_store();
    let (snapshot, _report) =
        decode_data_store_dense_native_with_report(&source, options(&source)).unwrap();

    assert_eq!(snapshot.column_headers().identifier(), 7);
    assert_eq!(snapshot.string_table().identifier(), 7);
    assert_eq!(snapshot.style_table().identifier(), 7);
    assert_eq!(snapshot.formula_table().identifier(), 7);
    assert_eq!(snapshot.format_table_pre_bnc().identifier(), 7);
}

#[test]
fn dense_native_accepts_malformed_unselected_reference() {
    let mut source = minimal_store();
    b(&mut source, 13, &[0x80]);

    let (snapshot, _report) =
        decode_data_store_dense_native_with_report(&source, options(&source)).unwrap();
    assert!(snapshot.merge_region_map().is_none());
}

#[test]
fn every_repeated_storage_route_streams_without_retention() {
    let mut counts = Counts::default();
    let mut storage = Vec::new();
    let mut tile_record = Vec::new();
    v(&mut tile_record, 1, 3);
    b(&mut tile_record, 2, &reference(30));
    b(&mut storage, 1, &tile_record);
    b(&mut storage, 1, &tile_record);
    decode_tile_storage_with_visitor(&storage, options(&storage), &mut counts).unwrap();
    let tiles = tile(2);
    decode_tile_with_visitor(&tiles, options(&tiles), &mut counts).unwrap();
    let mut headers = Vec::new();
    v(&mut headers, 1, 1);
    b(&mut headers, 2, &reference(5));
    decode_header_storage_with_visitor(&headers, options(&headers), &mut counts).unwrap();
    let mut header = Vec::new();
    v(&mut header, 1, 0);
    f32_bits(&mut header, 2, 1.0f32.to_bits());
    v(&mut header, 3, 0);
    v(&mut header, 4, 0);
    let mut bucket = Vec::new();
    v(&mut bucket, 1, 1);
    b(&mut bucket, 2, &header);
    b(&mut bucket, 2, &header);
    decode_header_storage_bucket_with_visitor(&bucket, options(&bucket), &mut counts).unwrap();
    let mut entry = Vec::new();
    v(&mut entry, 1, 1);
    v(&mut entry, 2, 1);
    b(&mut entry, 3, b"x");
    let mut list = Vec::new();
    v(&mut list, 1, 1);
    v(&mut list, 2, 2);
    b(&mut list, 3, &entry);
    b(&mut list, 4, &reference(8));
    decode_table_data_list_with_visitor(&list, options(&list), &mut counts).unwrap();
    assert_eq!(
        (
            counts.tiles,
            counts.rows,
            counts.buckets,
            counts.headers,
            counts.entries,
            counts.segments
        ),
        (2, 2, 1, 2, 1, 1)
    );
}
