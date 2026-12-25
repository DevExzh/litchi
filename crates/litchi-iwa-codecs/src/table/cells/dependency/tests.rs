use super::*;

fn varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = u8::try_from(value & 0x7f).unwrap();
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
fn key(output: &mut Vec<u8>, field: u32, wire: u8) {
    varint(output, (u64::from(field) << 3) | u64::from(wire));
}
fn v(output: &mut Vec<u8>, field: u32, value: u64) {
    key(output, field, 0);
    varint(output, value);
}
fn b(output: &mut Vec<u8>, field: u32, value: &[u8]) {
    key(output, field, 2);
    varint(output, u64::try_from(value.len()).unwrap());
    output.extend_from_slice(value);
}
fn fixed32(output: &mut Vec<u8>, field: u32, value: u32) {
    key(output, field, 5);
    output.extend_from_slice(&value.to_le_bytes());
}
fn packed(output: &mut Vec<u8>, field: u32, values: &[u32]) {
    let mut payload = Vec::new();
    for value in values {
        varint(&mut payload, u64::from(*value));
    }
    b(output, field, &payload);
}
fn reference(id: u64) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, id);
    out
}
fn external_reference(id: u64) -> Vec<u8> {
    let mut out = reference(id);
    v(&mut out, 3, 1);
    out
}
fn uuid(seed: u64) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, seed);
    v(&mut out, 2, seed + 1);
    out
}
fn cfuuid_with_bytes_and_words() -> Vec<u8> {
    let mut out = Vec::new();
    b(&mut out, 1, &[0; 16]);
    v(&mut out, 2, 1);
    v(&mut out, 3, 2);
    v(&mut out, 4, 3);
    v(&mut out, 5, 4);
    out
}
fn range_reference_with_table(table: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    b(&mut out, 1, table);
    v(&mut out, 2, 0);
    v(&mut out, 3, 0);
    v(&mut out, 4, 1);
    v(&mut out, 5, 1);
    out
}
fn cell_record(column: u32, row: u32) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, u64::from(column));
    v(&mut out, 2, u64::from(row));
    out
}
fn cell_record_tile(records: usize) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 1, 1);
    v(&mut out, 2, 0);
    v(&mut out, 3, 0);
    for index in 0..records {
        b(&mut out, 4, &cell_record(u32::try_from(index).unwrap(), 0));
    }
    out
}
fn tracker(references: usize) -> Vec<u8> {
    let mut out = Vec::new();
    v(&mut out, 5, u64::try_from(references).unwrap());
    for id in 1..=u64::try_from(references).unwrap() {
        b(&mut out, 6, &reference(id));
    }
    out
}
fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().max(1),
        2_000_000,
        source.len().saturating_mul(24).max(1),
        64,
        20_000,
        0,
    )
}

#[derive(Default)]
struct Counts {
    owners: usize,
    tiled_cells: usize,
    tiled_ranges: usize,
    cells: usize,
    backs: usize,
    ranges: usize,
    edge_components: usize,
}
impl DependencyVisitor for Counts {
    fn visit_formula_owner_dependency(
        &mut self,
        record: ReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        self.owners += 1;
        assert_ne!(record.reference().identifier(), 0);
        Ok(())
    }
    fn visit_tiled_cell_dependency(
        &mut self,
        record: ReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        self.tiled_cells += 1;
        assert_ne!(record.reference().identifier(), 0);
        Ok(())
    }
    fn visit_tiled_range_dependency(
        &mut self,
        record: ReferenceRecord<'_>,
    ) -> Result<(), DecodeError> {
        self.tiled_ranges += 1;
        assert_ne!(record.reference().identifier(), 0);
        Ok(())
    }
    fn visit_cell_record(&mut self, record: CellRecordSnapshot<'_>) -> Result<(), DecodeError> {
        self.cells += 1;
        assert_eq!(record.row(), 0);
        Ok(())
    }
    fn visit_range_back_dependency(
        &mut self,
        record: RangeBackDependencySnapshot<'_>,
    ) -> Result<(), DecodeError> {
        self.backs += 1;
        assert_eq!(record.cell_coord_row(), 1);
        Ok(())
    }
    fn visit_from_to_range(&mut self, record: FromToRangeSnapshot<'_>) -> Result<(), DecodeError> {
        self.ranges += 1;
        assert!(record.from_coord().is_empty());
        Ok(())
    }
    fn visit_expanded_edge_component(
        &mut self,
        _component: ExpandedEdgeComponent,
    ) -> Result<(), DecodeError> {
        self.edge_components += 1;
        Ok(())
    }
}

#[test]
fn calculation_tracker_streams_references_and_crosschecks_buffa() {
    let tracker = tracker(3);
    let mut engine = Vec::new();
    v(&mut engine, 1, 1);
    b(&mut engine, 2, &tracker);
    b(&mut engine, 3, &reference(30));
    b(&mut engine, 12, &reference(120));
    b(&mut engine, 14, &reference(140));
    b(&mut engine, 15, &reference(150));
    let mut counts = Counts::default();
    let (snapshot, report) =
        decode_calculation_engine_with_visitor(&engine, options(&engine), &mut counts).unwrap();
    assert_eq!(snapshot.base_date_1904(), Some(true));
    assert_eq!(snapshot.named_reference_manager().unwrap().identifier(), 30);
    assert_eq!(snapshot.remote_data_store().unwrap().identifier(), 120);
    assert_eq!(snapshot.header_name_manager().unwrap().identifier(), 140);
    assert_eq!(snapshot.refs_to_dirty().unwrap().identifier(), 150);
    assert_eq!(counts.owners, 3);
    assert_eq!(report.references(), 7);
    assert_eq!(report.source_bytes(), engine.len());
    assert!(report.work_bytes() > engine.len() * 2);
}

#[test]
fn formula_owner_streams_inline_and_tiled_dependency_envelopes() {
    let record = cell_record(2, 0);
    let mut cells = Vec::new();
    b(&mut cells, 1, &record);
    let mut back = Vec::new();
    v(&mut back, 1, 1);
    v(&mut back, 2, 2);
    let mut backs = Vec::new();
    b(&mut backs, 2, &back);
    let mut tiled_cells = Vec::new();
    b(&mut tiled_cells, 1, &reference(30));
    let mut tiled_ranges = Vec::new();
    b(&mut tiled_ranges, 1, &reference(31));
    let mut owner = Vec::new();
    b(&mut owner, 1, &uuid(4));
    v(&mut owner, 2, 9);
    v(&mut owner, 3, 2);
    b(&mut owner, 4, &cells);
    b(&mut owner, 5, &backs);
    b(&mut owner, 11, &reference(8));
    b(&mut owner, 12, &uuid(10));
    b(&mut owner, 13, &tiled_cells);
    b(&mut owner, 15, &tiled_ranges);
    let mut counts = Counts::default();
    let (snapshot, report) =
        decode_formula_owner_dependencies_with_visitor(&owner, options(&owner), &mut counts)
            .unwrap();
    assert_eq!(snapshot.internal_formula_owner_id(), 9);
    assert_eq!(snapshot.owner_kind(), Some(2));
    assert_eq!(
        (
            counts.cells,
            counts.backs,
            counts.tiled_cells,
            counts.tiled_ranges
        ),
        (1, 1, 1, 1)
    );
    assert_eq!(report.references(), 3);
    assert_eq!(report.max_depth(), 3);
}

#[test]
fn standalone_cache_roots_preserve_presence_and_stream_records() {
    let record = cell_record(4, 5);
    assert_eq!(
        decode_cell_record(&record, options(&record))
            .unwrap()
            .column(),
        4
    );
    let tile = cell_record_tile(2);
    let mut counts = Counts::default();
    assert_eq!(
        decode_cell_record_tile_with_visitor(&tile, options(&tile), &mut counts)
            .unwrap()
            .0
            .internal_owner_id(),
        1
    );
    assert_eq!(counts.cells, 2);
    let mut back = Vec::new();
    v(&mut back, 1, 2);
    v(&mut back, 2, 3);
    let mut table_range = Vec::new();
    b(&mut table_range, 1, &[]);
    v(&mut table_range, 2, 1);
    v(&mut table_range, 3, 2);
    v(&mut table_range, 4, 3);
    v(&mut table_range, 5, 4);
    b(&mut back, 3, &table_range);
    assert_eq!(
        decode_range_back_dependency(&back, options(&back))
            .unwrap()
            .range_reference(),
        Some(table_range.as_slice())
    );
    let mut rect = Vec::new();
    b(&mut rect, 1, &[]);
    b(&mut rect, 2, &[]);
    let mut pair = Vec::new();
    b(&mut pair, 1, &[]);
    b(&mut pair, 2, &rect);
    let mut range_tile = Vec::new();
    v(&mut range_tile, 1, 7);
    b(&mut range_tile, 2, &pair);
    decode_range_precedents_tile_with_visitor(&range_tile, options(&range_tile), &mut counts)
        .unwrap();
    assert_eq!(counts.ranges, 1);
    assert!(decode_from_to_range(&pair, options(&pair)).is_ok());
}

#[test]
fn expanded_edges_and_typed_ranges_close_formula_cache_routes() {
    let mut edges = Vec::new();
    packed(&mut edges, 1, &[2, 4]);
    v(&mut edges, 2, 3);
    v(&mut edges, 2, 5);
    packed(&mut edges, 3, &[6]);
    packed(&mut edges, 4, &[7]);
    packed(&mut edges, 5, &[8]);
    let mut counts = Counts::default();
    let (snapshot, report) =
        decode_expanded_edges_with_visitor(&edges, options(&edges), &mut counts).unwrap();
    assert_eq!((snapshot.local(), snapshot.external()), (2, 1));
    assert_eq!(counts.edge_components, 7);
    assert!(report.work_bytes() >= edges.len() * 2);

    let mut coordinate = Vec::new();
    fixed32(&mut coordinate, 1, 0x1234_5678);
    v(&mut coordinate, 2, 9);
    v(&mut coordinate, 3, 10);
    let decoded = decode_cell_coordinate(&coordinate, options(&coordinate)).unwrap();
    assert_eq!(decoded.packed_data(), Some(0x1234_5678));
    assert_eq!((decoded.column(), decoded.row()), (Some(9), Some(10)));

    let mut range = Vec::new();
    v(&mut range, 1, 1);
    v(&mut range, 2, 2);
    v(&mut range, 3, 3);
    v(&mut range, 4, 4);
    let mut internal = Vec::new();
    v(&mut internal, 1, 11);
    b(&mut internal, 2, &range);
    let decoded = decode_internal_range_reference(&internal, options(&internal)).unwrap();
    assert_eq!(decoded.owner_id(), 11);
    assert_eq!(decoded.range().bottom_right_row(), 4);

    let mut mismatched = edges.clone();
    v(&mut mismatched, 3, 99);
    assert!(decode_expanded_edges(&mismatched, options(&mismatched)).is_err());
}

#[test]
fn canonical_required_duplicate_bool_and_external_failures_are_closed() {
    let missing = [0x08, 0x01];
    assert!(decode_cell_record(&missing, options(&missing)).is_err());
    let mut duplicate = cell_record(1, 2);
    v(&mut duplicate, 1, 3);
    assert!(decode_cell_record(&duplicate, options(&duplicate)).is_err());
    let mut bool_value = cell_record(1, 2);
    v(&mut bool_value, 4, 2);
    assert!(decode_cell_record(&bool_value, options(&bool_value)).is_err());
    let overlong = [0x88, 0x00, 0x01];
    assert!(decode_cell_record(&overlong, options(&overlong)).is_err());
    let mut bad_tracker = Vec::new();
    b(&mut bad_tracker, 6, &external_reference(2));
    assert!(decode_dependency_tracker(&bad_tracker, options(&bad_tracker)).is_err());

    let dependency_tracker = tracker(0);
    let mut external_header_manager = Vec::new();
    b(&mut external_header_manager, 2, &dependency_tracker);
    b(&mut external_header_manager, 14, &external_reference(14));
    assert!(
        decode_calculation_engine(&external_header_manager, options(&external_header_manager))
            .is_err()
    );
    let mut duplicate_header_manager = Vec::new();
    b(&mut duplicate_header_manager, 2, &dependency_tracker);
    b(&mut duplicate_header_manager, 14, &reference(14));
    b(&mut duplicate_header_manager, 14, &reference(15));
    assert!(
        decode_calculation_engine(
            &duplicate_header_manager,
            options(&duplicate_header_manager)
        )
        .is_err()
    );
    let mut wrong_wire_header_manager = Vec::new();
    b(&mut wrong_wire_header_manager, 2, &dependency_tracker);
    v(&mut wrong_wire_header_manager, 14, 14);
    assert!(
        decode_calculation_engine(
            &wrong_wire_header_manager,
            options(&wrong_wire_header_manager)
        )
        .is_err()
    );
}

#[test]
fn exact_limits_are_inclusive_and_max_minus_one_is_typed() {
    let source = cell_record_tile(4);
    let (_, report) = decode_cell_record_tile_with_report(&source, options(&source)).unwrap();
    let exact = DecodeOptions::new(
        source.len(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.references(),
        0,
    );
    assert!(decode_cell_record_tile(&source, exact).is_ok());
    let fields = decode_cell_record_tile(
        &source,
        DecodeOptions::new(source.len(), report.fields() - 1, usize::MAX, 64, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let work = decode_cell_record_tile(
        &source,
        DecodeOptions::new(source.len(), usize::MAX, report.work_bytes() - 1, 64, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        work.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let nesting = decode_cell_record_tile(
        &source,
        DecodeOptions::new(source.len(), usize::MAX, usize::MAX, 1, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        nesting.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));
}

#[test]
fn cfuuid_rejects_mixed_bytes_and_word_representations() {
    let mixed = range_reference_with_table(&cfuuid_with_bytes_and_words());
    assert!(decode_range_reference(&mixed, options(&mixed)).is_err());

    let bytes_only = range_reference_with_table(&{
        let mut value = Vec::new();
        b(&mut value, 1, &[0; 16]);
        value
    });
    assert!(decode_range_reference(&bytes_only, options(&bytes_only)).is_ok());

    let words_only = range_reference_with_table(&{
        let mut value = Vec::new();
        v(&mut value, 2, 1);
        v(&mut value, 3, 2);
        v(&mut value, 4, 3);
        v(&mut value, 5, 4);
        value
    });
    assert!(decode_range_reference(&words_only, options(&words_only)).is_ok());
}

#[test]
fn wide_4096_to_8192_dependency_routes_scale_linearly_and_preempt() {
    let small_source = cell_record_tile(4096);
    let large_source = cell_record_tile(8192);
    let (_, small) =
        decode_cell_record_tile_with_report(&small_source, options(&small_source)).unwrap();
    let (_, large) =
        decode_cell_record_tile_with_report(&large_source, options(&large_source)).unwrap();
    assert_eq!(large.fields() - 3, 2 * (small.fields() - 3));
    assert!(large.work_bytes() <= small.work_bytes() * 23 / 10 + 32);
    let field_error = decode_cell_record_tile(
        &large_source,
        DecodeOptions::new(large_source.len(), large.fields() - 1, usize::MAX, 64, 0, 0),
    )
    .unwrap_err();
    assert!(matches!(
        field_error.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
    let references = tracker(8192);
    let reference_error = decode_dependency_tracker(
        &references,
        DecodeOptions::new(references.len(), usize::MAX, usize::MAX, 64, 8191, 0),
    )
    .unwrap_err();
    assert!(matches!(
        reference_error.resource_limit(),
        Some(DecodeLimit::References {
            observed: 8192,
            maximum: 8191
        })
    ));
}
