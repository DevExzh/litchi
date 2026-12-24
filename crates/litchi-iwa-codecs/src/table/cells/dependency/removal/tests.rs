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

fn key(output: &mut Vec<u8>, field: u32, wire_type: u8) {
    varint(output, (u64::from(field) << 3) | u64::from(wire_type));
}

fn v(output: &mut Vec<u8>, field: u32, value: u64) {
    key(output, field, 0);
    varint(output, value);
}

fn b(output: &mut Vec<u8>, field: u32, payload: &[u8]) {
    key(output, field, 2);
    varint(output, u64::try_from(payload.len()).unwrap());
    output.extend_from_slice(payload);
}

fn reference(identifier: u64) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, identifier);
    output
}

fn uuid(seed: u64) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, seed);
    v(&mut output, 2, seed + 1);
    output
}

fn cfuuid(seed: u64) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 2, seed as u32 as u64);
    v(&mut output, 3, (seed >> 32) as u32 as u64);
    v(&mut output, 4, (seed + 1) as u32 as u64);
    v(&mut output, 5, ((seed + 1) >> 32) as u32 as u64);
    output
}

fn owner_map_entry(internal_owner_id: u32, seed: u64) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, u64::from(internal_owner_id));
    b(&mut output, 2, &cfuuid(seed));
    output
}

fn tracker() -> Vec<u8> {
    let mut map = Vec::new();
    b(&mut map, 1, &owner_map_entry(7, 70));
    b(&mut map, 1, &owner_map_entry(8, 80));
    v(&mut map, 2, 999);
    let mut output = Vec::new();
    b(&mut output, 3, &map);
    v(&mut output, 5, 3);
    b(&mut output, 6, &reference(101));
    b(&mut output, 6, &reference(102));
    b(&mut output, 6, &reference(103));
    output
}

fn tracker_with_owner_count(count: usize) -> Vec<u8> {
    let mut map = Vec::new();
    let mut output = Vec::new();
    for index in 0..count {
        let internal = u32::try_from(index + 1).unwrap();
        b(&mut map, 1, &owner_map_entry(internal, 70 + index as u64));
    }
    b(&mut output, 3, &map);
    v(&mut output, 5, u64::try_from(count).unwrap());
    for index in 0..count {
        b(
            &mut output,
            6,
            &reference(u64::try_from(index + 1).unwrap()),
        );
    }
    output
}

fn engine() -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 90, 9000);
    b(&mut output, 2, &tracker());
    b(&mut output, 91, b"unknown");
    output
}

fn engine_with_owner_count(count: usize) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 90, 9000);
    b(&mut output, 2, &tracker_with_owner_count(count));
    b(&mut output, 91, b"unknown");
    output
}

fn expanded_edges() -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, 1);
    v(&mut output, 1, 2);
    v(&mut output, 2, 3);
    v(&mut output, 2, 4);
    v(&mut output, 3, 10);
    v(&mut output, 3, 11);
    v(&mut output, 4, 20);
    v(&mut output, 4, 21);
    v(&mut output, 5, 7);
    v(&mut output, 5, 8);
    output
}

fn expanded_edges_for(owners: &[u32]) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, 1);
    v(&mut output, 1, 2);
    v(&mut output, 2, 3);
    v(&mut output, 2, 4);
    for (index, owner) in owners.iter().copied().enumerate() {
        let index = u32::try_from(index).unwrap();
        v(&mut output, 3, u64::from(10 + index));
        v(&mut output, 4, u64::from(20 + index));
        v(&mut output, 5, u64::from(owner));
    }
    b(&mut output, 99, b"edge-unknown");
    output
}

fn packed(output: &mut Vec<u8>, field: u32, values: &[u32]) {
    let mut payload = Vec::new();
    for value in values {
        varint(&mut payload, u64::from(*value));
    }
    b(output, field, &payload);
}

fn packed_expanded_edges() -> Vec<u8> {
    let mut output = Vec::new();
    packed(&mut output, 1, &[1, 2]);
    packed(&mut output, 2, &[3, 4]);
    packed(&mut output, 3, &[10, 11]);
    packed(&mut output, 4, &[20, 21]);
    packed(&mut output, 5, &[7, 8]);
    b(&mut output, 99, b"packed-unknown");
    output
}

fn malformed_expanded_edges() -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, 1);
    v(&mut output, 2, 2);
    v(&mut output, 3, 10);
    v(&mut output, 3, 11);
    v(&mut output, 4, 20);
    v(&mut output, 5, 7);
    v(&mut output, 5, 8);
    output
}

fn cell_record(edges: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, 1);
    v(&mut output, 2, 2);
    b(&mut output, 6, edges);
    output
}

fn owner(edges: &[u8]) -> Vec<u8> {
    let mut cells = Vec::new();
    b(&mut cells, 1, &cell_record(edges));
    let mut output = Vec::new();
    b(&mut output, 1, &uuid(10));
    v(&mut output, 2, 7);
    b(&mut output, 4, &cells);
    output
}

fn tile(edges: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    v(&mut output, 1, 7);
    v(&mut output, 2, 0);
    v(&mut output, 3, 0);
    b(&mut output, 4, &cell_record(edges));
    output
}

fn options(source: &[u8]) -> DecodeOptions {
    DecodeOptions::new(
        source.len().saturating_add(128),
        20_000,
        source.len().saturating_mul(64).max(1),
        64,
        20_000,
        20_000,
    )
}

fn options_with_work(source: &[u8], work: usize) -> DecodeOptions {
    options_with_limits(source, 20_000, work, 64, 20_000, 20_000)
}

fn options_with_limits(
    source: &[u8],
    fields: usize,
    work: usize,
    recursion: u32,
    references: usize,
    text: usize,
) -> DecodeOptions {
    DecodeOptions::new(
        source.len().saturating_add(128),
        fields,
        work,
        recursion,
        references,
        text,
    )
}

#[derive(Default)]
struct EdgeValues {
    values: [Vec<u32>; 5],
}

impl DependencyVisitor for EdgeValues {
    fn visit_expanded_edge_component(
        &mut self,
        component: ExpandedEdgeComponent,
    ) -> Result<(), DecodeError> {
        let index = match component.kind() {
            ExpandedEdgeKind::LocalRow => 0,
            ExpandedEdgeKind::LocalColumn => 1,
            ExpandedEdgeKind::ExternalRow => 2,
            ExpandedEdgeKind::ExternalColumn => 3,
            ExpandedEdgeKind::InternalOwner => 4,
        };
        self.values[index].push(component.value());
        Ok(())
    }
}

fn owner_edge_values(source: &[u8]) -> [Vec<u32>; 5] {
    let mut values = EdgeValues::default();
    decode_formula_owner_dependencies_with_visitor(source, options(source), &mut values).unwrap();
    values.values
}

#[test]
fn engine_owner_removal_prunes_refs_map_and_count_preserving_unknowns() {
    let source = engine();
    let (rewritten, report) =
        rewrite_calculation_engine_owner_removal(&source, &[102], &[7], 1, options(&source))
            .unwrap();
    assert_eq!(report.removed_values(), 2);
    assert!(rewritten.starts_with(&[0xD0, 0x05]));
    assert!(rewritten.windows(7).any(|window| window == b"unknown"));
    let engine = decode_calculation_engine(&rewritten, options(&rewritten)).unwrap();
    let tracker =
        decode_dependency_tracker(engine.dependency_tracker(), options(&rewritten)).unwrap();
    assert_eq!(tracker.number_of_formulas(), Some(2));
}

#[test]
fn engine_owner_removal_keeps_surviving_map_and_reference_families() {
    let source = engine_with_owner_count(3);
    let (rewritten, report) =
        rewrite_calculation_engine_owner_removal(&source, &[2], &[2], 1, options(&source)).unwrap();
    assert_eq!(report.removed_values(), 2);
    assert!(
        rewritten
            .windows(owner_map_entry(1, 70).len())
            .any(|window| window == owner_map_entry(1, 70))
    );
    assert!(
        rewritten
            .windows(owner_map_entry(3, 72).len())
            .any(|window| window == owner_map_entry(3, 72))
    );
    assert!(
        !rewritten
            .windows(owner_map_entry(2, 71).len())
            .any(|window| window == owner_map_entry(2, 71))
    );
    assert!(
        rewritten
            .windows(reference(1).len())
            .any(|window| window == reference(1))
    );
    assert!(
        rewritten
            .windows(reference(3).len())
            .any(|window| window == reference(3))
    );
    assert!(
        !rewritten
            .windows(reference(2).len())
            .any(|window| window == reference(2))
    );
}

#[test]
fn inline_and_tiled_edge_removal_keeps_parallel_edge_arrays_valid() {
    let edges = expanded_edges();
    let owner_source = owner(&edges);
    let (owner_rewritten, owner_report) =
        rewrite_formula_owner_cell_edges(&owner_source, &[7], options(&owner_source)).unwrap();
    assert_eq!(owner_report.removed_values(), 1);
    decode_formula_owner_dependencies(&owner_rewritten, options(&owner_rewritten)).unwrap();
    assert!(owner_rewritten.len() < owner_source.len());

    let tile_source = tile(&edges);
    let (tile_rewritten, tile_report) =
        rewrite_cell_record_tile_edges(&tile_source, &[7], options(&tile_source)).unwrap();
    assert_eq!(tile_report.removed_values(), 1);
    decode_cell_record_tile(&tile_rewritten, options(&tile_rewritten)).unwrap();
    assert!(tile_rewritten.len() < tile_source.len());
}

#[test]
fn malformed_owner_map_entry_is_rejected_before_rewrite() {
    let mut map = Vec::new();
    let mut malformed = Vec::new();
    v(&mut malformed, 1, 7);
    b(&mut map, 1, &malformed);
    let mut tracker = Vec::new();
    b(&mut tracker, 3, &map);
    v(&mut tracker, 5, 0);
    let mut source = Vec::new();
    b(&mut source, 2, &tracker);
    assert!(
        rewrite_calculation_engine_owner_removal(&source, &[], &[], 0, options(&source)).is_err()
    );
}

#[test]
fn mixed_and_all_expanded_edge_removals_preserve_parallel_arrays_and_unknowns() {
    let edges = expanded_edges_for(&[7, 8, 9]);
    let source = owner(&edges);
    let (mixed, mixed_report) =
        rewrite_formula_owner_cell_edges(&source, &[8], options(&source)).unwrap();
    assert_eq!(mixed_report.removed_values(), 1);
    assert!(
        mixed
            .windows(b"edge-unknown".len())
            .any(|window| window == b"edge-unknown")
    );
    let values = owner_edge_values(&mixed);
    assert_eq!(values[0], vec![1, 2]);
    assert_eq!(values[1], vec![3, 4]);
    assert_eq!(values[2], vec![10, 12]);
    assert_eq!(values[3], vec![20, 22]);
    assert_eq!(values[4], vec![7, 9]);

    let (all, all_report) =
        rewrite_formula_owner_cell_edges(&source, &[7, 8, 9], options(&source)).unwrap();
    assert_eq!(all_report.removed_values(), 3);
    let values = owner_edge_values(&all);
    assert_eq!(values[0], vec![1, 2]);
    assert_eq!(values[1], vec![3, 4]);
    assert!(values[2].is_empty());
    assert!(values[3].is_empty());
    assert!(values[4].is_empty());
}

#[test]
fn packed_expanded_edge_removal_preserves_packed_input_and_unknowns() {
    let edges = packed_expanded_edges();
    let source = owner(&edges);
    let (rewritten, report) =
        rewrite_formula_owner_cell_edges(&source, &[7], options(&source)).unwrap();
    assert_eq!(report.removed_values(), 1);
    assert!(
        rewritten
            .windows(b"packed-unknown".len())
            .any(|window| window == b"packed-unknown")
    );
    let values = owner_edge_values(&rewritten);
    assert_eq!(values[0], vec![1, 2]);
    assert_eq!(values[1], vec![3, 4]);
    assert_eq!(values[2], vec![11]);
    assert_eq!(values[3], vec![21]);
    assert_eq!(values[4], vec![8]);
}

#[test]
fn malformed_expanded_edge_cardinality_fails_before_rewrite() {
    let edges = malformed_expanded_edges();
    let source = owner(&edges);
    assert!(rewrite_formula_owner_cell_edges(&source, &[7], options(&source)).is_err());

    let tile_source = tile(&edges);
    assert!(rewrite_cell_record_tile_edges(&tile_source, &[7], options(&tile_source)).is_err());
}

#[test]
fn aggregate_work_limits_refuse_before_candidate_and_accept_exact_requirement() {
    let source = engine();
    let high = options(&source);
    let plan = prepare_calculation_engine_owner_removal(&source, &[102], &[7], 1, high).unwrap();
    let required = plan.requirements().rewrite_work_bytes();
    assert!(required > 0);

    let zero = rewrite_calculation_engine_owner_removal(
        &source,
        &[102],
        &[7],
        1,
        options_with_work(&source, 0),
    )
    .unwrap_err();
    assert!(matches!(
        zero.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));

    let under =
        execute_calculation_engine_owner_removal(plan, options_with_work(&source, required - 1))
            .unwrap_err();
    assert!(matches!(
        under.resource_limit(),
        Some(DecodeLimit::Work {
            observed,
            maximum
        }) if observed == required && maximum == required - 1
    ));

    let exact_options = options_with_work(&source, required);
    let exact_plan =
        prepare_calculation_engine_owner_removal(&source, &[102], &[7], 1, exact_options).unwrap();
    let (_rewritten, report) =
        execute_calculation_engine_owner_removal(exact_plan, exact_options).unwrap();
    assert_eq!(report.rewrite_work_bytes(), required);
}

#[test]
fn edge_rewrites_accept_exact_aggregate_work_and_reject_one_byte_under() {
    let owner_source = owner(&expanded_edges_for(&[7, 8, 9]));
    let high = options(&owner_source);
    let owner_plan = prepare_formula_owner_cell_edges_removal(&owner_source, &[8], high).unwrap();
    let owner_required = owner_plan.requirements().rewrite_work_bytes();
    let owner_under = execute_formula_owner_cell_edges_removal(
        owner_plan,
        options_with_work(&owner_source, owner_required - 1),
    )
    .unwrap_err();
    assert!(matches!(
        owner_under.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let owner_exact_options = options_with_work(&owner_source, owner_required);
    let owner_exact_plan =
        prepare_formula_owner_cell_edges_removal(&owner_source, &[8], owner_exact_options).unwrap();
    execute_formula_owner_cell_edges_removal(owner_exact_plan, owner_exact_options).unwrap();

    let tile_source = tile(&expanded_edges_for(&[7, 8, 9]));
    let high = options(&tile_source);
    let tile_plan = prepare_cell_record_tile_edges_removal(&tile_source, &[8], high).unwrap();
    let tile_required = tile_plan.requirements().rewrite_work_bytes();
    let tile_under = execute_cell_record_tile_edges_removal(
        tile_plan,
        options_with_work(&tile_source, tile_required - 1),
    )
    .unwrap_err();
    assert!(matches!(
        tile_under.resource_limit(),
        Some(DecodeLimit::Work { .. })
    ));
    let tile_exact_options = options_with_work(&tile_source, tile_required);
    let tile_exact_plan =
        prepare_cell_record_tile_edges_removal(&tile_source, &[8], tile_exact_options).unwrap();
    execute_cell_record_tile_edges_removal(tile_exact_plan, tile_exact_options).unwrap();
}

#[test]
fn larger_nested_rewrites_stay_within_prepared_work_upper_bounds() {
    let owners = (1..=128).collect::<Vec<_>>();
    let owner_source = owner(&expanded_edges_for(&owners));
    let high = options_with_limits(
        &owner_source,
        20_000,
        owner_source.len().saturating_mul(256),
        64,
        20_000,
        20_000,
    );
    let plan = prepare_formula_owner_cell_edges_removal(&owner_source, &[64], high).unwrap();
    let required = plan.requirements().rewrite_work_bytes();
    let exact_options = options_with_work(&owner_source, required);
    let exact_plan =
        prepare_formula_owner_cell_edges_removal(&owner_source, &[64], exact_options).unwrap();
    execute_formula_owner_cell_edges_removal(exact_plan, exact_options).unwrap();

    let engine_source = engine_with_owner_count(128);
    let high = options_with_limits(
        &engine_source,
        20_000,
        engine_source.len().saturating_mul(256),
        64,
        20_000,
        20_000,
    );
    let plan =
        prepare_calculation_engine_owner_removal(&engine_source, &[64], &[64], 1, high).unwrap();
    let required = plan.requirements().rewrite_work_bytes();
    let exact_options = options_with_work(&engine_source, required);
    let exact_plan =
        prepare_calculation_engine_owner_removal(&engine_source, &[64], &[64], 1, exact_options)
            .unwrap();
    execute_calculation_engine_owner_removal(exact_plan, exact_options).unwrap();
}

#[test]
fn prepared_subordinate_resource_limits_are_checked_before_candidate() {
    let source = engine();
    let high = options(&source);
    let plan = prepare_calculation_engine_owner_removal(&source, &[102], &[7], 1, high).unwrap();
    let requirements = plan.requirements();

    let fields = execute_calculation_engine_owner_removal(
        plan,
        options_with_limits(
            &source,
            requirements.result_fields() - 1,
            requirements.rewrite_work_bytes(),
            64,
            20_000,
            20_000,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let plan = prepare_calculation_engine_owner_removal(&source, &[102], &[7], 1, high).unwrap();
    let requirements = plan.requirements();
    let nesting = execute_calculation_engine_owner_removal(
        plan,
        options_with_limits(
            &source,
            20_000,
            requirements.rewrite_work_bytes(),
            requirements.result_max_depth().saturating_sub(1).max(1),
            20_000,
            20_000,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        nesting.resource_limit(),
        Some(DecodeLimit::Nesting { .. })
    ));

    let plan = prepare_calculation_engine_owner_removal(&source, &[102], &[7], 1, high).unwrap();
    let requirements = plan.requirements();
    let references = execute_calculation_engine_owner_removal(
        plan,
        options_with_limits(
            &source,
            20_000,
            requirements.rewrite_work_bytes(),
            64,
            requirements.result_references() - 1,
            20_000,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        references.resource_limit(),
        Some(DecodeLimit::References { .. })
    ));

    let owner_source = owner(&expanded_edges_for(&[7, 8, 9]));
    let plan =
        prepare_formula_owner_cell_edges_removal(&owner_source, &[8], options(&owner_source))
            .unwrap();
    let requirements = plan.requirements();
    let fields = execute_formula_owner_cell_edges_removal(
        plan,
        options_with_limits(
            &owner_source,
            requirements.result_fields() - 1,
            requirements.rewrite_work_bytes(),
            64,
            20_000,
            20_000,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));

    let tile_source = tile(&expanded_edges_for(&[7, 8, 9]));
    let plan =
        prepare_cell_record_tile_edges_removal(&tile_source, &[8], options(&tile_source)).unwrap();
    let requirements = plan.requirements();
    let fields = execute_cell_record_tile_edges_removal(
        plan,
        options_with_limits(
            &tile_source,
            requirements.result_fields() - 1,
            requirements.rewrite_work_bytes(),
            64,
            20_000,
            20_000,
        ),
    )
    .unwrap_err();
    assert!(matches!(
        fields.resource_limit(),
        Some(DecodeLimit::Fields { .. })
    ));
}
