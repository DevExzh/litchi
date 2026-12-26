use super::*;

#[test]
fn inspection_streams_current_and_versioned_collision_facts() {
    let mut current = component(
        1,
        "preferred-a",
        Some("effective-a"),
        &[(4, UuidBits::new(1, 2))],
        &[(6, 2, Some(5), Some(0)), (18, 2, Some(6), Some(1))],
    );
    bytes_field(&mut current, 7, &data_reference(70, &[(5, 2)], true));
    put_varint_field(&mut current, 20, 81);
    let mut packed = Vec::new();
    put_varint(&mut packed, 82);
    put_varint(&mut packed, 83);
    bytes_field(&mut current, 20, &packed);
    let mut versioned = component(9, "versioned", None, &[(3, UuidBits::new(7, 8))], &[]);
    bytes_field(&mut versioned, 7, &data_reference(71, &[(6, 3)], false));
    let mut source = metadata(10, &[current], &[versioned]);
    put_varint_field(&mut source, 8, 17);
    bytes_field(
        &mut source,
        10,
        &root_data_metadata_reference(90, None, None, true),
    );
    let mut facts = Facts::default();
    let inspection =
        inspect_package_metadata_with_visitor(&source, options(&source), &mut facts).unwrap();
    assert_eq!(inspection.last_object_identifier(), 10);
    assert_eq!(inspection.save_token(), Some(17));
    assert_eq!(inspection.report().input_bytes(), source.len());
    assert_eq!(inspection.report().components_scanned(), 4);
    assert_eq!(inspection.report().references_scanned(), 20);
    assert_eq!(
        facts.components,
        vec![
            (1, "preferred-a".into(), "effective-a".into(), true),
            (9, "versioned".into(), "versioned".into(), false)
        ]
    );
    assert_eq!(
        facts.uuids,
        vec![
            (1, 4, UuidBits::new(1, 2), true),
            (9, 3, UuidBits::new(7, 8), false)
        ]
    );
    assert_eq!(
        facts.references,
        vec![
            (1, 2, Some(5), Some(false), false, false),
            (1, 2, Some(6), Some(true), true, false)
        ]
    );
    assert_eq!(
        facts.data_references,
        vec![(1, 70, 1, true, true), (9, 71, 1, false, false)]
    );
    assert_eq!(
        facts.data_owners,
        vec![(1, 70, 5, 2, true, false), (9, 71, 6, 3, false, false)]
    );
    assert_eq!(
        facts.ambiguous,
        vec![(1, 81, true), (1, 82, true), (1, 83, true)]
    );
    assert_eq!(facts.root_maps, vec![(90, true)]);
}

#[test]
fn inspection_notifies_unknown_root_component_and_nested_metadata_fields() {
    let mut current = component(1, "preferred-a", Some("effective-a"), &[], &[]);
    // Unknown component-header field.
    put_varint_field(&mut current, 50, 7);

    // Unknown field inside an external-reference record.
    let mut external = external_reference(2, Some(5), Some(0));
    put_varint_field(&mut external, 4, 9);
    bytes_field(&mut current, 6, &external);

    // Unknown field inside an object-UUID record and its nested UUID.
    let mut uuid = Vec::new();
    put_varint_field(&mut uuid, 1, 1);
    let mut uuid_value = Vec::new();
    put_varint_field(&mut uuid_value, 1, 2);
    put_varint_field(&mut uuid_value, 2, 3);
    put_varint_field(&mut uuid_value, 4, 9);
    bytes_field(&mut uuid, 2, &uuid_value);
    bytes_field(&mut current, 11, &uuid);

    // Unknown fields in both the data-reference and owner records.
    let mut data_reference = Vec::new();
    put_varint_field(&mut data_reference, 1, 70);
    put_varint_field(&mut data_reference, 30, 9);
    let mut owner = Vec::new();
    put_varint_field(&mut owner, 1, 5);
    put_varint_field(&mut owner, 2, 2);
    put_varint_field(&mut owner, 3, 9);
    bytes_field(&mut data_reference, 2, &owner);
    bytes_field(&mut current, 7, &data_reference);

    let mut source = Vec::new();
    put_varint_field(&mut source, 1, 10);
    // Schema-known save-token fields must not be reported as unknown while
    // the deliberately unknown records below still exercise the callback.
    put_varint_field(&mut source, 8, 11);
    put_varint_field(&mut current, 12, 13);
    bytes_field(&mut source, 3, &current);
    // Unknown root field.
    put_varint_field(&mut source, 50, 7);
    // Unknown field inside the root data-metadata-map reference.
    bytes_field(
        &mut source,
        10,
        &root_data_metadata_reference(90, None, None, true),
    );

    let mut facts = Facts::default();
    inspect_package_metadata_with_visitor(&source, options(&source), &mut facts).unwrap();
    // Seven deliberately unknown fields are distributed across root,
    // component, reference, UUID, data-reference, owner, and root-map
    // records.  The exact count proves each projection branch reports
    // unknown data without treating known component records as unknown.
    assert_eq!(facts.unknown_fields, 7);
    assert_eq!(
        facts.references,
        vec![(1, 2, Some(5), Some(false), false, true)]
    );
}

#[derive(Default)]
struct CallbackCount(usize);

impl PackageMetadataVisitor for CallbackCount {
    fn visit_component(&mut self, _component: ComponentDescriptor<'_>) -> Result<(), RewriteError> {
        self.0 += 1;
        Ok(())
    }

    fn visit_object_uuid(
        &mut self,
        _binding: ObjectUuidDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        self.0 += 1;
        Ok(())
    }

    fn visit_external_reference(
        &mut self,
        _reference: ExternalReferenceDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        self.0 += 1;
        Ok(())
    }
}

#[derive(Default)]
struct AllocationRefusingVisitor {
    components: usize,
}

impl PackageMetadataVisitor for AllocationRefusingVisitor {
    fn visit_component(&mut self, _component: ComponentDescriptor<'_>) -> Result<(), RewriteError> {
        self.components += 1;
        Err(RewriteError::allocation(2))
    }
}

#[test]
fn visitor_allocation_failure_is_forwarded_without_following_observations() {
    let source = metadata(
        10,
        &[
            component(1, "a.iwa", None, &[], &[]),
            component(2, "b.iwa", None, &[], &[]),
        ],
        &[],
    );
    let before = source.clone();
    let mut visitor = AllocationRefusingVisitor::default();
    let error =
        inspect_package_metadata_with_visitor(&source, options(&source), &mut visitor).unwrap_err();

    assert_eq!(visitor.components, 1);
    assert_eq!(error.allocation_request(), Some(2));
    assert_eq!(source, before);
}

#[test]
fn inspection_preflights_every_limit_before_callbacks() {
    let source = metadata(
        10,
        &[
            component(
                1,
                "a.iwa",
                None,
                &[(4, UuidBits::new(1, 2))],
                &[(6, 2, Some(5), Some(0))],
            ),
            component(2, "b.iwa", None, &[], &[]),
        ],
        &[],
    );
    let mut baseline_visitor = CallbackCount::default();
    let report =
        inspect_package_metadata_with_visitor(&source, options(&source), &mut baseline_visitor)
            .unwrap()
            .report();
    let exact = RewriteOptions::new(
        source.len(),
        0,
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        0,
    );
    assert!(
        inspect_package_metadata_with_visitor(&source, exact, &mut CallbackCount::default())
            .is_ok()
    );
    let limits = [
        RewriteOptions::new(
            source.len() - 1,
            0,
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            0,
        ),
        RewriteOptions::new(
            source.len(),
            0,
            report.fields() - 1,
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            0,
        ),
        RewriteOptions::new(
            source.len(),
            0,
            report.fields(),
            report.work_bytes() - 1,
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned(),
            0,
        ),
        RewriteOptions::new(
            source.len(),
            0,
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned() - 1,
            report.references_scanned(),
            0,
        ),
        RewriteOptions::new(
            source.len(),
            0,
            report.fields(),
            report.work_bytes(),
            report.max_depth(),
            report.components_scanned(),
            report.references_scanned() - 1,
            0,
        ),
    ];
    for limited in limits {
        let mut visitor = CallbackCount::default();
        let error =
            inspect_package_metadata_with_visitor(&source, limited, &mut visitor).unwrap_err();
        assert!(error.resource_limit().is_some());
        assert_eq!(visitor.0, 0);
    }
}

fn many_components(count: usize) -> Vec<u8> {
    let mut source = Vec::new();
    put_varint_field(&mut source, 1, 20_000);
    for index in 1..=count {
        let locator = format!("component-{index}.iwa");
        bytes_field(
            &mut source,
            3,
            &component(index as u64, &locator, None, &[], &[]),
        );
    }
    source
}

#[test]
fn four_thousand_to_eight_thousand_components_scale_linearly() {
    fn run(count: usize) -> (RewriteReport, RewriteReport) {
        let source = many_components(count);
        let locator = "component-1.iwa";
        let addition = [ObjectUuidAddition::new(
            ComponentSelector::new(1, locator),
            20_001,
            UuidBits::new(91, 92),
        )];
        let rewrite = rewrite_package_metadata(
            &source,
            Batch::new(20_000, 20_001, &addition, &[]),
            options(&source),
        )
        .unwrap()
        .report();
        let inspection =
            inspect_package_metadata_with_visitor(&source, options(&source), &mut Facts::default())
                .unwrap()
                .report();
        (rewrite, inspection)
    }
    let (four_rewrite, four_inspect) = run(4_096);
    let (eight_rewrite, eight_inspect) = run(8_192);
    for (four, eight) in [(four_rewrite, eight_rewrite), (four_inspect, eight_inspect)] {
        assert_eq!(eight.components_scanned(), four.components_scanned() * 2);
        assert!(eight.fields() * 100 <= four.fields() * 220);
        assert!(eight.work_bytes() * 100 <= four.work_bytes() * 220);
        assert!(eight.references_scanned() * 100 <= four.references_scanned() * 220);
        assert!(eight.allocations() * 100 <= four.allocations().max(1) * 220);
    }
}
