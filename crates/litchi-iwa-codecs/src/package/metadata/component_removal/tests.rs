use super::*;
use crate::package::metadata::PackageMetadataVisitor;

fn key(output: &mut Vec<u8>, number: u32, wire: u8) {
    varint(output, (u64::from(number) << 3) | u64::from(wire));
}

fn varint(output: &mut Vec<u8>, mut value: u64) {
    loop {
        let mut byte = (value & 0x7f) as u8;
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

fn varint_field(number: u32, value: u64) -> Vec<u8> {
    let mut output = Vec::new();
    key(&mut output, number, 0);
    varint(&mut output, value);
    output
}

fn bytes_field(number: u32, payload: &[u8]) -> Vec<u8> {
    let mut output = Vec::new();
    key(&mut output, number, 2);
    varint(
        &mut output,
        u64::try_from(payload.len()).expect("test payload length fits"),
    );
    output.extend_from_slice(payload);
    output
}

fn external_reference(
    target: u64,
    object: Option<u64>,
    weak: Option<bool>,
    unknown: bool,
) -> Vec<u8> {
    let mut output = varint_field(1, target);
    if let Some(object) = object {
        output.extend(varint_field(2, object));
    }
    if let Some(weak) = weak {
        output.extend(varint_field(3, u64::from(weak)));
    }
    if unknown {
        output.extend(varint_field(50, 9));
    }
    output
}

fn component(
    identifier: u64,
    locator: &str,
    current_references: &[Vec<u8>],
    versioned_references: &[Vec<u8>],
    unknown: bool,
) -> Vec<u8> {
    component_with_locator(
        identifier,
        locator,
        None,
        current_references,
        versioned_references,
        unknown,
    )
}

fn component_with_locator(
    identifier: u64,
    preferred_locator: &str,
    locator: Option<&str>,
    current_references: &[Vec<u8>],
    versioned_references: &[Vec<u8>],
    unknown: bool,
) -> Vec<u8> {
    let mut output = varint_field(1, identifier);
    output.extend(bytes_field(2, preferred_locator.as_bytes()));
    if let Some(locator) = locator {
        output.extend(bytes_field(3, locator.as_bytes()));
    }
    for reference in current_references {
        output.extend(bytes_field(6, reference));
    }
    for reference in versioned_references {
        output.extend(bytes_field(18, reference));
    }
    if unknown {
        output.extend(varint_field(50, 0x42));
    }
    output
}

fn metadata(current: &[Vec<u8>], versioned: &[Vec<u8>]) -> Vec<u8> {
    let mut output = varint_field(1, 100);
    for component in current {
        output.extend(bytes_field(3, component));
    }
    for component in versioned {
        output.extend(bytes_field(11, component));
    }
    output.extend(varint_field(60, 7));
    output
}

fn options(source: &[u8]) -> RewriteOptions {
    RewriteOptions::new(
        source.len(),
        source.len().saturating_add(10_000),
        100_000,
        10_000_000,
        16,
        10_000,
        10_000,
        10_000,
    )
}

struct NoopVisitor;

impl PackageMetadataVisitor for NoopVisitor {}

#[test]
fn removes_registration_and_current_and_versioned_incoming_references() {
    let current_reference_to_removed = external_reference(2, Some(22), Some(false), false);
    let current_versioned_reference_to_removed = external_reference(2, Some(23), None, false);
    let versioned_reference_to_removed = external_reference(2, None, Some(true), false);
    let versioned_current_reference_to_removed = external_reference(2, Some(24), None, false);
    let unrelated_reference = external_reference(9, Some(99), None, false);
    let removed = component(2, "b.iwa", &[], &[], true);
    let survivor = component(
        1,
        "a.iwa",
        &[
            current_reference_to_removed.clone(),
            current_versioned_reference_to_removed.clone(),
            unrelated_reference.clone(),
        ],
        &[],
        true,
    );
    let versioned = component(
        3,
        "old.iwa",
        std::slice::from_ref(&versioned_current_reference_to_removed),
        std::slice::from_ref(&versioned_reference_to_removed),
        false,
    );
    let source = metadata(&[survivor, removed.clone()], &[versioned]);
    let selector = ComponentSelector::new(2, "b.iwa");
    let output = rewrite_package_metadata_component_removal(&source, selector, options(&source))
        .expect("component removal should succeed");

    assert!(
        !output
            .bytes()
            .windows(removed.len())
            .any(|window| window == removed)
    );
    assert!(
        !output
            .bytes()
            .windows(current_reference_to_removed.len())
            .any(|window| window == current_reference_to_removed)
    );
    assert!(
        !output
            .bytes()
            .windows(versioned_reference_to_removed.len())
            .any(|window| window == versioned_reference_to_removed)
    );
    assert!(
        !output
            .bytes()
            .windows(current_versioned_reference_to_removed.len())
            .any(|window| window == current_versioned_reference_to_removed)
    );
    assert!(
        !output
            .bytes()
            .windows(versioned_current_reference_to_removed.len())
            .any(|window| window == versioned_current_reference_to_removed)
    );
    assert!(
        output
            .bytes()
            .windows(unrelated_reference.len())
            .any(|window| window == unrelated_reference)
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| { window == [0x90, 0x03, 0x42] })
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| { window == [0xe0, 0x03, 0x07] })
    );

    let mut visitor = NoopVisitor;
    super::super::inspect_package_metadata_with_visitor(
        output.bytes(),
        options(output.bytes()),
        &mut visitor,
    )
    .expect("candidate must strictly re-decode");
}

#[test]
fn prepared_execution_checks_limits_before_candidate_allocation() {
    let source = metadata(
        &[
            component(1, "a.iwa", &[], &[], false),
            component(2, "b.iwa", &[], &[], false),
        ],
        &[],
    );
    let selectors = [ComponentSelector::new(2, "b.iwa")];
    let prepared = prepare_package_metadata_component_removals(
        &source,
        ComponentRemovalBatch::new(&selectors),
        options(&source),
    )
    .expect("preparation should succeed");
    let requirements = prepared.execution_requirements();
    let mut limited = requirements.exact_limits();
    limited.max_output_bytes = requirements.output_bytes() - 1;
    let before = super::super::output_allocations();
    assert!(prepared.execute(limited).is_err());
    assert_eq!(super::super::output_allocations(), before);

    for axis in 0..7 {
        let prepared = prepare_package_metadata_component_removals(
            &source,
            ComponentRemovalBatch::new(&selectors),
            options(&source),
        )
        .expect("preparation should succeed");
        let requirements = prepared.execution_requirements();
        let mut limited = requirements.exact_limits();
        let can_limit = match axis {
            0 if requirements.fields() != 0 => {
                limited.max_fields = requirements.fields() - 1;
                true
            },
            1 if requirements.work_bytes() != 0 => {
                limited.max_work_bytes = requirements.work_bytes() - 1;
                true
            },
            2 if requirements.components() != 0 => {
                limited.max_components = requirements.components() - 1;
                true
            },
            3 if requirements.references() != 0 => {
                limited.max_references = requirements.references() - 1;
                true
            },
            4 if requirements.allocations() != 0 => {
                limited.max_allocations = requirements.allocations() - 1;
                true
            },
            5 if requirements.retained_bytes() != 0 => {
                limited.max_retained_bytes = requirements.retained_bytes() - 1;
                true
            },
            6 if requirements.scratch_bytes() != 0 => {
                limited.max_scratch_bytes = requirements.scratch_bytes() - 1;
                true
            },
            _ => false,
        };
        if can_limit {
            let before = super::super::output_allocations();
            assert!(prepared.execute(limited).is_err());
            assert_eq!(super::super::output_allocations(), before);
        }
    }
}

#[test]
fn rejects_duplicate_current_registration() {
    let duplicate_a = component(2, "b.iwa", &[], &[], false);
    let duplicate_b = component(2, "b.iwa", &[], &[], false);
    let source = metadata(&[duplicate_a, duplicate_b], &[]);
    let error = rewrite_package_metadata_component_removal(
        &source,
        ComponentSelector::new(2, "b.iwa"),
        options(&source),
    )
    .expect_err("duplicate current registration must be refused");
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::DuplicateRemoval)
    );
}

#[test]
fn rejects_versioned_alias() {
    let current = component(2, "b.iwa", &[], &[], false);
    let versioned = component(2, "old-b.iwa", &[], &[], false);
    let source = metadata(&[current], &[versioned]);
    let error = rewrite_package_metadata_component_removal(
        &source,
        ComponentSelector::new(2, "b.iwa"),
        options(&source),
    )
    .expect_err("versioned alias must be refused");
    assert_eq!(
        error.invalid_reason(),
        Some(InvalidReason::VersionedComponent)
    );
}

#[test]
fn rejects_unknown_selected_reference_payload() {
    let reference = external_reference(2, Some(22), Some(false), true);
    let survivor = component(1, "a.iwa", &[reference], &[], false);
    let removed = component(2, "b.iwa", &[], &[], false);
    let source = metadata(&[survivor, removed], &[]);
    let error = rewrite_package_metadata_component_removal(
        &source,
        ComponentSelector::new(2, "b.iwa"),
        options(&source),
    )
    .expect_err("unknown selected reference must be refused");
    assert_eq!(error.invalid_reason(), Some(InvalidReason::RemovalMismatch));
}

#[test]
fn removes_component_with_explicit_empty_effective_locator_and_preserves_unknowns() {
    let selected = component_with_locator(2, "legacy-fallback", Some(""), &[], &[], false);
    let survivor = component(1, "a.iwa", &[], &[], true);
    let source = metadata(&[survivor, selected.clone()], &[]);
    let output = rewrite_package_metadata_component_removal(
        &source,
        ComponentSelector::new(2, ""),
        options(&source),
    )
    .expect("explicit empty effective locator should be removable");

    assert!(
        !output
            .bytes()
            .windows(selected.len())
            .any(|window| window == selected)
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0x90, 0x03, 0x42])
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0xe0, 0x03, 0x07])
    );
}

#[test]
fn removes_component_with_empty_preferred_locator_fallback_and_preserves_unknowns() {
    let selected = component_with_locator(2, "", None, &[], &[], false);
    let survivor = component(1, "a.iwa", &[], &[], true);
    let source = metadata(&[survivor, selected.clone()], &[]);
    let output = rewrite_package_metadata_component_removal(
        &source,
        ComponentSelector::new(2, ""),
        options(&source),
    )
    .expect("empty preferred locator should be removable");

    assert!(
        !output
            .bytes()
            .windows(selected.len())
            .any(|window| window == selected)
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0x90, 0x03, 0x42])
    );
    assert!(
        output
            .bytes()
            .windows(3)
            .any(|window| window == [0xe0, 0x03, 0x07])
    );
}

#[test]
fn rejects_malformed_selected_reference_payload() {
    let survivor = component(1, "a.iwa", &[vec![0x08, 0x80]], &[], false);
    let removed = component(2, "b.iwa", &[], &[], false);
    let source = metadata(&[survivor, removed], &[]);
    let error = rewrite_package_metadata_component_removal(
        &source,
        ComponentSelector::new(2, "b.iwa"),
        options(&source),
    )
    .expect_err("malformed selected reference must be refused");
    assert_eq!(error.invalid_reason(), Some(InvalidReason::MalformedWire));
}
