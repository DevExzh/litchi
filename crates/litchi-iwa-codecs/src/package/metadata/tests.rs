use super::*;

fn options(input: &[u8]) -> RewriteOptions {
    RewriteOptions::new(
        input.len(),
        input.len().saturating_add(1_000_000),
        2_000_000,
        100_000_000,
        16,
        100_000,
        100_000,
        100_000,
    )
}

fn bytes_field(output: &mut Vec<u8>, number: u32, value: &[u8]) {
    put_key(output, number, 2);
    put_varint(output, value.len() as u64);
    output.extend_from_slice(value);
}

fn uuid_entry(object: u64, uuid: UuidBits) -> Vec<u8> {
    let mut nested = Vec::new();
    put_varint_field(&mut nested, 1, uuid.lower());
    put_varint_field(&mut nested, 2, uuid.upper());
    let mut entry = Vec::new();
    put_varint_field(&mut entry, 1, object);
    bytes_field(&mut entry, 2, &nested);
    entry
}

fn external_reference(target: u64, object: Option<u64>, weak: Option<u64>) -> Vec<u8> {
    let mut reference = Vec::new();
    put_varint_field(&mut reference, 1, target);
    if let Some(object) = object {
        put_varint_field(&mut reference, 2, object);
    }
    if let Some(weak) = weak {
        put_varint_field(&mut reference, 3, weak);
    }
    reference
}

fn root_data_metadata_reference(
    object: u64,
    deprecated_type: Option<u64>,
    deprecated_external: Option<u64>,
    unknown: bool,
) -> Vec<u8> {
    let mut reference = Vec::new();
    put_varint_field(&mut reference, 1, object);
    if let Some(value) = deprecated_type {
        put_varint_field(&mut reference, 2, value);
    }
    if let Some(value) = deprecated_external {
        put_varint_field(&mut reference, 3, value);
    }
    if unknown {
        // Keep this deliberately noncanonical unknown scalar framing in
        // the source so selected removal must refuse it while untouched
        // root references remain source-authoritative.
        put_key(&mut reference, 30, 0);
        reference.extend_from_slice(&[0x81, 0x00]);
    }
    reference
}

fn data_reference(data: u64, owners: &[(u64, u32)], unknown: bool) -> Vec<u8> {
    let mut reference = Vec::new();
    if unknown {
        put_varint_field(&mut reference, 30, 99);
    }
    put_varint_field(&mut reference, 1, data);
    for (object, count) in owners {
        let mut owner = Vec::new();
        put_varint_field(&mut owner, 1, *object);
        put_varint_field(&mut owner, 2, u64::from(*count));
        bytes_field(&mut reference, 2, &owner);
    }
    reference
}

fn component(
    identifier: u64,
    preferred: &str,
    locator: Option<&str>,
    uuids: &[(u64, UuidBits)],
    references: &[(u32, u64, Option<u64>, Option<u64>)],
) -> Vec<u8> {
    let mut component = Vec::new();
    put_varint_field(&mut component, 1, identifier);
    bytes_field(&mut component, 2, preferred.as_bytes());
    if let Some(locator) = locator {
        bytes_field(&mut component, 3, locator.as_bytes());
    }
    for (object, uuid) in uuids {
        bytes_field(&mut component, 11, &uuid_entry(*object, *uuid));
    }
    for (field, target, object, weak) in references {
        bytes_field(
            &mut component,
            *field,
            &external_reference(*target, *object, *weak),
        );
    }
    component
}

fn metadata(last: u64, current: &[Vec<u8>], versioned: &[Vec<u8>]) -> Vec<u8> {
    let mut source = Vec::new();
    put_varint_field(&mut source, 50, 7);
    for component in current {
        bytes_field(&mut source, 3, component);
    }
    put_varint_field(&mut source, 1, last);
    for component in versioned {
        bytes_field(&mut source, 11, component);
    }
    put_key(&mut source, 51, 3);
    put_varint_field(&mut source, 1, 0);
    put_key(&mut source, 51, 4);
    source
}

#[derive(Default)]
struct Facts {
    components: Vec<(u64, String, String, bool)>,
    uuids: Vec<(u64, u64, UuidBits, bool)>,
    references: Vec<(u64, u64, Option<u64>, Option<bool>, bool, bool)>,
    data_references: Vec<(u64, u64, usize, bool, bool)>,
    data_owners: Vec<(u64, u64, u64, u32, bool, bool)>,
    ambiguous: Vec<(u64, u64, bool)>,
    root_maps: Vec<(u64, bool)>,
    unknown_fields: usize,
}

impl PackageMetadataVisitor for Facts {
    fn visit_unknown_field(&mut self) -> Result<(), RewriteError> {
        self.unknown_fields += 1;
        Ok(())
    }

    fn visit_component(&mut self, component: ComponentDescriptor<'_>) -> Result<(), RewriteError> {
        self.components.push((
            component.identifier(),
            component.preferred_locator().to_owned(),
            component.effective_locator().to_owned(),
            component.is_current(),
        ));
        Ok(())
    }

    fn visit_object_uuid(&mut self, binding: ObjectUuidDescriptor<'_>) -> Result<(), RewriteError> {
        self.uuids.push((
            binding.component().identifier(),
            binding.object_identifier(),
            binding.uuid(),
            binding.component().is_current(),
        ));
        Ok(())
    }

    fn visit_external_reference(
        &mut self,
        reference: ExternalReferenceDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        self.references.push((
            reference.source().identifier(),
            reference.target_component_identifier(),
            reference.object_identifier(),
            reference.is_weak(),
            reference.is_versioned(),
            reference.has_unknown_fields(),
        ));
        Ok(())
    }

    fn visit_data_reference(
        &mut self,
        reference: DataReferenceDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        self.data_references.push((
            reference.component().identifier(),
            reference.data_identifier(),
            reference.owner_count(),
            reference.component().is_current(),
            reference.has_unknown_fields(),
        ));
        Ok(())
    }

    fn visit_data_reference_owner(
        &mut self,
        owner: DataReferenceOwnerDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        self.data_owners.push((
            owner.component().identifier(),
            owner.data_identifier(),
            owner.object_identifier(),
            owner.count(),
            owner.component().is_current(),
            owner.has_unknown_fields(),
        ));
        Ok(())
    }

    fn visit_ambiguous_object_identifier(
        &mut self,
        component: ComponentDescriptor<'_>,
        identifier: u64,
    ) -> Result<(), RewriteError> {
        self.ambiguous
            .push((component.identifier(), identifier, component.is_current()));
        Ok(())
    }

    fn visit_data_metadata_map(
        &mut self,
        object_identifier: u64,
        has_unknown_fields: bool,
    ) -> Result<(), RewriteError> {
        self.root_maps.push((object_identifier, has_unknown_fields));
        Ok(())
    }
}

fn reason(error: RewriteError) -> InvalidReason {
    error.invalid_reason().unwrap()
}

fn exact_options(source: &[u8], report: RewriteReport) -> RewriteOptions {
    RewriteOptions::new(
        source.len(),
        report.output_bytes(),
        report.fields(),
        report.work_bytes(),
        report.max_depth(),
        report.components_scanned(),
        report.references_scanned(),
        report.additions(),
    )
}

fn token_component(
    identifier: u64,
    locator: &str,
    token: Option<u64>,
    token_first: bool,
    unknown: bool,
) -> Vec<u8> {
    let mut output = Vec::new();
    if token_first {
        if let Some(token) = token {
            put_varint_field(&mut output, 12, token);
        }
    }
    put_varint_field(&mut output, 1, identifier);
    bytes_field(&mut output, 2, locator.as_bytes());
    if unknown {
        put_key(&mut output, 50, 0);
        output.extend_from_slice(&[0x81, 0x00]);
        put_key(&mut output, 51, 3);
        put_varint_field(&mut output, 1, 0);
        put_key(&mut output, 51, 4);
    }
    if !token_first {
        if let Some(token) = token {
            put_varint_field(&mut output, 12, token);
        }
    }
    output
}

fn token_component_with_locator(
    identifier: u64,
    preferred: &str,
    locator: &str,
    token: Option<u64>,
) -> Vec<u8> {
    let mut output = Vec::new();
    put_varint_field(&mut output, 1, identifier);
    bytes_field(&mut output, 2, preferred.as_bytes());
    bytes_field(&mut output, 3, locator.as_bytes());
    if let Some(token) = token {
        put_varint_field(&mut output, 12, token);
    }
    output
}

fn token_metadata(
    last: u64,
    root_token: Option<u64>,
    current: &[Vec<u8>],
    versioned: &[Vec<u8>],
) -> Vec<u8> {
    let mut output = Vec::new();
    put_key(&mut output, 50, 0);
    output.extend_from_slice(&[0x81, 0x00]);
    put_key(&mut output, 51, 3);
    put_varint_field(&mut output, 1, 0);
    put_key(&mut output, 51, 4);
    for component in current {
        bytes_field(&mut output, 3, component);
    }
    for component in versioned {
        bytes_field(&mut output, 11, component);
    }
    put_varint_field(&mut output, 1, last);
    if let Some(root_token) = root_token {
        put_varint_field(&mut output, 8, root_token);
    }
    output
}

fn scalar_values(source: &[u8], number: u32) -> Vec<u64> {
    let mut budget = Budget::new_inspection(source, options(source)).unwrap();
    let mut remaining = source;
    let mut values = Vec::new();
    while let Some(field) = next_field(&mut remaining, &mut budget, 1).unwrap() {
        if field.number == number {
            values.push(field.varint().unwrap());
        }
    }
    values
}

fn component_scalar_values(source: &[u8], identifier: u64, number: u32) -> Vec<u64> {
    let mut budget = Budget::new_inspection(source, options(source)).unwrap();
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, &mut budget, 1).unwrap() {
        if field.number != 3 {
            continue;
        }
        let payload = field.bytes().unwrap();
        let mut nested_budget = Budget::new_inspection(payload, options(payload)).unwrap();
        let mut nested = payload;
        let mut id = None;
        let mut values = Vec::new();
        while let Some(field) = next_field(&mut nested, &mut nested_budget, 2).unwrap() {
            if field.number == 1 {
                id = Some(field.varint().unwrap());
            } else if field.number == number {
                values.push(field.varint().unwrap());
            }
        }
        if id == Some(identifier) {
            return values;
        }
    }
    Vec::new()
}

#[cfg(test)]
mod addition_tokens_tests;
#[cfg(test)]
mod additions_tests;
#[cfg(test)]
mod combined_tests;
#[cfg(test)]
mod data_map_tests;
#[cfg(test)]
mod inspection_tests;
#[cfg(test)]
mod removal_tokens_tests;
#[cfg(test)]
mod removals_tests;
#[cfg(test)]
mod save_tokens_tests;
#[cfg(test)]
mod watermark_tests;
