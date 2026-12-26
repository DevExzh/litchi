use litchi_iwa_protos::buffa_package_metadata_generated::LitchiIwaPackageMetadataProjection as projection;

use super::{
    Budget, Field, InvalidReason, RewriteError, RewriteOptions, RewriteReport, UuidBits,
    decode_data_owner, decode_external_reference, decode_object_uuid,
    decode_root_data_metadata_map, next_field, set_once, strict_utf8, take_varint,
};

/// Borrowed identity and locator facts for one PackageMetadata component.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ComponentDescriptor<'source> {
    identifier: u64,
    preferred_locator: &'source str,
    locator: Option<&'source str>,
    current: bool,
}

impl<'source> ComponentDescriptor<'source> {
    #[must_use]
    pub const fn identifier(self) -> u64 {
        self.identifier
    }
    #[must_use]
    pub const fn preferred_locator(self) -> &'source str {
        self.preferred_locator
    }
    #[must_use]
    pub const fn locator(self) -> Option<&'source str> {
        self.locator
    }
    #[must_use]
    pub const fn effective_locator(self) -> &'source str {
        match self.locator {
            Some(locator) => locator,
            None => self.preferred_locator,
        }
    }
    #[must_use]
    pub const fn is_current(self) -> bool {
        self.current
    }
}

/// Borrowed existing object-to-UUID binding.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ObjectUuidDescriptor<'source> {
    component: ComponentDescriptor<'source>,
    object_identifier: u64,
    uuid: UuidBits,
}

impl<'source> ObjectUuidDescriptor<'source> {
    #[must_use]
    pub const fn component(self) -> ComponentDescriptor<'source> {
        self.component
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn uuid(self) -> UuidBits {
        self.uuid
    }
}

/// Borrowed existing component-external-reference record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ExternalReferenceDescriptor<'source> {
    source: ComponentDescriptor<'source>,
    target_component_identifier: u64,
    object_identifier: Option<u64>,
    is_weak: Option<bool>,
    versioned: bool,
    unknown_fields: bool,
}

impl<'source> ExternalReferenceDescriptor<'source> {
    #[must_use]
    pub const fn source(self) -> ComponentDescriptor<'source> {
        self.source
    }
    #[must_use]
    pub const fn target_component_identifier(self) -> u64 {
        self.target_component_identifier
    }
    #[must_use]
    pub const fn object_identifier(self) -> Option<u64> {
        self.object_identifier
    }
    #[must_use]
    pub const fn is_weak(self) -> Option<bool> {
        self.is_weak
    }
    #[must_use]
    pub const fn is_versioned(self) -> bool {
        self.versioned
    }

    /// Return whether the selected external-reference payload contained an
    /// unknown field.  An owner that intends to remove or otherwise claim
    /// this exact edge must fail closed when this is true; untouched records
    /// remain byte-preserving during rewrites.
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

/// Borrowed existing component data-owner record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataReferenceOwnerDescriptor<'source> {
    component: ComponentDescriptor<'source>,
    data_identifier: u64,
    object_identifier: u64,
    count: u32,
    unknown_fields: bool,
}

/// Borrowed existing component data-reference record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct DataReferenceDescriptor<'source> {
    component: ComponentDescriptor<'source>,
    data_identifier: u64,
    owner_count: usize,
    unknown_fields: bool,
}

impl<'source> DataReferenceDescriptor<'source> {
    #[must_use]
    pub const fn component(self) -> ComponentDescriptor<'source> {
        self.component
    }
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }
    #[must_use]
    pub const fn owner_count(self) -> usize {
        self.owner_count
    }
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

impl<'source> DataReferenceOwnerDescriptor<'source> {
    #[must_use]
    pub const fn component(self) -> ComponentDescriptor<'source> {
        self.component
    }
    #[must_use]
    pub const fn data_identifier(self) -> u64 {
        self.data_identifier
    }
    #[must_use]
    pub const fn object_identifier(self) -> u64 {
        self.object_identifier
    }
    #[must_use]
    pub const fn count(self) -> u32 {
        self.count
    }
    #[must_use]
    pub const fn has_unknown_fields(self) -> bool {
        self.unknown_fields
    }
}

/// Fallible streaming sink for strict PackageMetadata inspection.
///
/// Callers must discard observations if inspection returns an error.
pub trait PackageMetadataVisitor {
    /// Observe a field outside the strict PackageMetadata projection.
    ///
    /// The default is deliberately a no-op so existing visitors remain
    /// source-compatible.  Strict ownership consumers can override this
    /// callback and fail closed while the codec continues to preserve such
    /// bytes in untouched records during rewrites.
    fn visit_unknown_field(&mut self) -> Result<(), RewriteError> {
        Ok(())
    }

    fn visit_component(&mut self, _component: ComponentDescriptor<'_>) -> Result<(), RewriteError> {
        Ok(())
    }

    fn visit_object_uuid(
        &mut self,
        _binding: ObjectUuidDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        Ok(())
    }

    fn visit_external_reference(
        &mut self,
        _reference: ExternalReferenceDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        Ok(())
    }

    /// Observe one parent data-reference record before its owner callbacks.
    /// Parent records consume field/work budget; the nested owner callbacks
    /// remain the units charged to the reference quota.
    fn visit_data_reference(
        &mut self,
        _reference: DataReferenceDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        Ok(())
    }

    fn visit_data_reference_owner(
        &mut self,
        _owner: DataReferenceOwnerDescriptor<'_>,
    ) -> Result<(), RewriteError> {
        Ok(())
    }

    fn visit_ambiguous_object_identifier(
        &mut self,
        _component: ComponentDescriptor<'_>,
        _identifier: u64,
    ) -> Result<(), RewriteError> {
        Ok(())
    }

    fn visit_data_metadata_map(
        &mut self,
        _object_identifier: u64,
        _has_unknown_fields: bool,
    ) -> Result<(), RewriteError> {
        Ok(())
    }
}

/// Strict inspection result and exact aggregate decode evidence.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PackageMetadataInspection {
    last_object_identifier: u64,
    save_token: Option<u64>,
    report: RewriteReport,
}

impl PackageMetadataInspection {
    #[must_use]
    pub const fn last_object_identifier(self) -> u64 {
        self.last_object_identifier
    }
    /// Explicit package-root save token, if field 8 is present.
    #[must_use]
    pub const fn save_token(self) -> Option<u64> {
        self.save_token
    }
    #[must_use]
    pub const fn report(self) -> RewriteReport {
        self.report
    }
}

/// Strictly inspect PackageMetadata without materializing generated messages.
pub fn inspect_package_metadata_with_visitor<V: PackageMetadataVisitor>(
    source: &[u8],
    options: RewriteOptions,
    visitor: &mut V,
) -> Result<PackageMetadataInspection, RewriteError> {
    let mut budget = Budget::new_inspection(source, options)?;
    let mut noop = NoopVisitor;
    let scalars = inspect_metadata_pass(source, options, &mut budget, &mut noop)?;
    budget.preflight_repeat_from_zero()?;
    let emitted_scalars = inspect_metadata_pass(source, options, &mut budget, visitor)?;
    if emitted_scalars != scalars {
        return Err(RewriteError::invalid(InvalidReason::Verification));
    }
    Ok(PackageMetadataInspection {
        last_object_identifier: scalars.last_object_identifier,
        save_token: scalars.save_token,
        report: budget.report(),
    })
}

/// Preflight the exact aggregate resources required to inspect package
/// metadata without materializing visitor-owned component or UUID collections.
pub fn inspect_package_metadata_requirements(
    source: &[u8],
    options: RewriteOptions,
) -> Result<RewriteReport, RewriteError> {
    let mut budget = Budget::new_inspection(source, options)?;
    let mut noop = NoopVisitor;
    let scalars = inspect_metadata_pass(source, options, &mut budget, &mut noop)?;
    budget.preflight_repeat_from_zero()?;
    let emitted_scalars = inspect_metadata_pass(source, options, &mut budget, &mut noop)?;
    if emitted_scalars != scalars {
        return Err(RewriteError::invalid(InvalidReason::Verification));
    }
    Ok(budget.report())
}

struct NoopVisitor;

impl PackageMetadataVisitor for NoopVisitor {}

#[derive(Clone, Copy, PartialEq, Eq)]
struct InspectedRootScalars {
    last_object_identifier: u64,
    save_token: Option<u64>,
}

fn inspect_metadata_pass<V: PackageMetadataVisitor>(
    source: &[u8],
    options: RewriteOptions,
    budget: &mut Budget,
    visitor: &mut V,
) -> Result<InspectedRootScalars, RewriteError> {
    budget.message(source, 1)?;
    let mut last = None;
    let mut save_token = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, 1)? {
        match field.number {
            1 => set_once(&mut last, field.varint()?)?,
            3 | 11 => inspect_component(field.bytes()?, field.number == 3, budget, visitor, 2)?,
            8 => set_once(&mut save_token, field.varint()?)?,
            10 => {
                let reference = decode_root_data_metadata_map(field.bytes()?, budget, 2)?;
                if reference.unknown_fields {
                    visitor.visit_unknown_field()?;
                }
                visitor.visit_data_metadata_map(reference.identifier, reference.unknown_fields)?;
            },
            // These are schema-known root scalars/records which are not part
            // of the inspection callbacks above.  They are intentionally
            // ignored rather than being mistaken for unknown extensions.
            2 | 4 | 5 | 6 | 7 | 9 => {},
            _ => visitor.visit_unknown_field()?,
        }
    }
    let last = last
        .filter(|value| *value != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    budget.message(source, 1)?;
    let view: projection::PackageMetadataArchiveLazyView<'_> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_last_object_identifier()
        || view.last_object_identifier != last
        || view.save_token != save_token
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    Ok(InspectedRootScalars {
        last_object_identifier: last,
        save_token,
    })
}

fn inspect_component<V: PackageMetadataVisitor>(
    source: &[u8],
    current: bool,
    budget: &mut Budget,
    visitor: &mut V,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.component()?;
    budget.message(source, depth)?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut identifier = None;
    let mut preferred_locator = None;
    let mut locator = None;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut identifier, field.varint()?)?,
            2 => set_once(&mut preferred_locator, strict_utf8(field.bytes()?)?)?,
            3 => set_once(&mut locator, strict_utf8(field.bytes()?)?)?,
            // The first pass only decodes ComponentInfo's own header.  The
            // remaining fields are known component-level records handled by
            // the second pass below, not unknown fields.
            4 | 5 | 6 | 7 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 => {},
            _ => visitor.visit_unknown_field()?,
        }
    }
    let descriptor = ComponentDescriptor {
        identifier: identifier
            .filter(|value| *value != 0)
            .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?,
        preferred_locator: preferred_locator
            .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?,
        locator,
        current,
    };
    budget.message(source, depth)?;
    let view: projection::ComponentInfoArchiveLazyView<'_> = budget
        .options
        .buffa()
        .decode_lazy_view(source)
        .map_err(|_error| RewriteError::invalid(InvalidReason::MalformedWire))?;
    if !view.has_identifier()
        || !view.has_preferred_locator()
        || view.identifier != descriptor.identifier
        || view.preferred_locator != descriptor.preferred_locator
        || view.locator != descriptor.locator
    {
        return Err(RewriteError::invalid(InvalidReason::MalformedWire));
    }
    visitor.visit_component(descriptor)?;

    budget.message(source, depth)?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            6 | 18 => {
                let reference = decode_external_reference(field.bytes()?, budget, child_depth)?;
                if reference.unknown_fields {
                    visitor.visit_unknown_field()?;
                }
                visitor.visit_external_reference(ExternalReferenceDescriptor {
                    source: descriptor,
                    target_component_identifier: reference.target,
                    object_identifier: reference.object,
                    is_weak: reference.is_weak,
                    versioned: field.number == 18,
                    unknown_fields: reference.unknown_fields,
                })?;
            },
            11 => {
                let binding = decode_object_uuid(field.bytes()?, budget, child_depth)?;
                if binding.unknown_fields {
                    visitor.visit_unknown_field()?;
                }
                visitor.visit_object_uuid(ObjectUuidDescriptor {
                    component: descriptor,
                    object_identifier: binding.object,
                    uuid: binding.uuid,
                })?;
            },
            7 => inspect_data_reference(field.bytes()?, descriptor, budget, visitor, child_depth)?,
            20 => inspect_ambiguous_identifiers(field, descriptor, budget, visitor)?,
            // Component-level unknown fields were already reported by the
            // header pass above.  Avoid reporting them again while dispatching
            // the known nested records in this second pass.
            _ => {},
        }
    }
    Ok(())
}

fn inspect_data_reference<V: PackageMetadataVisitor>(
    source: &[u8],
    component: ComponentDescriptor<'_>,
    budget: &mut Budget,
    visitor: &mut V,
    depth: u32,
) -> Result<(), RewriteError> {
    budget.message(source, depth)?;
    let child_depth = depth
        .checked_add(1)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
    let mut data_identifier = None;
    let mut owner_count = 0usize;
    let mut unknown_fields = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        match field.number {
            1 => set_once(&mut data_identifier, field.varint()?)?,
            2 => {
                let _ = field.bytes()?;
                owner_count = owner_count
                    .checked_add(1)
                    .ok_or_else(|| RewriteError::invalid(InvalidReason::MalformedWire))?;
            },
            _ => {
                unknown_fields = true;
                visitor.visit_unknown_field()?;
            },
        }
    }
    let data_identifier = data_identifier
        .filter(|identifier| *identifier != 0)
        .ok_or_else(|| RewriteError::invalid(InvalidReason::InvalidIdentifier))?;
    visitor.visit_data_reference(DataReferenceDescriptor {
        component,
        data_identifier,
        owner_count,
        unknown_fields,
    })?;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, budget, depth)? {
        if field.number != 2 {
            continue;
        }
        let (object_identifier, count, unknown_fields) =
            decode_data_owner(field.bytes()?, budget, child_depth)?;
        if unknown_fields {
            visitor.visit_unknown_field()?;
        }
        visitor.visit_data_reference_owner(DataReferenceOwnerDescriptor {
            component,
            data_identifier,
            object_identifier,
            count,
            unknown_fields,
        })?;
    }
    Ok(())
}

fn inspect_ambiguous_identifiers<V: PackageMetadataVisitor>(
    field: Field<'_>,
    component: ComponentDescriptor<'_>,
    budget: &mut Budget,
    visitor: &mut V,
) -> Result<(), RewriteError> {
    match field.wire {
        0 => {
            budget.reference()?;
            visitor.visit_ambiguous_object_identifier(component, field.varint()?)
        },
        2 => {
            let mut packed = field.bytes()?;
            while !packed.is_empty() {
                budget.reference()?;
                visitor.visit_ambiguous_object_identifier(component, take_varint(&mut packed)?)?;
            }
            Ok(())
        },
        _ => Err(RewriteError::invalid(InvalidReason::MalformedWire)),
    }
}
