use super::{
    BUILD_ATTRIBUTES_FIELD, BUILD_DELIVERY_FIELD, BUILD_DRAWABLE_FIELD, Budget,
    BuildChunkLifecycleSnapshot, BuildLifecycleSnapshot, CHUNK_AUTOMATIC_FIELD, CHUNK_BUILD_FIELD,
    CHUNK_BUILD_ID_FIELD, CHUNK_IDENTIFIER_FIELD, CHUNK_IDENTIFIER_INDEX_FIELD,
    CHUNK_IDENTIFIER_UUID_FIELD, CHUNK_REFERENT_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, Parser, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, Reference, SLIDE_BUILD_CHUNKS_FIELD, SLIDE_BUILDS_FIELD,
    SLIDE_DEPRECATED_BUILD_CHUNKS_FIELD, SLIDE_DRAWABLES_Z_ORDER_FIELD, SLIDE_IN_DOCUMENT_FIELD,
    SLIDE_OWNED_DRAWABLES_FIELD, SLIDE_STYLE_FIELD, SLIDE_TRANSITION_FIELD, SlideLifecycleSnapshot,
    TRANSITION_ATTRIBUTES_FIELD, UUID_LOWER_FIELD, UUID_UPPER_FIELD, Uuid, UuidSnapshot,
    canonical_bool, canonical_int32, size_of, validate_input,
};
use litchi_iwa_protos::buffa_keynote_media_lifecycle_generated::LitchiIwaProjection as projection;

/// Decode one complete slide lifecycle payload.
pub fn decode_slide_lifecycle<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<SlideLifecycleSnapshot<'source>, DecodeError> {
    decode_slide_lifecycle_with_report(source, options).map(|(snapshot, _)| snapshot)
}

/// Decode one complete slide lifecycle payload and return exact finite usage.
pub fn decode_slide_lifecycle_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(SlideLifecycleSnapshot<'source>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = parse_slide(source, options, &mut budget)?;
    // The sidecar intentionally has no repeated slide fields. Repeated
    // ownership/z-order/build envelopes are streamed by the handwritten pass;
    // each selected nested reference is cross-checked through the tiny lazy
    // Buffa scalar view while it is encountered.
    budget.charge_work(source.len())?;
    for reference in snapshot
        .owned_drawables
        .iter()
        .chain(snapshot.drawables_z_order.iter())
        .chain(snapshot.builds.iter())
        .chain(snapshot.build_chunks.iter())
        .chain(std::iter::once(&snapshot.style))
    {
        budget.charge_work(reference.raw.len())?;
        force_reference_projection(*reference, options)?;
    }
    Ok((snapshot, budget.report(source.len())))
}

/// Decode one `KN.BuildArchive` payload.
pub fn decode_build<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<BuildLifecycleSnapshot<'source>, DecodeError> {
    decode_build_with_report(source, options).map(|(snapshot, _)| snapshot)
}

/// Decode one build payload and return exact finite usage.
pub fn decode_build_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(BuildLifecycleSnapshot<'source>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = parse_build(source, options, &mut budget)?;
    let view: projection::BuildArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    budget.charge_work(source.len())?;
    let projected = view.drawable.get().map_err(DecodeError::from)?;
    if projected.is_some() != snapshot.drawable.is_some() {
        return Err(DecodeError::projection());
    }
    if let (Some(projected), Some(expected)) = (projected.as_ref(), snapshot.drawable) {
        budget.charge_work(expected.raw.len())?;
        if !reference_projection_matches(projected, expected) {
            return Err(DecodeError::projection());
        }
    }
    Ok((snapshot, budget.report(source.len())))
}

/// Decode one `KN.BuildChunkArchive` payload.
pub fn decode_build_chunk<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<BuildChunkLifecycleSnapshot<'source>, DecodeError> {
    decode_build_chunk_with_report(source, options).map(|(snapshot, _)| snapshot)
}

/// Decode one build chunk and return exact finite usage.
pub fn decode_build_chunk_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(BuildChunkLifecycleSnapshot<'source>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let snapshot = parse_build_chunk(source, options, &mut budget)?;
    let view: projection::BuildChunkArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    budget.charge_work(source.len())?;
    let projected_build = view.build.get().map_err(DecodeError::from)?;
    let Some(projected_build) = projected_build.as_ref() else {
        return Err(DecodeError::projection());
    };
    budget.charge_work(snapshot.build.raw.len())?;
    if !reference_projection_matches(projected_build, snapshot.build) {
        return Err(DecodeError::projection());
    }
    let projected_chunk_uuid = view
        .build_chunk_identifier
        .get()
        .map_err(DecodeError::from)?
        .map(|identifier| {
            identifier
                .build_id
                .get()
                .map_err(DecodeError::from)?
                .map(|uuid| {
                    if !uuid.has_lower() || !uuid.has_upper() {
                        Err(DecodeError::projection())
                    } else {
                        Ok(Uuid::new(uuid.lower, uuid.upper))
                    }
                })
                .transpose()
        })
        .transpose()?
        .flatten();
    let projected_build_id = view
        .build_id
        .get()
        .map_err(DecodeError::from)?
        .map(|uuid| {
            if !uuid.has_lower() || !uuid.has_upper() {
                Err(DecodeError::projection())
            } else {
                Ok(Uuid::new(uuid.lower, uuid.upper))
            }
        })
        .transpose()?;
    if let Some(uuid) = snapshot.chunk_identifier {
        budget.charge_work(uuid.raw.len())?;
    }
    if let Some(uuid) = snapshot.build_id {
        budget.charge_work(uuid.raw.len())?;
    }
    if projected_chunk_uuid != snapshot.chunk_identifier.map(|uuid| uuid.uuid())
        || projected_build_id != snapshot.build_id.map(|uuid| uuid.uuid())
    {
        return Err(DecodeError::projection());
    }
    Ok((snapshot, budget.report(source.len())))
}

pub(super) fn parse_slide<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<SlideLifecycleSnapshot<'source>, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut style = None;
    let mut transition = false;
    let mut in_document = None;
    let mut owned_drawables = Vec::new();
    let mut drawables_z_order = Vec::new();
    let mut builds = Vec::new();
    let mut build_chunks = Vec::new();
    while let Some(field) = parser.next()? {
        match field.number {
            SLIDE_STYLE_FIELD => {
                if style.is_some() {
                    return Err(DecodeError::duplicate("KN.SlideArchive.style"));
                }
                let payload = field.bytes("KN.SlideArchive.style")?;
                style = Some(parse_reference(payload, options, parser.budget, 2)?);
            },
            SLIDE_BUILDS_FIELD => {
                let payload = field.bytes("KN.SlideArchive.builds")?;
                let reference = parse_reference(payload, options, parser.budget, 2)?;
                push_unique_reference(
                    &mut builds,
                    reference,
                    options,
                    parser.budget,
                    "slide build references",
                )?;
            },
            SLIDE_DEPRECATED_BUILD_CHUNKS_FIELD => {
                return Err(DecodeError::unsupported(
                    "deprecated inline slide build chunks",
                ));
            },
            SLIDE_TRANSITION_FIELD => {
                if transition {
                    return Err(DecodeError::duplicate("KN.SlideArchive.transition"));
                }
                transition = true;
                let payload = field.bytes("KN.SlideArchive.transition")?;
                parse_transition(payload, options, parser.budget, 2)?;
            },
            SLIDE_OWNED_DRAWABLES_FIELD => {
                let payload = field.bytes("KN.SlideArchive.ownedDrawables")?;
                let reference = parse_reference(payload, options, parser.budget, 2)?;
                push_unique_reference(
                    &mut owned_drawables,
                    reference,
                    options,
                    parser.budget,
                    "slide owned drawable references",
                )?;
            },
            SLIDE_IN_DOCUMENT_FIELD => {
                if in_document.is_some() {
                    return Err(DecodeError::duplicate("KN.SlideArchive.inDocument"));
                }
                in_document = Some(canonical_bool(field.varint("KN.SlideArchive.inDocument")?)?);
            },
            SLIDE_DRAWABLES_Z_ORDER_FIELD => {
                let payload = field.bytes("KN.SlideArchive.drawablesZOrder")?;
                let reference = parse_reference(payload, options, parser.budget, 2)?;
                push_unique_reference(
                    &mut drawables_z_order,
                    reference,
                    options,
                    parser.budget,
                    "slide drawable z-order references",
                )?;
            },
            SLIDE_BUILD_CHUNKS_FIELD => {
                let payload = field.bytes("KN.SlideArchive.buildChunks")?;
                let reference = parse_reference(payload, options, parser.budget, 2)?;
                push_unique_reference(
                    &mut build_chunks,
                    reference,
                    options,
                    parser.budget,
                    "slide build chunk references",
                )?;
            },
            _ => {},
        }
    }
    let style = style.ok_or_else(|| DecodeError::missing("KN.SlideArchive.style"))?;
    if !transition {
        return Err(DecodeError::missing("KN.SlideArchive.transition"));
    }
    let in_document =
        in_document.ok_or_else(|| DecodeError::missing("KN.SlideArchive.inDocument"))?;
    Ok(SlideLifecycleSnapshot {
        source,
        style,
        in_document,
        owned_drawables,
        drawables_z_order,
        builds,
        build_chunks,
    })
}

fn parse_transition(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, depth, options, budget)?;
    let mut attributes = false;
    while let Some(field) = parser.next()? {
        if field.number != TRANSITION_ATTRIBUTES_FIELD {
            continue;
        }
        if attributes {
            return Err(DecodeError::duplicate("KN.TransitionArchive.attributes"));
        }
        attributes = true;
        let payload = field.bytes("KN.TransitionArchive.attributes")?;
        consume_message(payload, options, parser.budget, depth + 1)?;
    }
    if attributes {
        Ok(())
    } else {
        Err(DecodeError::missing("KN.TransitionArchive.attributes"))
    }
}

pub(super) fn parse_build<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<BuildLifecycleSnapshot<'source>, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut drawable = None;
    let mut delivery = false;
    let mut attributes = false;
    while let Some(field) = parser.next()? {
        match field.number {
            BUILD_DRAWABLE_FIELD => {
                if drawable.is_some() {
                    return Err(DecodeError::duplicate("KN.BuildArchive.drawable"));
                }
                drawable = Some(parse_reference(
                    field.bytes("KN.BuildArchive.drawable")?,
                    options,
                    parser.budget,
                    2,
                )?);
            },
            BUILD_DELIVERY_FIELD => {
                if delivery {
                    return Err(DecodeError::duplicate("KN.BuildArchive.delivery"));
                }
                delivery = true;
                let payload = field.bytes("KN.BuildArchive.delivery")?;
                core::str::from_utf8(payload)
                    .map_err(|_| DecodeError::unsupported("invalid build delivery text"))?;
            },
            BUILD_ATTRIBUTES_FIELD => {
                if attributes {
                    return Err(DecodeError::duplicate("KN.BuildArchive.attributes"));
                }
                attributes = true;
                consume_message(
                    field.bytes("KN.BuildArchive.attributes")?,
                    options,
                    parser.budget,
                    2,
                )?;
            },
            _ => {},
        }
    }
    if !delivery {
        return Err(DecodeError::missing("KN.BuildArchive.delivery"));
    }
    if !attributes {
        return Err(DecodeError::missing("KN.BuildArchive.attributes"));
    }
    Ok(BuildLifecycleSnapshot { source, drawable })
}

pub(super) fn parse_build_chunk<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<BuildChunkLifecycleSnapshot<'source>, DecodeError> {
    let mut parser = Parser::new(source, 1, options, budget)?;
    let mut build = None;
    let mut chunk_identifier = None;
    let mut build_id = None;
    let mut automatic = false;
    let mut referent = false;
    while let Some(field) = parser.next()? {
        match field.number {
            CHUNK_BUILD_FIELD => {
                if build.is_some() {
                    return Err(DecodeError::duplicate("KN.BuildChunkArchive.build"));
                }
                build = Some(parse_reference(
                    field.bytes("KN.BuildChunkArchive.build")?,
                    options,
                    parser.budget,
                    2,
                )?);
            },
            CHUNK_AUTOMATIC_FIELD | CHUNK_REFERENT_FIELD => {
                let seen = if field.number == CHUNK_AUTOMATIC_FIELD {
                    &mut automatic
                } else {
                    &mut referent
                };
                if *seen {
                    return Err(DecodeError::duplicate("KN.BuildChunkArchive.boolean edge"));
                }
                *seen = true;
                canonical_bool(field.varint("KN.BuildChunkArchive.bool")?)?;
            },
            CHUNK_IDENTIFIER_FIELD => {
                if chunk_identifier.is_some() {
                    return Err(DecodeError::duplicate(
                        "KN.BuildChunkArchive.buildChunkIdentifier",
                    ));
                }
                let payload = field.bytes("KN.BuildChunkArchive.buildChunkIdentifier")?;
                chunk_identifier =
                    Some(parse_chunk_identifier(payload, options, parser.budget, 2)?);
            },
            CHUNK_BUILD_ID_FIELD => {
                if build_id.is_some() {
                    return Err(DecodeError::duplicate("KN.BuildChunkArchive.buildId"));
                }
                let payload = field.bytes("KN.BuildChunkArchive.buildId")?;
                build_id = Some(parse_uuid(payload, options, parser.budget, 2)?);
            },
            _ => {},
        }
    }
    let build = build.ok_or_else(|| DecodeError::missing("KN.BuildChunkArchive.build"))?;
    if let (Some(chunk), Some(direct)) = (chunk_identifier, build_id) {
        if chunk.uuid() != direct.uuid() {
            return Err(DecodeError::unsupported("build chunk UUID edges disagree"));
        }
    }
    if chunk_identifier.is_none() && build_id.is_none() {
        return Err(DecodeError::missing("KN.BuildChunkArchive.buildId"));
    }
    Ok(BuildChunkLifecycleSnapshot {
        source,
        build,
        chunk_identifier,
        build_id,
    })
}

pub(super) fn parse_reference<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<Reference<'source>, DecodeError> {
    let mut parser = Parser::new(source, depth, options, budget)?;
    let mut identifier = None;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    while let Some(field) = parser.next()? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if identifier.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
                let value = field.varint("TSP.Reference.identifier")?;
                if value == 0 {
                    return Err(DecodeError::unsupported("zero reference identifier"));
                }
                identifier = Some(value);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if deprecated_type.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecatedType"));
                }
                deprecated_type = Some(canonical_int32(
                    field.varint("TSP.Reference.deprecatedType")?,
                )?);
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if deprecated_is_external.is_some() {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecatedIsExternal"));
                }
                deprecated_is_external = Some(canonical_bool(
                    field.varint("TSP.Reference.deprecatedIsExternal")?,
                )?);
            },
            _ => {},
        }
    }
    if deprecated_is_external == Some(true) {
        return Err(DecodeError::unsupported("external lifecycle reference"));
    }
    Ok(Reference {
        identifier: identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?,
        deprecated_type,
        deprecated_is_external,
        raw: source,
    })
}

fn parse_uuid<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<UuidSnapshot<'source>, DecodeError> {
    let mut parser = Parser::new(source, depth, options, budget)?;
    let mut lower = None;
    let mut upper = None;
    while let Some(field) = parser.next()? {
        match field.number {
            UUID_LOWER_FIELD => {
                if lower.is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.lower"));
                }
                lower = Some(field.varint("TSP.UUID.lower")?);
            },
            UUID_UPPER_FIELD => {
                if upper.is_some() {
                    return Err(DecodeError::duplicate("TSP.UUID.upper"));
                }
                upper = Some(field.varint("TSP.UUID.upper")?);
            },
            _ => {},
        }
    }
    Ok(UuidSnapshot {
        uuid: Uuid::new(
            lower.ok_or_else(|| DecodeError::missing("TSP.UUID.lower"))?,
            upper.ok_or_else(|| DecodeError::missing("TSP.UUID.upper"))?,
        ),
        raw: source,
    })
}

fn parse_chunk_identifier<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<UuidSnapshot<'source>, DecodeError> {
    let mut parser = Parser::new(source, depth, options, budget)?;
    let mut uuid = None;
    let mut chunk_id = false;
    while let Some(field) = parser.next()? {
        match field.number {
            CHUNK_IDENTIFIER_UUID_FIELD => {
                if uuid.is_some() {
                    return Err(DecodeError::duplicate(
                        "KN.BuildChunkIdentifierArchive.buildId",
                    ));
                }
                uuid = Some(parse_uuid(
                    field.bytes("KN.BuildChunkIdentifierArchive.buildId")?,
                    options,
                    parser.budget,
                    depth + 1,
                )?);
            },
            CHUNK_IDENTIFIER_INDEX_FIELD => {
                if chunk_id {
                    return Err(DecodeError::duplicate(
                        "KN.BuildChunkIdentifierArchive.buildChunkId",
                    ));
                }
                chunk_id = true;
                let _ =
                    canonical_int32(field.varint("KN.BuildChunkIdentifierArchive.buildChunkId")?)?;
            },
            _ => {},
        }
    }
    uuid.ok_or_else(|| DecodeError::missing("KN.BuildChunkIdentifierArchive.buildId"))
}

fn consume_message(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<(), DecodeError> {
    let mut parser = Parser::new(source, depth, options, budget)?;
    while parser.next()?.is_some() {}
    Ok(())
}

fn push_reference<'source>(
    values: &mut Vec<Reference<'source>>,
    reference: Reference<'source>,
    options: DecodeOptions,
    budget: &mut Budget,
    name: &'static str,
) -> Result<(), DecodeError> {
    if values.len() >= options.max_references {
        return Err(DecodeError::limited(DecodeLimit::References {
            observed: values.len().saturating_add(1),
            maximum: options.max_references,
        }));
    }
    budget.reserve(values, 1, name)?;
    values.push(reference);
    Ok(())
}

fn push_unique_reference<'source>(
    values: &mut Vec<Reference<'source>>,
    reference: Reference<'source>,
    options: DecodeOptions,
    budget: &mut Budget,
    name: &'static str,
) -> Result<(), DecodeError> {
    budget.charge_work(values.len().saturating_mul(size_of::<u64>()))?;
    if values
        .iter()
        .any(|candidate| candidate.identifier() == reference.identifier())
    {
        return Err(DecodeError::unsupported("duplicate slide reference"));
    }
    push_reference(values, reference, options, budget, name)
}

fn force_reference_projection(
    expected: Reference<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::ReferenceLazyView<'_> = options
        .buffa()
        .decode_lazy_view(expected.raw)
        .map_err(DecodeError::from)?;
    if !reference_projection_matches(&view, expected) {
        return Err(DecodeError::projection());
    }
    Ok(())
}

fn reference_projection_matches(
    view: &projection::ReferenceLazyView<'_>,
    expected: Reference<'_>,
) -> bool {
    view.has_identifier()
        && view.identifier == expected.identifier()
        && view.deprecated_type == expected.deprecated_type()
        && view.deprecated_is_external == expected.deprecated_is_external()
}
