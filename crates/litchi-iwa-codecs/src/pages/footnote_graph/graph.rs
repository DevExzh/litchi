use super::{
    DecodeError, DecodeLimit, DecodeOptions, FOOTNOTE_MARK_KIND, FOOTNOTE_TEXT_PREFIX, NonZeroU64,
    TABLE_ENTRIES_FIELD, canonical_body_entry_payload, canonical_body_entry_payload_size,
    canonical_graph_field_count, canonical_marker_payload, canonical_marker_payload_size,
    canonical_reference_payload, canonical_reference_payload_size, canonical_storage_payload,
    canonical_storage_payload_size, pages_body_codec, pages_footnote_codec,
    pages_footnote_marker_codec, parse_field_unmetered, text_storage_codec, verify_storage_payload,
};

/// Graph creation input.  IDs are checked nonzero before this type can be
/// constructed by callers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FootnoteGraphWrite<'text> {
    pub(super) reference_identifier: NonZeroU64,
    pub(super) storage_identifier: NonZeroU64,
    pub(super) marker_identifier: NonZeroU64,
    pub(super) character_index: u32,
    pub(super) text: &'text str,
    pub(super) custom_mark: Option<&'text str>,
    pub(super) stylesheet_identifier: Option<NonZeroU64>,
    pub(super) paragraph_style_identifier: Option<NonZeroU64>,
    pub(super) list_style_identifier: Option<NonZeroU64>,
    pub(super) language: Option<&'text str>,
}

impl<'text> FootnoteGraphWrite<'text> {
    /// Build a canonical graph creation request.
    #[must_use]
    pub const fn new(
        reference_identifier: NonZeroU64,
        storage_identifier: NonZeroU64,
        marker_identifier: NonZeroU64,
        character_index: u32,
        text: &'text str,
    ) -> Self {
        Self {
            reference_identifier,
            storage_identifier,
            marker_identifier,
            character_index,
            text,
            custom_mark: None,
            stylesheet_identifier: None,
            paragraph_style_identifier: None,
            list_style_identifier: None,
            language: None,
        }
    }

    /// Set the optional custom marker field, retaining explicit empty-string
    /// presence when `Some("")` is supplied.
    #[must_use]
    pub const fn with_custom_mark(mut self, custom_mark: Option<&'text str>) -> Self {
        self.custom_mark = custom_mark;
        self
    }

    /// Supply the body-storage style/language template used by native Pages
    /// footnote storage creation.  All supplied references are emitted as
    /// canonical index-zero table entries and remain outside the public API's
    /// raw-ID surface.
    #[must_use]
    pub const fn with_storage_template(
        mut self,
        stylesheet_identifier: Option<NonZeroU64>,
        paragraph_style_identifier: Option<NonZeroU64>,
        list_style_identifier: Option<NonZeroU64>,
        language: Option<&'text str>,
    ) -> Self {
        self.stylesheet_identifier = stylesheet_identifier;
        self.paragraph_style_identifier = paragraph_style_identifier;
        self.list_style_identifier = list_style_identifier;
        self.language = language;
        self
    }

    /// Reference object identity.
    #[must_use]
    pub const fn reference_identifier(self) -> NonZeroU64 {
        self.reference_identifier
    }

    /// Storage object identity.
    #[must_use]
    pub const fn storage_identifier(self) -> NonZeroU64 {
        self.storage_identifier
    }

    /// Marker object identity.
    #[must_use]
    pub const fn marker_identifier(self) -> NonZeroU64 {
        self.marker_identifier
    }

    /// UTF-16 position of the body anchor.
    #[must_use]
    pub const fn character_index(self) -> u32 {
        self.character_index
    }

    /// Borrow requested text.
    #[must_use]
    pub const fn text(self) -> &'text str {
        self.text
    }

    /// Borrow requested custom marker.
    #[must_use]
    pub const fn custom_mark(self) -> Option<&'text str> {
        self.custom_mark
    }

    /// Optional style-sheet object copied from the body template.
    #[must_use]
    pub const fn stylesheet_identifier(self) -> Option<NonZeroU64> {
        self.stylesheet_identifier
    }

    /// Optional paragraph-style object copied from the body template.
    #[must_use]
    pub const fn paragraph_style_identifier(self) -> Option<NonZeroU64> {
        self.paragraph_style_identifier
    }

    /// Optional list-style object copied from the body template.
    #[must_use]
    pub const fn list_style_identifier(self) -> Option<NonZeroU64> {
        self.list_style_identifier
    }

    /// Optional language marker copied from the body template.
    #[must_use]
    pub const fn language(self) -> Option<&'text str> {
        self.language
    }
}

/// Canonical creation payloads for one body-footnote graph.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FootnoteGraphPayloads {
    pub(super) reference: Vec<u8>,
    pub(super) storage: Vec<u8>,
    pub(super) marker: Vec<u8>,
    pub(super) body_entry: Vec<u8>,
}

impl FootnoteGraphPayloads {
    /// Reference-attachment message payload.
    #[must_use]
    pub fn reference(&self) -> &[u8] {
        &self.reference
    }

    /// Footnote storage message payload.
    #[must_use]
    pub fn storage(&self) -> &[u8] {
        &self.storage
    }

    /// Textual marker message payload.
    #[must_use]
    pub fn marker(&self) -> &[u8] {
        &self.marker
    }

    /// Body-table entry payload including its repeated field-1 framing.
    #[must_use]
    pub fn body_entry(&self) -> &[u8] {
        &self.body_entry
    }
}

/// Exact accounting for canonical graph creation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct GraphEncodeReport {
    pub(super) reference_bytes: usize,
    pub(super) storage_bytes: usize,
    pub(super) marker_bytes: usize,
    pub(super) body_entry_bytes: usize,
    pub(super) output_bytes: usize,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) allocations: usize,
    pub(super) retained_bytes: usize,
    pub(super) scratch_bytes: usize,
}

impl GraphEncodeReport {
    /// Reference payload bytes.
    #[must_use]
    pub const fn reference_bytes(self) -> usize {
        self.reference_bytes
    }

    /// Storage payload bytes.
    #[must_use]
    pub const fn storage_bytes(self) -> usize {
        self.storage_bytes
    }

    /// Marker payload bytes.
    #[must_use]
    pub const fn marker_bytes(self) -> usize {
        self.marker_bytes
    }

    /// Body entry bytes including field framing.
    #[must_use]
    pub const fn body_entry_bytes(self) -> usize {
        self.body_entry_bytes
    }

    /// Aggregate output bytes.
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    /// Canonical fields emitted and candidate fields inspected.
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }

    /// Aggregate bounded creation and candidate work.
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }

    /// Number of payload allocations.
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }

    /// Bytes retained by returned payloads.
    #[must_use]
    pub const fn retained_bytes(self) -> usize {
        self.retained_bytes
    }

    /// Temporary bytes used while sizing/validating.
    #[must_use]
    pub const fn scratch_bytes(self) -> usize {
        self.scratch_bytes
    }
}

/// Create canonical reference, storage, marker, and body-entry payloads for
/// one new body-footnote graph.
pub fn encode_footnote_graph(
    write: FootnoteGraphWrite<'_>,
    options: DecodeOptions,
) -> Result<FootnoteGraphPayloads, DecodeError> {
    Ok(encode_footnote_graph_with_report(write, options)?.0)
}

/// Create canonical graph payloads and return exact output/resource accounting.
pub fn encode_footnote_graph_with_report(
    write: FootnoteGraphWrite<'_>,
    options: DecodeOptions,
) -> Result<(FootnoteGraphPayloads, GraphEncodeReport), DecodeError> {
    validate_graph_write(write, options)?;
    let text_bytes = FOOTNOTE_TEXT_PREFIX
        .len()
        .checked_add(write.text().len())
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::OutputBytes {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            })
        })?;
    let reference_bytes =
        canonical_reference_payload_size(write.storage_identifier(), write.custom_mark())?;
    let storage_bytes = canonical_storage_payload_size(text_bytes, write)?;
    let marker_bytes = canonical_marker_payload_size();
    let body_entry_bytes =
        canonical_body_entry_payload_size(write.character_index(), write.reference_identifier())?;
    let output_bytes = reference_bytes
        .checked_add(storage_bytes)
        .and_then(|value| value.checked_add(marker_bytes))
        .and_then(|value| value.checked_add(body_entry_bytes))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::OutputBytes {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            })
        })?;
    if output_bytes > options.max_output_bytes {
        return Err(DecodeError::limit(DecodeLimit::OutputBytes {
            observed: output_bytes,
            maximum: options.max_output_bytes,
        }));
    }
    let fields = canonical_graph_field_count(write);
    if fields > options.max_fields {
        return Err(DecodeError::limit(DecodeLimit::Fields {
            observed: fields,
            maximum: options.max_fields,
        }));
    }
    let work_bytes = output_bytes
        .checked_mul(2)
        .and_then(|value| value.checked_add(text_bytes))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::WorkBytes {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
    if work_bytes > options.max_work_bytes {
        return Err(DecodeError::limit(DecodeLimit::WorkBytes {
            observed: work_bytes,
            maximum: options.max_work_bytes,
        }));
    }
    let text = format_text(write.text)?;
    let marker = canonical_marker_payload();
    let storage = canonical_storage_payload(&text, write);
    let reference = canonical_reference_payload(write.storage_identifier(), write.custom_mark());
    let body_entry =
        canonical_body_entry_payload(write.character_index(), write.reference_identifier());
    let measured_output_bytes = reference
        .len()
        .checked_add(storage.len())
        .and_then(|value| value.checked_add(marker.len()))
        .and_then(|value| value.checked_add(body_entry.len()))
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::OutputBytes {
                observed: usize::MAX,
                maximum: options.max_output_bytes,
            })
        })?;
    if measured_output_bytes != output_bytes
        || text.len() != text_bytes
        || reference.len() != reference_bytes
        || storage.len() != storage_bytes
        || marker.len() != marker_bytes
        || body_entry.len() != body_entry_bytes
    {
        return Err(DecodeError::candidate());
    }
    verify_graph_payloads(&reference, &storage, &marker, &body_entry, write, options)?;
    Ok((
        FootnoteGraphPayloads {
            reference,
            storage,
            marker,
            body_entry,
        },
        GraphEncodeReport {
            reference_bytes,
            storage_bytes,
            marker_bytes,
            body_entry_bytes,
            output_bytes,
            fields,
            work_bytes,
            allocations: 4,
            retained_bytes: output_bytes,
            scratch_bytes: text.len(),
        },
    ))
}

pub(super) fn body_options(
    source: &[u8],
    options: DecodeOptions,
) -> pages_body_codec::DecodeOptions {
    pages_body_codec::DecodeOptions::new(
        source.len().max(1),
        options.max_fields.max(1),
        options
            .max_work_bytes
            .max(source.len().saturating_mul(4))
            .max(1),
        options.max_nesting,
    )
}

fn footnote_options(source: &[u8], options: DecodeOptions) -> pages_footnote_codec::DecodeOptions {
    pages_footnote_codec::DecodeOptions::new(
        source.len().max(1),
        options.max_fields.max(1),
        options
            .max_work_bytes
            .max(source.len().saturating_mul(8))
            .max(1),
        options.max_nesting,
    )
}

fn marker_options(
    source: &[u8],
    options: DecodeOptions,
) -> pages_footnote_marker_codec::DecodeOptions {
    pages_footnote_marker_codec::DecodeOptions::new(
        source.len().max(1),
        options.max_fields.max(1),
        options
            .max_work_bytes
            .max(source.len().saturating_mul(8))
            .max(1),
        options.max_nesting,
    )
}

fn validate_graph_write(
    write: FootnoteGraphWrite<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let identifiers = [
        Some(write.reference_identifier()),
        Some(write.storage_identifier()),
        Some(write.marker_identifier()),
        write.stylesheet_identifier(),
        write.paragraph_style_identifier(),
        write.list_style_identifier(),
    ];
    if identifiers.iter().enumerate().any(|(index, identifier)| {
        identifier.is_some() && identifiers[..index].contains(identifier)
    }) {
        return Err(DecodeError::invalid(
            "graph and storage-template object identifiers must be distinct",
        ));
    }
    if write.text().contains(['\u{000e}', '\u{fffc}']) {
        return Err(DecodeError::invalid(
            "footnote text contains a structural marker",
        ));
    }
    let text_bytes = FOOTNOTE_TEXT_PREFIX
        .len()
        .checked_add(write.text().len())
        .ok_or_else(|| {
            DecodeError::limit(DecodeLimit::TextBytes {
                observed: usize::MAX,
                maximum: options.max_input_bytes,
            })
        })?;
    if text_bytes > options.max_input_bytes {
        return Err(DecodeError::limit(DecodeLimit::TextBytes {
            observed: text_bytes,
            maximum: options.max_input_bytes,
        }));
    }
    if let Some(custom_mark) = write.custom_mark() {
        if custom_mark.contains(['\u{000e}', '\u{fffc}']) {
            return Err(DecodeError::invalid(
                "custom footnote mark contains a structural marker",
            ));
        }
        if custom_mark.len() > options.max_input_bytes {
            return Err(DecodeError::limit(DecodeLimit::TextBytes {
                observed: custom_mark.len(),
                maximum: options.max_input_bytes,
            }));
        }
    }
    Ok(())
}

fn format_text(text: &str) -> Result<Vec<u8>, DecodeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(FOOTNOTE_TEXT_PREFIX.len().saturating_add(text.len()))
        .map_err(|_| {
            DecodeError::allocation(FOOTNOTE_TEXT_PREFIX.len().saturating_add(text.len()))
        })?;
    output.extend_from_slice(FOOTNOTE_TEXT_PREFIX.as_bytes());
    output.extend_from_slice(text.as_bytes());
    Ok(output)
}

fn verify_graph_payloads(
    reference: &[u8],
    storage: &[u8],
    marker: &[u8],
    body_entry: &[u8],
    write: FootnoteGraphWrite<'_>,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let reference_view = pages_footnote_codec::decode_footnote_reference(
        reference,
        footnote_options(reference, options),
    )
    .map_err(|_| DecodeError::candidate())?;
    if reference_view.super_kind() != Some(FOOTNOTE_MARK_KIND)
        || reference_view
            .contained_storage()
            .is_none_or(|value| value.identifier() != write.storage_identifier())
        || reference_view.custom_mark_string() != write.custom_mark()
    {
        return Err(DecodeError::candidate());
    }
    let marker_view = pages_footnote_marker_codec::decode_textual_attachment(
        marker,
        marker_options(marker, options),
    )
    .map_err(|_| DecodeError::candidate())?;
    if marker_view.kind() != Some(FOOTNOTE_MARK_KIND) {
        return Err(DecodeError::candidate());
    }
    let expected = format_text(write.text())?;
    verify_storage_payload(storage, &expected, write, options)?;
    let mut body_wrapper = body_entry;
    let body_field = parse_field_unmetered(&mut body_wrapper)
        .map_err(|_| DecodeError::candidate())?
        .ok_or_else(DecodeError::candidate)?;
    if !body_wrapper.is_empty()
        || body_field.number != TABLE_ENTRIES_FIELD
        || body_field.payload.is_none()
    {
        return Err(DecodeError::candidate());
    }
    let body_payload = body_field.payload.ok_or_else(DecodeError::candidate)?;
    let body_view = pages_body_codec::decode_section_boundary(
        body_payload,
        body_options(body_payload, options),
    )
    .map_err(|_| DecodeError::candidate())?;
    if body_view.character_index() != write.character_index()
        || body_view
            .section()
            .is_none_or(|value| value.identifier() != write.reference_identifier())
    {
        return Err(DecodeError::candidate());
    }
    let text_view = text_storage_codec::decode_storage_text(
        storage,
        text_storage_codec::DecodeOptions::new(
            storage.len().max(1),
            options.max_fields,
            options.max_work_bytes.max(storage.len().saturating_mul(4)),
            options.max_nesting,
        ),
    )
    .map_err(|_| DecodeError::candidate())?;
    let Some(fragment) = text_view.fragments().next() else {
        return Err(DecodeError::candidate());
    };
    if fragment.as_bytes() != expected.as_slice() || text_view.fragments().count() != 1 {
        return Err(DecodeError::candidate());
    }
    Ok(())
}
