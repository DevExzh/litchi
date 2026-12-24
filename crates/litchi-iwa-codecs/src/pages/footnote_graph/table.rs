use super::{
    BOUNDARY_CHARACTER_INDEX_FIELD, BOUNDARY_OBJECT_FIELD, Budget, DecodeError, DecodeLimit,
    DecodeOptions, DecodeReport, NonZeroU64, REFERENCE_DEPRECATED_EXTERNAL_FIELD,
    REFERENCE_DEPRECATED_TYPE_FIELD, REFERENCE_IDENTIFIER_FIELD, RawField, TABLE_ENTRIES_FIELD,
    body_options, canonical_entry_payload, pages_body_codec, parse_entry_unmetered, parse_field,
    parse_field_unmetered, validate_input,
};

/// Borrowed body-table entry facts.  `raw` is the complete nested
/// `ObjectAttribute` payload; `field_raw` includes its repeated field-1 key
/// and length prefix.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BodyFootnoteEntrySnapshot<'source> {
    pub(super) raw: &'source [u8],
    pub(super) field_raw: &'source [u8],
    pub(super) character_index: u32,
    pub(super) reference_identifier: NonZeroU64,
}

impl<'source> BodyFootnoteEntrySnapshot<'source> {
    /// UTF-16 body position carried by this entry.
    #[must_use]
    pub const fn character_index(self) -> u32 {
        self.character_index
    }

    /// Native reference identity carried by this entry.
    #[must_use]
    pub const fn reference_identifier(self) -> NonZeroU64 {
        self.reference_identifier
    }

    /// Exact nested entry bytes.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.raw
    }

    /// Exact repeated field bytes, including its canonical outer framing.
    #[must_use]
    pub const fn field_raw(self) -> &'source [u8] {
        self.field_raw
    }
}

/// Borrowed table view with allocation-free source-order entry iteration.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BodyFootnoteTableSnapshot<'source> {
    pub(super) source: &'source [u8],
    pub(super) entries: usize,
}

impl<'source> BodyFootnoteTableSnapshot<'source> {
    /// Exact source table bytes.
    #[must_use]
    pub const fn raw(self) -> &'source [u8] {
        self.source
    }

    /// Number of repeated body-footnote entries.
    #[must_use]
    pub const fn len(self) -> usize {
        self.entries
    }

    /// Whether the table has no entries.
    #[must_use]
    pub const fn is_empty(self) -> bool {
        self.entries == 0
    }

    /// Iterate complete borrowed entries in source order.
    #[must_use]
    pub fn entries(self) -> BodyFootnoteEntryIter<'source> {
        BodyFootnoteEntryIter {
            source: self.source,
            yielded: 0,
            maximum: self.entries,
        }
    }
}

/// Allocation-free body-table entry iterator.
#[derive(Debug, Clone, Copy)]
pub struct BodyFootnoteEntryIter<'source> {
    pub(super) source: &'source [u8],
    yielded: usize,
    pub(super) maximum: usize,
}

impl<'source> Iterator for BodyFootnoteEntryIter<'source> {
    type Item = BodyFootnoteEntrySnapshot<'source>;

    fn next(&mut self) -> Option<Self::Item> {
        if self.yielded >= self.maximum {
            return None;
        }
        while !self.source.is_empty() {
            let field = parse_field_unmetered(&mut self.source).ok()??;
            if field.number != TABLE_ENTRIES_FIELD {
                continue;
            }
            let payload = field.payload?;
            let entry = parse_entry_unmetered(payload).ok()?;
            self.yielded = self.yielded.saturating_add(1);
            return Some(BodyFootnoteEntrySnapshot {
                raw: payload,
                field_raw: field.raw,
                character_index: entry.character_index,
                reference_identifier: entry.reference_identifier,
            });
        }
        None
    }
}

/// One requested output entry.  `preserve` copies both nested and enclosing
/// source bytes exactly; `new` emits a canonical entry with no unknowns.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BodyFootnoteEntryWrite<'source> {
    pub(super) raw: Option<&'source [u8]>,
    pub(super) field_raw: Option<&'source [u8]>,
    pub(super) character_index: u32,
    pub(super) reference_identifier: NonZeroU64,
}

impl<'source> BodyFootnoteEntryWrite<'source> {
    /// Build a canonical new body-footnote entry.
    #[must_use]
    pub const fn new(character_index: u32, reference_identifier: NonZeroU64) -> Self {
        Self {
            raw: None,
            field_raw: None,
            character_index,
            reference_identifier,
        }
    }

    /// Retain an existing entry's complete source framing and unknown fields.
    #[must_use]
    pub const fn preserve(entry: BodyFootnoteEntrySnapshot<'source>) -> Self {
        Self {
            raw: Some(entry.raw),
            field_raw: Some(entry.field_raw),
            character_index: entry.character_index,
            reference_identifier: entry.reference_identifier,
        }
    }

    /// Entry UTF-16 position.
    #[must_use]
    pub const fn character_index(self) -> u32 {
        self.character_index
    }

    /// Entry reference identity.
    #[must_use]
    pub const fn reference_identifier(self) -> NonZeroU64 {
        self.reference_identifier
    }

    /// Whether this request retains source bytes rather than creating a
    /// canonical nested entry.
    #[must_use]
    pub const fn preserves_raw(self) -> bool {
        self.raw.is_some() && self.field_raw.is_some()
    }
}

/// Ordered body-table rewrite request.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct BodyFootnoteTableWrite<'entries, 'source> {
    pub(super) entries: &'entries [BodyFootnoteEntryWrite<'source>],
}

impl<'entries, 'source> BodyFootnoteTableWrite<'entries, 'source> {
    /// Build an ordered entry request.
    #[must_use]
    pub const fn new(entries: &'entries [BodyFootnoteEntryWrite<'source>]) -> Self {
        Self { entries }
    }

    /// Borrow requested entries in their output order.
    #[must_use]
    pub const fn entries(self) -> &'entries [BodyFootnoteEntryWrite<'source>] {
        self.entries
    }
}

/// Decode one body-footnote table with exact accounting.
pub fn decode_body_footnote_table(
    source: &[u8],
    options: DecodeOptions,
) -> Result<BodyFootnoteTableSnapshot<'_>, DecodeError> {
    Ok(decode_body_footnote_table_with_report(source, options)?.0)
}

/// Decode one body-footnote table with exact source/resource reporting.
pub fn decode_body_footnote_table_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(BodyFootnoteTableSnapshot<'_>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let mut budget = Budget::new(source, options);
    let entries = scan_table(source, options, &mut budget)?;
    Ok((
        BodyFootnoteTableSnapshot { source, entries },
        budget.report(entries),
    ))
}

/// Compatibility alias using the shorter table spelling.
pub fn decode_footnote_table_with_report(
    source: &[u8],
    options: DecodeOptions,
) -> Result<(BodyFootnoteTableSnapshot<'_>, DecodeReport), DecodeError> {
    decode_body_footnote_table_with_report(source, options)
}

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedEntry {
    pub(super) character_index: u32,
    pub(super) reference_identifier: NonZeroU64,
}

fn scan_table(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<usize, DecodeError> {
    let (_fields, entries) = scan_table_fields(source, options, budget)?;
    Ok(entries.len())
}

pub(super) fn scan_table_fields<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<(Vec<RawField<'source>>, Vec<ParsedEntry>), DecodeError> {
    let mut fields = Vec::new();
    fields
        .try_reserve(source.len().min(options.max_fields))
        .map_err(|_| DecodeError::allocation(source.len().min(options.max_fields)))?;
    let mut entries = Vec::new();
    entries
        .try_reserve(options.max_entries.min(source.len().max(1)))
        .map_err(|_| DecodeError::allocation(options.max_entries.min(source.len().max(1))))?;
    let mut remaining = source;
    while let Some(field) = parse_field(&mut remaining, 1, budget)? {
        if field.number == TABLE_ENTRIES_FIELD {
            if field.wire != 2 {
                return Err(DecodeError::wire(
                    "body footnote table entry is not length-delimited",
                ));
            }
            let payload = field.payload.ok_or_else(DecodeError::candidate)?;
            let parsed = parse_entry(payload, options, budget)?;
            if entries.len() >= options.max_entries {
                return Err(DecodeError::limit(DecodeLimit::Entries {
                    observed: entries.len().saturating_add(1),
                    maximum: options.max_entries,
                }));
            }
            if entries
                .last()
                .is_some_and(|last: &ParsedEntry| last.character_index >= parsed.character_index)
            {
                return Err(DecodeError::ordering());
            }
            if entries.iter().any(|entry: &ParsedEntry| {
                entry.reference_identifier == parsed.reference_identifier
            }) {
                return Err(DecodeError::duplicate_key(
                    "body footnote reference identifier",
                ));
            }
            entries.push(parsed);
        }
        fields.push(field);
    }
    Ok((fields, entries))
}

fn parse_entry(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
) -> Result<ParsedEntry, DecodeError> {
    budget.charge_depth(2)?;
    let mut remaining = source;
    let mut character_index = None;
    let mut reference_identifier = None;
    while let Some(field) = parse_field(&mut remaining, 2, budget)? {
        match field.number {
            BOUNDARY_CHARACTER_INDEX_FIELD => {
                if character_index.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSWP.ObjectAttributeTable.ObjectAttribute.character_index",
                    ));
                }
                if field.wire != 0 || !field.canonical_value {
                    return Err(DecodeError::invalid(
                        "body footnote character index is not canonical",
                    ));
                }
                let value = field.value.ok_or_else(DecodeError::candidate)?;
                character_index = Some(u32::try_from(value).map_err(|_| {
                    DecodeError::invalid("body footnote character index exceeds u32")
                })?);
            },
            BOUNDARY_OBJECT_FIELD => {
                if reference_identifier.is_some() {
                    return Err(DecodeError::duplicate(
                        "TSWP.ObjectAttributeTable.ObjectAttribute.object",
                    ));
                }
                if field.wire != 2 {
                    return Err(DecodeError::wire(
                        "body footnote object reference is not length-delimited",
                    ));
                }
                let payload = field.payload.ok_or_else(DecodeError::candidate)?;
                reference_identifier = Some(parse_reference(payload, 3, budget)?);
            },
            _ => {},
        }
    }
    let expected_index = character_index.ok_or_else(|| {
        DecodeError::missing("TSWP.ObjectAttributeTable.ObjectAttribute.character_index")
    })?;
    let expected_reference = reference_identifier
        .ok_or_else(|| DecodeError::missing("TSWP.ObjectAttributeTable.ObjectAttribute.object"))?;
    // Run the sibling strict Buffa projection as a parity oracle over a
    // canonical known-field projection. Opaque source fields intentionally do
    // not cross that projection: Buffa may reject an overlong unknown scalar
    // even though this source-preserving layer must retain it byte-for-byte.
    let canonical = canonical_entry_payload(expected_index, expected_reference);
    let snapshot =
        pages_body_codec::decode_section_boundary(&canonical, body_options(&canonical, options))
            .map_err(|_| DecodeError::candidate())?;
    if snapshot.character_index() != expected_index
        || snapshot
            .section()
            .is_none_or(|reference| reference.identifier() != expected_reference)
    {
        return Err(DecodeError::candidate());
    }
    Ok(ParsedEntry {
        character_index: expected_index,
        reference_identifier: expected_reference,
    })
}

pub(super) fn parse_reference(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<NonZeroU64, DecodeError> {
    budget.charge_depth(depth)?;
    let mut remaining = source;
    let mut identifier = None;
    while let Some(field) = parse_field(&mut remaining, depth, budget)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {},
            REFERENCE_DEPRECATED_TYPE_FIELD | REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                return Err(DecodeError::invalid(
                    "TSP.Reference deprecated fields are not canonical here",
                ));
            },
            _ => continue,
        }
        if identifier.is_some() {
            return Err(DecodeError::duplicate("TSP.Reference.identifier"));
        }
        if field.wire != 0 || !field.canonical_value {
            return Err(DecodeError::invalid(
                "TSP.Reference.identifier is not canonical",
            ));
        }
        identifier = Some(
            NonZeroU64::new(field.value.ok_or_else(DecodeError::candidate)?)
                .ok_or_else(|| DecodeError::invalid("TSP.Reference.identifier is zero"))?,
        );
    }
    identifier.ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))
}
