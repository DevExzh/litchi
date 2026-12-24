use super::{
    Budget, DecodeError, DecodeLimit, DecodeOptions, MAX_CFUUID_BYTES, NonZeroU64,
    REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD, UUID_LOWER_FIELD, UUID_UPPER_FIELD, decode_int32_checked,
    field_bytes, field_varint, fmt, require_bool, scan_fields, singular,
};
use litchi_iwa_protos::buffa_pages_hidden_state_generated::LitchiIwaPagesHiddenStateProjection as projection;

/// Exact native UUID value used by the hidden-state graph.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub struct UuidSnapshot {
    pub(super) lower: u64,
    pub(super) upper: u64,
}

impl fmt::Debug for UuidSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.debug_struct("UuidSnapshot").finish()
    }
}

impl UuidSnapshot {
    #[must_use]
    pub const fn new(lower: u64, upper: u64) -> Self {
        Self { lower, upper }
    }

    #[must_use]
    pub const fn lower(self) -> u64 {
        self.lower
    }

    #[must_use]
    pub const fn upper(self) -> u64 {
        self.upper
    }
}

/// Compatibility spelling for callers that use the native type name.
pub type Uuid = UuidSnapshot;

/// Strict native object reference value.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub struct ReferenceSnapshot {
    pub(super) identifier: NonZeroU64,
    pub(super) deprecated_type: Option<i32>,
    pub(super) deprecated_is_external: Option<bool>,
}

impl fmt::Debug for ReferenceSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("ReferenceSnapshot")
            .field("has_deprecated_type", &self.deprecated_type.is_some())
            .field(
                "has_deprecated_is_external",
                &self.deprecated_is_external.is_some(),
            )
            .finish()
    }
}

impl ReferenceSnapshot {
    #[must_use]
    pub const fn new(identifier: NonZeroU64) -> Self {
        Self {
            identifier,
            deprecated_type: None,
            deprecated_is_external: None,
        }
    }

    #[must_use]
    pub const fn with_deprecated(mut self, value: Option<i32>) -> Self {
        self.deprecated_type = value;
        self
    }

    #[must_use]
    pub const fn with_external(mut self, value: Option<bool>) -> Self {
        self.deprecated_is_external = value;
        self
    }

    #[must_use]
    pub const fn identifier(self) -> NonZeroU64 {
        self.identifier
    }

    #[must_use]
    pub const fn deprecated_type(self) -> Option<i32> {
        self.deprecated_type
    }

    #[must_use]
    pub const fn deprecated_is_external(self) -> Option<bool> {
        self.deprecated_is_external
    }
}

/// Presence-preserving `TSP.CFUUIDArchive` identity used by the 6204
/// hidden-state formula-owner record.  The byte form is retained as owned
/// storage so the projection never borrows a generated value.
#[derive(Clone, PartialEq, Eq)]
pub struct CfuuidSnapshot {
    pub(super) uuid_bytes: Option<Vec<u8>>,
    pub(super) words: [Option<u32>; 4],
}

impl fmt::Debug for CfuuidSnapshot {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("CfuuidSnapshot")
            .field("has_uuid_bytes", &self.uuid_bytes.is_some())
            .field("words_present", &self.words.map(|word| word.is_some()))
            .finish()
    }
}

impl CfuuidSnapshot {
    #[must_use]
    pub fn new(uuid_bytes: Option<Vec<u8>>, words: [Option<u32>; 4]) -> Self {
        Self { uuid_bytes, words }
    }

    #[must_use]
    pub fn uuid_bytes(&self) -> Option<&[u8]> {
        self.uuid_bytes.as_deref()
    }

    #[must_use]
    pub const fn words(&self) -> [Option<u32>; 4] {
        self.words
    }

    /// Convert the native four-word representation when it is complete.
    #[must_use]
    pub const fn words_uuid(&self) -> Option<UuidSnapshot> {
        match self.words {
            [Some(w0), Some(w1), Some(w2), Some(w3)] => Some(UuidSnapshot::new(
                w0 as u64 | ((w1 as u64) << 32),
                w2 as u64 | ((w3 as u64) << 32),
            )),
            _ => None,
        }
    }
}

#[allow(
    clippy::needless_lifetimes,
    reason = "The provenance guard associates this strict UUID preflight with the native archive source."
)]
pub(super) fn parse_uuid<'source>(
    source: &'source [u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<UuidSnapshot, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let lower = singular(source, &fields, UUID_LOWER_FIELD, 0, "TSP.UUID.lower")?
        .ok_or_else(|| DecodeError::missing("TSP.UUID.lower"))?;
    let upper = singular(source, &fields, UUID_UPPER_FIELD, 0, "TSP.UUID.upper")?
        .ok_or_else(|| DecodeError::missing("TSP.UUID.upper"))?;
    Ok(UuidSnapshot::new(
        field_varint(source, lower)?,
        field_varint(source, upper)?,
    ))
}

pub(super) fn cross_check_uuid(
    source: &[u8],
    expected: UuidSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::UuidLazyView<'_> = options.buffa().decode_lazy_view(source)?;
    if !view.has_lower()
        || !view.has_upper()
        || view.lower != expected.lower
        || view.upper != expected.upper
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}

pub(super) fn parse_reference(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<ReferenceSnapshot, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let identifier = singular(
        source,
        &fields,
        REFERENCE_IDENTIFIER_FIELD,
        0,
        "TSP.Reference.identifier",
    )?
    .ok_or_else(|| DecodeError::missing("TSP.Reference.identifier"))?;
    let identifier = NonZeroU64::new(field_varint(source, identifier)?)
        .ok_or_else(|| DecodeError::invalid("reference identifier is zero"))?;
    let deprecated_type = singular(
        source,
        &fields,
        REFERENCE_DEPRECATED_TYPE_FIELD,
        0,
        "TSP.Reference.deprecated_type",
    )?
    .map(|field| decode_int32_checked(field_varint(source, field)?))
    .transpose()?;
    let deprecated_is_external = singular(
        source,
        &fields,
        REFERENCE_DEPRECATED_EXTERNAL_FIELD,
        0,
        "TSP.Reference.deprecated_is_external",
    )?
    .map(|field| require_bool(field_varint(source, field)?))
    .transpose()?;
    Ok(ReferenceSnapshot {
        identifier,
        deprecated_type,
        deprecated_is_external,
    })
}

pub(super) fn parse_cfuuid(
    source: &[u8],
    options: DecodeOptions,
    budget: &mut Budget,
    depth: u32,
) -> Result<CfuuidSnapshot, DecodeError> {
    let fields = scan_fields(source, options, budget, depth)?;
    let uuid_bytes = singular(source, &fields, 1, 2, "TSP.CFUUIDArchive.uuid_bytes")?
        .map(|field| field_bytes(source, field))
        .transpose()?
        .map(|bytes| {
            if bytes.len() > MAX_CFUUID_BYTES {
                return Err(DecodeError::limit(DecodeLimit::RetainedBytes {
                    observed: bytes.len(),
                    maximum: MAX_CFUUID_BYTES,
                }));
            }
            budget.retain(bytes.len())?;
            budget.allocation(bytes.len())?;
            let mut owned = Vec::new();
            owned
                .try_reserve_exact(bytes.len())
                .map_err(|_| DecodeError::allocation(bytes.len()))?;
            owned.extend_from_slice(bytes);
            Ok::<Vec<u8>, DecodeError>(owned)
        })
        .transpose()?;
    let mut words = [None; 4];
    for (index, number) in (2..=5).enumerate() {
        words[index] = singular(source, &fields, number, 0, "TSP.CFUUIDArchive.word")?
            .map(|field| {
                u32::try_from(field_varint(source, field)?)
                    .map_err(|_| DecodeError::invalid("CFUUID word is out of range"))
            })
            .transpose()?;
    }
    if let Some(bytes) = uuid_bytes.as_deref() {
        let any_word = words.iter().any(Option::is_some);
        if any_word {
            let [Some(w0), Some(w1), Some(w2), Some(w3)] = words else {
                return Err(DecodeError::invalid(
                    "CFUUID bytes and partial word representation conflict",
                ));
            };
            if bytes.len() != MAX_CFUUID_BYTES {
                return Err(DecodeError::invalid(
                    "CFUUID bytes and word representation conflict",
                ));
            }
            let encoded =
                u128::from_be_bytes(bytes.try_into().map_err(|_| DecodeError::projection())?);
            let words_value = (u128::from(w2) << 96)
                | (u128::from(w3) << 64)
                | (u128::from(w1) << 32)
                | u128::from(w0);
            if encoded != words_value {
                return Err(DecodeError::invalid(
                    "CFUUID bytes and word representation conflict",
                ));
            }
        }
    }
    Ok(CfuuidSnapshot::new(uuid_bytes, words))
}

pub(super) fn cross_check_cfuuid(
    source: &[u8],
    expected: &CfuuidSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::CFUUIDArchiveLazyView<'_> = options.buffa().decode_lazy_view(source)?;
    if view.uuid_bytes != expected.uuid_bytes()
        || view.uuid_w0 != expected.words()[0]
        || view.uuid_w1 != expected.words()[1]
        || view.uuid_w2 != expected.words()[2]
        || view.uuid_w3 != expected.words()[3]
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}

pub(super) fn cross_check_reference(
    source: &[u8],
    expected: ReferenceSnapshot,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let view: projection::ReferenceLazyView<'_> = options.buffa().decode_lazy_view(source)?;
    if !view.has_identifier()
        || view.identifier != expected.identifier.get()
        || view.deprecated_type != expected.deprecated_type
        || view.deprecated_is_external != expected.deprecated_is_external
    {
        return Err(DecodeError::projection());
    }
    Ok(())
}
