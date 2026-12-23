use super::{
    AUTHOR_COLOR_FIELD, AUTHOR_IS_PUBLIC_FIELD, AUTHOR_NAME_FIELD, AUTHOR_PUBLIC_ID_FIELD,
    AUTHOR_PUBLIC_IDS_FIELD, COLOR_ALPHA_FIELD, COLOR_BLACK_FIELD, COLOR_BLUE_FIELD,
    COLOR_CYAN_FIELD, COLOR_GREEN_FIELD, COLOR_MAGENTA_FIELD, COLOR_MODEL_FIELD, COLOR_RED_FIELD,
    COLOR_RGBSPACE_FIELD, COLOR_WHITE_FIELD, COLOR_YELLOW_FIELD, ColorSnapshot,
    MAX_DEFAULT_ALLOCATIONS, MAX_DEFAULT_FIELDS, MAX_DEFAULT_OUTPUT_BYTES, MAX_DEFAULT_TEXT_BYTES,
    MAX_DEFAULT_WORK_BYTES, REFERENCE_IDENTIFIER_FIELD, STORAGE_AUTHOR_FIELD, fmt,
};
use buffa::ViewEncode as _;
use litchi_iwa_protos::buffa_annotation_author_generated::LitchiIwaAnnotationAuthorProjection as projection;

/// A color value supplied by a package owner for a generated author.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct AuthorColorWrite {
    model: i32,
    red: Option<f32>,
    green: Option<f32>,
    blue: Option<f32>,
    alpha: Option<f32>,
    cyan: Option<f32>,
    magenta: Option<f32>,
    yellow: Option<f32>,
    black: Option<f32>,
    white: Option<f32>,
    rgbspace: Option<i32>,
}

/// Concise neutral spelling for a color supplied by the package owner.
pub type ColorWrite = AuthorColorWrite;

impl AuthorColorWrite {
    /// Construct a color from all native optional scalar presences.
    #[must_use]
    pub const fn new(
        model: i32,
        red: Option<f32>,
        green: Option<f32>,
        blue: Option<f32>,
        alpha: Option<f32>,
        cyan: Option<f32>,
        magenta: Option<f32>,
        yellow: Option<f32>,
        black: Option<f32>,
        white: Option<f32>,
        rgbspace: Option<i32>,
    ) -> Self {
        Self {
            model,
            red,
            green,
            blue,
            alpha,
            cyan,
            magenta,
            yellow,
            black,
            white,
            rgbspace,
        }
    }

    /// Copy a decoded color into a write value without changing presence.
    #[must_use]
    pub const fn from_snapshot(color: ColorSnapshot) -> Self {
        Self::new(
            color.model,
            color.red,
            color.green,
            color.blue,
            color.alpha,
            color.cyan,
            color.magenta,
            color.yellow,
            color.black,
            color.white,
            color.rgbspace,
        )
    }
}

/// Bounded author values supplied by a package owner.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct AnnotationAuthorWrite<'source> {
    name: Option<&'source str>,
    color: Option<AuthorColorWrite>,
    public_id: Option<&'source str>,
    is_public_author: Option<bool>,
    public_ids: &'source [&'source str],
}

/// Concise neutral spelling for a package-owned author write.
pub type AuthorWrite<'source> = AnnotationAuthorWrite<'source>;

impl<'source> AnnotationAuthorWrite<'source> {
    /// Build an author write while preserving every optional native field.
    #[must_use]
    pub const fn new(
        name: Option<&'source str>,
        color: Option<AuthorColorWrite>,
        public_id: Option<&'source str>,
        is_public_author: Option<bool>,
        public_ids: &'source [&'source str],
    ) -> Self {
        Self {
            name,
            color,
            public_id,
            is_public_author,
            public_ids,
        }
    }
}

/// Canonical author-storage values supplied by a package owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AnnotationAuthorStorageWrite<'source> {
    author_identifiers: &'source [u64],
}

/// Concise neutral spelling for a package-owned storage write.
pub type AuthorStorageWrite<'source> = AnnotationAuthorStorageWrite<'source>;

impl<'source> AnnotationAuthorStorageWrite<'source> {
    #[must_use]
    pub const fn new(author_identifiers: &'source [u64]) -> Self {
        Self { author_identifiers }
    }
}

/// Finite output policy for generated author/storage writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct EncodeOptions {
    max_output_bytes: usize,
    max_fields: usize,
    max_work_bytes: usize,
    max_references: usize,
    max_text_bytes: usize,
    max_allocations: usize,
}

impl EncodeOptions {
    #[must_use]
    pub const fn new(
        max_output_bytes: usize,
        max_fields: usize,
        max_work_bytes: usize,
        max_references: usize,
        max_text_bytes: usize,
        max_allocations: usize,
    ) -> Self {
        Self {
            max_output_bytes,
            max_fields,
            max_work_bytes,
            max_references,
            max_text_bytes,
            max_allocations,
        }
    }

    #[must_use]
    pub const fn for_author(_write: &AnnotationAuthorWrite<'_>) -> Self {
        Self::new(
            MAX_DEFAULT_OUTPUT_BYTES,
            MAX_DEFAULT_FIELDS,
            MAX_DEFAULT_WORK_BYTES,
            0,
            MAX_DEFAULT_TEXT_BYTES,
            MAX_DEFAULT_ALLOCATIONS,
        )
    }

    #[must_use]
    pub const fn for_storage(write: &AnnotationAuthorStorageWrite<'_>) -> Self {
        Self::new(
            MAX_DEFAULT_OUTPUT_BYTES,
            MAX_DEFAULT_FIELDS,
            MAX_DEFAULT_WORK_BYTES,
            write.author_identifiers.len().saturating_add(1),
            0,
            MAX_DEFAULT_ALLOCATIONS,
        )
    }

    #[must_use]
    pub const fn with_max_output_bytes(mut self, maximum: usize) -> Self {
        self.max_output_bytes = maximum;
        self
    }
    #[must_use]
    pub const fn with_max_fields(mut self, maximum: usize) -> Self {
        self.max_fields = maximum;
        self
    }
    #[must_use]
    pub const fn with_max_work_bytes(mut self, maximum: usize) -> Self {
        self.max_work_bytes = maximum;
        self
    }
    #[must_use]
    pub const fn with_max_references(mut self, maximum: usize) -> Self {
        self.max_references = maximum;
        self
    }
    #[must_use]
    pub const fn with_max_text_bytes(mut self, maximum: usize) -> Self {
        self.max_text_bytes = maximum;
        self
    }
    #[must_use]
    pub const fn with_max_allocations(mut self, maximum: usize) -> Self {
        self.max_allocations = maximum;
        self
    }
}

/// Exact output accounting for a canonical author/storage write.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct EncodeReport {
    output_bytes: usize,
    fields: usize,
    work_bytes: usize,
    references: usize,
    text_bytes: usize,
    allocations: usize,
}

impl EncodeReport {
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }
    #[must_use]
    pub const fn fields(self) -> usize {
        self.fields
    }
    #[must_use]
    pub const fn work_bytes(self) -> usize {
        self.work_bytes
    }
    #[must_use]
    pub const fn references(self) -> usize {
        self.references
    }
    #[must_use]
    pub const fn text_bytes(self) -> usize {
        self.text_bytes
    }
    #[must_use]
    pub const fn allocations(self) -> usize {
        self.allocations
    }
}

/// Typed bounded encode failure.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EncodeError {
    pub(super) kind: EncodeErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum EncodeErrorKind {
    Wire(buffa::EncodeError),
    Resource(EncodeLimit),
    InvalidInput(&'static str),
    Allocation { amount: usize },
    Verification,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum EncodeLimit {
    OutputBytes { observed: usize, maximum: usize },
    Fields { observed: usize, maximum: usize },
    Work { observed: usize, maximum: usize },
    References { observed: usize, maximum: usize },
    Text { observed: usize, maximum: usize },
    Allocations { observed: usize, maximum: usize },
}

impl EncodeError {
    const fn invalid(field: &'static str) -> Self {
        Self {
            kind: EncodeErrorKind::InvalidInput(field),
        }
    }

    const fn resource(limit: EncodeLimit) -> Self {
        Self {
            kind: EncodeErrorKind::Resource(limit),
        }
    }
}

impl fmt::Display for EncodeError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match &self.kind {
            EncodeErrorKind::Wire(error) => error.fmt(formatter),
            EncodeErrorKind::Resource(EncodeLimit::OutputBytes { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author output limit exceeded: observed {observed}, maximum {maximum}"
            ),
            EncodeErrorKind::Resource(EncodeLimit::Fields { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author field limit exceeded: observed {observed}, maximum {maximum}"
            ),
            EncodeErrorKind::Resource(EncodeLimit::Work { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author work limit exceeded: observed {observed}, maximum {maximum}"
            ),
            EncodeErrorKind::Resource(EncodeLimit::References { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author reference limit exceeded: observed {observed}, maximum {maximum}"
            ),
            EncodeErrorKind::Resource(EncodeLimit::Text { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author text limit exceeded: observed {observed}, maximum {maximum}"
            ),
            EncodeErrorKind::Resource(EncodeLimit::Allocations { observed, maximum }) => write!(
                formatter,
                "iWork annotation-author allocation limit exceeded: observed {observed}, maximum {maximum}"
            ),
            EncodeErrorKind::InvalidInput(field) => {
                write!(formatter, "invalid iWork annotation-author input: {field}")
            },
            EncodeErrorKind::Allocation { amount } => write!(
                formatter,
                "cannot allocate iWork annotation-author output for {amount} bytes"
            ),
            EncodeErrorKind::Verification => {
                formatter.write_str("iWork annotation-author Buffa output verification failed")
            },
        }
    }
}

impl std::error::Error for EncodeError {}

impl From<buffa::EncodeError> for EncodeError {
    fn from(error: buffa::EncodeError) -> Self {
        Self {
            kind: EncodeErrorKind::Wire(error),
        }
    }
}

/// Encode a canonical author payload through a private Buffa view.
pub fn encode_annotation_author(
    write: &AnnotationAuthorWrite<'_>,
    options: EncodeOptions,
) -> Result<Vec<u8>, EncodeError> {
    Ok(encode_annotation_author_with_report(write, options)?.0)
}

/// Compatibility spelling for package-owned generated authors.
pub fn canonical_annotation_author(
    write: &AnnotationAuthorWrite<'_>,
    options: EncodeOptions,
) -> Result<Vec<u8>, EncodeError> {
    encode_annotation_author(write, options)
}

/// Encode a canonical author and return exact output accounting.
pub fn encode_annotation_author_with_report(
    write: &AnnotationAuthorWrite<'_>,
    options: EncodeOptions,
) -> Result<(Vec<u8>, EncodeReport), EncodeError> {
    validate_author_write(write)?;
    let report = author_report(write)?;
    preflight_encode(report, options)?;
    let view = author_view(write);
    let measured = usize::try_from(view.try_encoded_len()?).map_err(|_error| EncodeError {
        kind: EncodeErrorKind::Verification,
    })?;
    if measured != report.output_bytes {
        return Err(EncodeError {
            kind: EncodeErrorKind::Verification,
        });
    }
    encode_view(view, report.output_bytes, options.max_output_bytes).map(|bytes| (bytes, report))
}

/// Encode canonical author storage through a private Buffa view.
pub fn encode_annotation_author_storage(
    write: &AnnotationAuthorStorageWrite<'_>,
    options: EncodeOptions,
) -> Result<Vec<u8>, EncodeError> {
    Ok(encode_annotation_author_storage_with_report(write, options)?.0)
}

/// Compatibility spelling for a canonical storage payload.
pub fn canonical_annotation_author_storage(
    write: &AnnotationAuthorStorageWrite<'_>,
    options: EncodeOptions,
) -> Result<Vec<u8>, EncodeError> {
    encode_annotation_author_storage(write, options)
}

/// Concise neutral spelling for a package-owned canonical author.
pub fn canonical_author(
    write: &AuthorWrite<'_>,
    options: EncodeOptions,
) -> Result<Vec<u8>, EncodeError> {
    encode_annotation_author(write, options)
}

/// Concise neutral spelling for a package-owned canonical author storage.
pub fn canonical_author_storage(
    write: &AuthorStorageWrite<'_>,
    options: EncodeOptions,
) -> Result<Vec<u8>, EncodeError> {
    encode_annotation_author_storage(write, options)
}

/// Encode canonical author storage and return exact output accounting.
pub fn encode_annotation_author_storage_with_report(
    write: &AnnotationAuthorStorageWrite<'_>,
    options: EncodeOptions,
) -> Result<(Vec<u8>, EncodeReport), EncodeError> {
    validate_storage_write(write)?;
    let report = storage_report(write)?;
    preflight_encode(report, options)?;
    let view = storage_view(write);
    let measured = usize::try_from(view.try_encoded_len()?).map_err(|_error| EncodeError {
        kind: EncodeErrorKind::Verification,
    })?;
    if measured != report.output_bytes {
        return Err(EncodeError {
            kind: EncodeErrorKind::Verification,
        });
    }
    encode_view(view, report.output_bytes, options.max_output_bytes).map(|bytes| (bytes, report))
}

fn encode_view<'source, V>(
    view: V,
    output_bytes: usize,
    maximum: usize,
) -> Result<Vec<u8>, EncodeError>
where
    V: buffa::ViewEncode<'source>,
{
    let mut output = Vec::new();
    output
        .try_reserve_exact(output_bytes)
        .map_err(|_| EncodeErrorKind::Allocation {
            amount: output_bytes,
        })
        .map_err(|kind| EncodeError { kind })?;
    let max = u32::try_from(maximum).unwrap_or(u32::MAX);
    let encoded = view.try_encode_bounded(max, &mut output)?;
    if usize::try_from(encoded).ok() != Some(output_bytes) || output.len() != output_bytes {
        return Err(EncodeError {
            kind: EncodeErrorKind::Verification,
        });
    }
    Ok(output)
}

fn author_view<'source>(
    write: &AnnotationAuthorWrite<'source>,
) -> projection::AnnotationAuthorArchiveView<'source> {
    projection::AnnotationAuthorArchiveView {
        name: write.name,
        color: write
            .color
            .map(color_view)
            .map(buffa::MessageFieldView::set)
            .unwrap_or_else(buffa::MessageFieldView::unset),
        public_id: write.public_id,
        is_public_author: write.is_public_author,
        public_ids: write.public_ids.iter().copied().collect(),
    }
}

fn color_view<'source>(write: AuthorColorWrite) -> projection::ColorView<'source> {
    projection::ColorView {
        model: write.model,
        r: write.red,
        g: write.green,
        b: write.blue,
        a: write.alpha,
        c: write.cyan,
        m: write.magenta,
        y: write.yellow,
        k: write.black,
        w: write.white,
        rgbspace: write.rgbspace,
        ..Default::default()
    }
}

fn storage_view<'source>(
    write: &AnnotationAuthorStorageWrite<'source>,
) -> projection::AnnotationAuthorStorageArchiveView<'source> {
    projection::AnnotationAuthorStorageArchiveView {
        annotation_author: write
            .author_identifiers
            .iter()
            .copied()
            .map(reference_view)
            .collect(),
    }
}

fn reference_view<'source>(identifier: u64) -> projection::ReferenceView<'source> {
    projection::ReferenceView {
        identifier,
        ..Default::default()
    }
}

fn validate_author_write(write: &AnnotationAuthorWrite<'_>) -> Result<(), EncodeError> {
    for value in [write.name, write.public_id]
        .into_iter()
        .flatten()
        .chain(write.public_ids.iter().copied())
    {
        if value.len() > MAX_DEFAULT_TEXT_BYTES {
            return Err(EncodeError::invalid("text exceeds default bound"));
        }
    }
    if let Some(color) = write.color {
        for value in [
            color.red,
            color.green,
            color.blue,
            color.alpha,
            color.cyan,
            color.magenta,
            color.yellow,
            color.black,
            color.white,
        ]
        .into_iter()
        .flatten()
        {
            if !value.is_finite() {
                return Err(EncodeError::invalid("color channel is non-finite"));
            }
        }
    }
    Ok(())
}

fn validate_storage_write(write: &AnnotationAuthorStorageWrite<'_>) -> Result<(), EncodeError> {
    if write.author_identifiers.contains(&0) {
        return Err(EncodeError::invalid("author identifier is zero"));
    }
    Ok(())
}

fn author_report(write: &AnnotationAuthorWrite<'_>) -> Result<EncodeReport, EncodeError> {
    let color_bytes = write
        .color
        .map(color_encoded_len)
        .unwrap_or(Some(0))
        .ok_or_else(|| EncodeError::invalid("author color length overflow"))?;
    let mut output_bytes = 0usize;
    let mut fields = 0usize;
    let mut text_bytes = 0usize;
    for (field, value) in [
        (AUTHOR_NAME_FIELD, write.name),
        (AUTHOR_PUBLIC_ID_FIELD, write.public_id),
    ] {
        if let Some(value) = value {
            output_bytes = output_bytes
                .checked_add(
                    length_field_len(field, value.len())
                        .ok_or_else(|| EncodeError::invalid("author output length overflow"))?,
                )
                .ok_or_else(|| EncodeError::invalid("author output length overflow"))?;
            fields += 1;
            text_bytes = text_bytes
                .checked_add(value.len())
                .ok_or_else(|| EncodeError::invalid("author text length overflow"))?;
        }
    }
    if let Some(color) = write.color {
        output_bytes = output_bytes
            .checked_add(
                length_field_len(AUTHOR_COLOR_FIELD, color_bytes)
                    .ok_or_else(|| EncodeError::invalid("author color length overflow"))?,
            )
            .ok_or_else(|| EncodeError::invalid("author output length overflow"))?;
        fields += 1;
        fields = fields
            .checked_add(color_fields(color))
            .ok_or_else(|| EncodeError::invalid("author field count overflow"))?;
    }
    if let Some(value) = write.is_public_author {
        output_bytes = output_bytes
            .checked_add(varint_field_len(AUTHOR_IS_PUBLIC_FIELD, u64::from(value)))
            .ok_or_else(|| EncodeError::invalid("author output length overflow"))?;
        fields += 1;
    }
    for value in write.public_ids.iter() {
        output_bytes = output_bytes
            .checked_add(
                length_field_len(AUTHOR_PUBLIC_IDS_FIELD, value.len())
                    .ok_or_else(|| EncodeError::invalid("author output length overflow"))?,
            )
            .ok_or_else(|| EncodeError::invalid("author output length overflow"))?;
        fields += 1;
        text_bytes = text_bytes
            .checked_add(value.len())
            .ok_or_else(|| EncodeError::invalid("author text length overflow"))?;
    }
    let work_bytes = output_bytes
        .checked_mul(4)
        .ok_or_else(|| EncodeError::invalid("author work length overflow"))?
        .max(1);
    let allocations = usize::from(output_bytes != 0)
        .checked_add(usize::from(write.color.is_some()))
        .and_then(|value| value.checked_add(usize::from(!write.public_ids.is_empty())))
        .ok_or_else(|| EncodeError::invalid("author allocation count overflow"))?;
    Ok(EncodeReport {
        output_bytes,
        fields,
        work_bytes,
        references: 0,
        text_bytes,
        allocations,
    })
}

fn color_fields(color: AuthorColorWrite) -> usize {
    1 + [
        color.red,
        color.green,
        color.blue,
        color.alpha,
        color.cyan,
        color.magenta,
        color.yellow,
        color.black,
        color.white,
    ]
    .into_iter()
    .filter(Option::is_some)
    .count()
        + usize::from(color.rgbspace.is_some())
}

fn color_encoded_len(color: AuthorColorWrite) -> Option<usize> {
    let mut length = varint_field_len(COLOR_MODEL_FIELD, encode_int32(color.model));
    for (field, value) in [
        (COLOR_RED_FIELD, color.red),
        (COLOR_GREEN_FIELD, color.green),
        (COLOR_BLUE_FIELD, color.blue),
        (COLOR_ALPHA_FIELD, color.alpha),
        (COLOR_CYAN_FIELD, color.cyan),
        (COLOR_MAGENTA_FIELD, color.magenta),
        (COLOR_YELLOW_FIELD, color.yellow),
        (COLOR_BLACK_FIELD, color.black),
        (COLOR_WHITE_FIELD, color.white),
    ] {
        if value.is_some() {
            length = length.checked_add(fixed32_field_len(field))?;
        }
    }
    if let Some(value) = color.rgbspace {
        length = length.checked_add(varint_field_len(COLOR_RGBSPACE_FIELD, encode_int32(value)))?;
    }
    Some(length)
}

fn storage_report(write: &AnnotationAuthorStorageWrite<'_>) -> Result<EncodeReport, EncodeError> {
    let mut output_bytes = 0usize;
    for identifier in write.author_identifiers.iter().copied() {
        let reference = varint_field_len(REFERENCE_IDENTIFIER_FIELD, identifier);
        output_bytes = output_bytes
            .checked_add(
                length_field_len(STORAGE_AUTHOR_FIELD, reference)
                    .ok_or_else(|| EncodeError::invalid("storage output length overflow"))?,
            )
            .ok_or_else(|| EncodeError::invalid("storage output length overflow"))?;
    }
    let references = write.author_identifiers.len();
    let fields = references
        .checked_mul(2)
        .ok_or_else(|| EncodeError::invalid("storage field count overflow"))?;
    let work_bytes = output_bytes
        .checked_mul(4)
        .ok_or_else(|| EncodeError::invalid("storage work length overflow"))?
        .max(1);
    let allocations = usize::from(output_bytes != 0)
        .checked_add(usize::from(!write.author_identifiers.is_empty()))
        .ok_or_else(|| EncodeError::invalid("storage allocation count overflow"))?;
    Ok(EncodeReport {
        output_bytes,
        fields,
        work_bytes,
        references,
        text_bytes: 0,
        allocations,
    })
}

fn preflight_encode(report: EncodeReport, options: EncodeOptions) -> Result<(), EncodeError> {
    let checks = [
        (report.output_bytes > options.max_output_bytes).then_some(EncodeLimit::OutputBytes {
            observed: report.output_bytes,
            maximum: options.max_output_bytes,
        }),
        (report.fields > options.max_fields).then_some(EncodeLimit::Fields {
            observed: report.fields,
            maximum: options.max_fields,
        }),
        (report.work_bytes > options.max_work_bytes).then_some(EncodeLimit::Work {
            observed: report.work_bytes,
            maximum: options.max_work_bytes,
        }),
        (report.references > options.max_references).then_some(EncodeLimit::References {
            observed: report.references,
            maximum: options.max_references,
        }),
        (report.text_bytes > options.max_text_bytes).then_some(EncodeLimit::Text {
            observed: report.text_bytes,
            maximum: options.max_text_bytes,
        }),
        (report.allocations > options.max_allocations).then_some(EncodeLimit::Allocations {
            observed: report.allocations,
            maximum: options.max_allocations,
        }),
    ];
    if let Some(limit) = checks.into_iter().flatten().next() {
        return Err(EncodeError::resource(limit));
    }
    Ok(())
}

fn encode_int32(value: i32) -> u64 {
    if value < 0 {
        u64::from_ne_bytes(i64::from(value).to_ne_bytes())
    } else {
        u64::try_from(value).unwrap_or_default()
    }
}

fn key_len(field: u32, wire_type: u8) -> Option<usize> {
    varint_size((u64::from(field) << 3) | u64::from(wire_type))
}

fn varint_size(mut value: u64) -> Option<usize> {
    let mut size = 1usize;
    while value >= 0x80 {
        value >>= 7;
        size = size.checked_add(1)?;
    }
    Some(size)
}

pub(super) fn varint_field_len(field: u32, value: u64) -> usize {
    key_len(field, 0)
        .unwrap_or(usize::MAX)
        .saturating_add(varint_size(value).unwrap_or(usize::MAX))
}

fn fixed32_field_len(field: u32) -> usize {
    key_len(field, 5).unwrap_or(usize::MAX).saturating_add(4)
}

pub(super) fn length_field_len(field: u32, inner: usize) -> Option<usize> {
    key_len(field, 2)?
        .checked_add(varint_size(u64::try_from(inner).ok()?)?)?
        .checked_add(inner)
}
