use super::{
    DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD, DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
    DRAWABLE_HYPERLINK_FIELD, DRAWABLE_LOCKED_FIELD, DecodeError, DecodeLimit, DecodeOptions,
    DecodeReport, MOVIE_SUPER_FIELD, MoviePropertiesSnapshot, check_report_limits, finish_report,
    parse_message, read_varint, validate_input, varint_len,
};
use litchi_iwa_protos::buffa_keynote_media_properties_generated::LitchiIwaKeynoteMoviePropertiesProjection as projection;

/// Decode one complete MovieArchive payload.
pub fn decode_movie_properties<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<MoviePropertiesSnapshot<'source>, DecodeError> {
    Ok(decode_movie_properties_with_report(source, options)?.0)
}

/// Decode one payload and return exact bounded accounting.
pub fn decode_movie_properties_with_report<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<(MoviePropertiesSnapshot<'source>, DecodeReport), DecodeError> {
    validate_input(source, options)?;
    let scan = scan_source(source, options)?;
    let snapshot = scan.snapshot;
    let report = finish_report(source, scan.accounting, scan.max_depth, options)?;
    check_report_limits(report, options)?;
    Ok((snapshot, report))
}

#[derive(Debug)]
pub(super) struct Scan<'source> {
    pub(super) snapshot: MoviePropertiesSnapshot<'source>,
    pub(super) drawable: Vec<ParsedField>,
    pub(super) super_field: ParsedField,
    pub(super) accounting: Accounting,
    pub(super) max_depth: u32,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Accounting {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct Budget {
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) allocations: usize,
    pub(super) scratch_bytes: usize,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) const fn new() -> Self {
        Self {
            fields: 0,
            work_bytes: 0,
            allocations: 0,
            scratch_bytes: 0,
            max_depth: 0,
        }
    }

    pub(super) fn visit(
        &mut self,
        fields: usize,
        work_bytes: usize,
        options: DecodeOptions,
    ) -> Result<(), DecodeError> {
        self.fields = self.fields.checked_add(fields).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Fields {
                observed: usize::MAX,
                maximum: options.max_fields,
            })
        })?;
        if self.fields > options.max_fields {
            return Err(DecodeError::limit(DecodeLimit::Fields {
                observed: self.fields,
                maximum: options.max_fields,
            }));
        }
        self.work_bytes = self.work_bytes.checked_add(work_bytes).ok_or_else(|| {
            DecodeError::limit(DecodeLimit::Work {
                observed: usize::MAX,
                maximum: options.max_work_bytes,
            })
        })?;
        if self.work_bytes > options.max_work_bytes {
            return Err(DecodeError::limit(DecodeLimit::Work {
                observed: self.work_bytes,
                maximum: options.max_work_bytes,
            }));
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) struct ParsedField {
    pub(super) number: u32,
    pub(super) wire: u8,
    pub(super) start: usize,
    pub(super) key_end: usize,
    pub(super) value_start: usize,
    pub(super) value_end: usize,
    pub(super) end: usize,
    pub(super) value: Option<u64>,
}

pub(super) fn scan_source<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<Scan<'source>, DecodeError> {
    let mut budget = Budget::new();
    let root = parse_message(source, options, &mut budget, 1)?;
    let super_field = unique_known(&root, MOVIE_SUPER_FIELD, "TSD.MovieArchive.super")?;
    require_known_framing(source, super_field, 2, "TSD.MovieArchive.super")?;
    let drawable_source = &source[super_field.value_start..super_field.value_end];
    let drawable = parse_message(drawable_source, options, &mut budget, 2)?;
    let hyperlink = parse_string_field(
        drawable_source,
        &drawable,
        DRAWABLE_HYPERLINK_FIELD,
        "TSD.DrawableArchive.hyperlink",
    )?;
    let locked = parse_bool_field(
        drawable_source,
        &drawable,
        DRAWABLE_LOCKED_FIELD,
        "TSD.DrawableArchive.locked",
    )?;
    let aspect_ratio_locked = parse_bool_field(
        drawable_source,
        &drawable,
        DRAWABLE_ASPECT_RATIO_LOCKED_FIELD,
        "TSD.DrawableArchive.aspect_ratio_locked",
    )?;
    let accessibility_description = parse_string_field(
        drawable_source,
        &drawable,
        DRAWABLE_ACCESSIBILITY_DESCRIPTION_FIELD,
        "TSD.DrawableArchive.accessibility_description",
    )?;
    let strict = MoviePropertiesSnapshot {
        hyperlink,
        locked,
        aspect_ratio_locked,
        accessibility_description,
    };
    let projected = force_buffa(source, options)?;
    if projected != strict {
        return Err(DecodeError::projection());
    }
    let accounting = Accounting {
        fields: budget.fields,
        work_bytes: budget.work_bytes,
        allocations: budget.allocations,
        scratch_bytes: budget.scratch_bytes,
    };
    Ok(Scan {
        snapshot: strict,
        drawable,
        super_field,
        accounting,
        max_depth: budget.max_depth,
    })
}

fn force_buffa<'source>(
    source: &'source [u8],
    options: DecodeOptions,
) -> Result<MoviePropertiesSnapshot<'source>, DecodeError> {
    let view: projection::MovieArchiveLazyView<'source> = options
        .buffa()
        .decode_lazy_view(source)
        .map_err(DecodeError::from)?;
    let drawable = view
        .super_
        .get()
        .map_err(DecodeError::from)?
        .ok_or_else(|| DecodeError::plain("Buffa movie properties projection missing super"))?;
    Ok(MoviePropertiesSnapshot {
        hyperlink: drawable.hyperlink,
        locked: drawable.locked,
        aspect_ratio_locked: drawable.aspect_ratio_locked,
        accessibility_description: drawable.accessibility_description,
    })
}

pub(super) fn unique_known(
    fields: &[ParsedField],
    number: u32,
    name: &'static str,
) -> Result<ParsedField, DecodeError> {
    let mut found = None;
    for field in fields
        .iter()
        .copied()
        .filter(|field| field.number == number)
    {
        if found.is_some() {
            return Err(DecodeError::duplicate(name));
        }
        found = Some(field);
    }
    found.ok_or_else(|| DecodeError::plain(name))
}

fn optional_known(
    fields: &[ParsedField],
    number: u32,
    name: &'static str,
) -> Result<Option<ParsedField>, DecodeError> {
    let mut found = None;
    for field in fields
        .iter()
        .copied()
        .filter(|field| field.number == number)
    {
        if found.is_some() {
            return Err(DecodeError::duplicate(name));
        }
        found = Some(field);
    }
    Ok(found)
}

pub(super) fn require_known_framing(
    source: &[u8],
    field: ParsedField,
    wire: u8,
    name: &'static str,
) -> Result<(), DecodeError> {
    if field.wire != wire {
        return Err(DecodeError::wrong_wire(name));
    }
    if field.key_end - field.start != varint_len(u64::from(field.number << 3 | u32::from(wire))) {
        return Err(DecodeError::noncanonical(name));
    }
    if wire == 2 {
        let (length, length_end) = read_varint(source, field.key_end, field.value_start)?;
        if length_end - field.key_end != varint_len(length) {
            return Err(DecodeError::noncanonical(name));
        }
    }
    Ok(())
}

fn parse_string_field<'source>(
    drawable_source: &'source [u8],
    fields: &[ParsedField],
    number: u32,
    name: &'static str,
) -> Result<Option<&'source str>, DecodeError> {
    let Some(field) = optional_known(fields, number, name)? else {
        return Ok(None);
    };
    require_known_framing(drawable_source, field, 2, name)?;
    std::str::from_utf8(&drawable_source[field.value_start..field.value_end])
        .map(Some)
        .map_err(|_| DecodeError::invalid_utf8(name))
}

fn parse_bool_field(
    drawable_source: &[u8],
    fields: &[ParsedField],
    number: u32,
    name: &'static str,
) -> Result<Option<bool>, DecodeError> {
    let Some(field) = optional_known(fields, number, name)? else {
        return Ok(None);
    };
    require_known_framing(drawable_source, field, 0, name)?;
    let value = field
        .value
        .ok_or_else(|| DecodeError::plain("missing protobuf bool value"))?;
    if value > 1 || field.value_end - field.value_start != 1 {
        return Err(DecodeError::noncanonical(name));
    }
    Ok(Some(value == 1))
}
