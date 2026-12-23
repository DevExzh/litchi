use super::{
    APPLICATION_PRESETS_FIELD, CHART_PRESETS_FIELD, COLOR_PRESETS_FIELD, DOCUMENT_STYLESHEET_FIELD,
    DRAWING_PRESETS_FIELD, DecodeError, DecodeLimit, DecodeOptions, DecodeReport, EXTENSION_FIELDS,
    LEGACY_STYLESHEET_FIELD, MAX_AUTOMATIC_LIMIT, MAX_RECURSION_LIMIT, NEW_PRESET_UUIDS_FIELD,
    OLD_PRESET_UUIDS_FIELD, SourceToken, Span, TABLE_PRESETS_FIELD, TEXT_PRESETS_FIELD,
    THEME_IDENTIFIER_FIELD, ThemeExtension, ThemeReferenceSnapshot, WireField,
};

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    source_bytes: usize,
    source_token: SourceToken,
    pub(super) fields: usize,
    pub(super) work_bytes: usize,
    pub(super) max_depth: u32,
}

impl Budget {
    pub(super) fn new(source: &[u8], options: DecodeOptions) -> Self {
        Self {
            options,
            source_bytes: source.len(),
            source_token: SourceToken::for_source(source),
            fields: 0,
            work_bytes: 0,
            max_depth: 0,
        }
    }

    pub(super) fn from_report(options: DecodeOptions, report: DecodeReport) -> Self {
        Self {
            options,
            source_bytes: report.source_bytes,
            source_token: report.source_token,
            fields: report.fields,
            work_bytes: report.work_bytes,
            max_depth: report.max_depth,
        }
    }

    pub(super) fn add_report(&mut self, report: DecodeReport) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(report.fields)
            .ok_or_else(|| field_overflow(self.options.max_fields))?;
        self.work_bytes = self
            .work_bytes
            .checked_add(report.work_bytes)
            .ok_or_else(|| work_overflow(self.options.max_work_bytes))?;
        self.max_depth = self.max_depth.max(report.max_depth);
        if self.fields > self.options.max_fields {
            return Err(DecodeError::resource(
                DecodeLimit::Fields,
                self.fields,
                self.options.max_fields,
            ));
        }
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::WorkBytes,
                self.work_bytes,
                self.options.max_work_bytes,
            ));
        }
        if self.max_depth > self.options.recursion_limit {
            return Err(DecodeError::resource(
                DecodeLimit::Nesting,
                self.max_depth as usize,
                self.options.recursion_limit as usize,
            ));
        }
        Ok(())
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeError> {
        self.fields = self
            .fields
            .checked_add(1)
            .ok_or_else(|| field_overflow(self.options.max_fields))?;
        if self.fields > self.options.max_fields {
            return Err(DecodeError::resource(
                DecodeLimit::Fields,
                self.fields,
                self.options.max_fields,
            ));
        }
        Ok(())
    }

    pub(super) fn charge_work(&mut self, amount: usize) -> Result<(), DecodeError> {
        self.work_bytes = self
            .work_bytes
            .checked_add(amount)
            .ok_or_else(|| work_overflow(self.options.max_work_bytes))?;
        if self.work_bytes > self.options.max_work_bytes {
            return Err(DecodeError::resource(
                DecodeLimit::WorkBytes,
                self.work_bytes,
                self.options.max_work_bytes,
            ));
        }
        Ok(())
    }

    pub(super) fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeError> {
        self.max_depth = self.max_depth.max(depth);
        if depth > self.options.recursion_limit {
            return Err(DecodeError::resource(
                DecodeLimit::Nesting,
                depth as usize,
                self.options.recursion_limit as usize,
            ));
        }
        Ok(())
    }

    pub(super) fn buffa(&mut self, bytes: usize) -> Result<(), DecodeError> {
        self.charge_work(bytes)
    }

    pub(super) fn decode_report(&self) -> DecodeReport {
        DecodeReport {
            source_bytes: self.source_bytes,
            source_token: self.source_token,
            fields: self.fields,
            work_bytes: self.work_bytes,
            max_depth: self.max_depth,
            allocations: 0,
            retained_bytes: self.source_bytes,
            scratch_bytes: 0,
        }
    }
}

pub(super) fn validate_options(source: &[u8], options: DecodeOptions) -> Result<(), DecodeError> {
    if options.max_message_bytes > MAX_AUTOMATIC_LIMIT {
        return Err(DecodeError::resource(
            DecodeLimit::InputBytes,
            options.max_message_bytes,
            MAX_AUTOMATIC_LIMIT,
        ));
    }
    if source.len() > options.max_message_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::InputBytes,
            source.len(),
            options.max_message_bytes,
        ));
    }
    for (limit, value) in [
        (DecodeLimit::Fields, options.max_fields),
        (DecodeLimit::WorkBytes, options.max_work_bytes),
        (DecodeLimit::OutputBytes, options.max_output_bytes),
        (DecodeLimit::Allocations, options.max_allocations),
        (DecodeLimit::RetainedBytes, options.max_retained_bytes),
        (DecodeLimit::ScratchBytes, options.max_scratch_bytes),
    ] {
        if value > MAX_AUTOMATIC_LIMIT {
            return Err(DecodeError::resource(limit, value, MAX_AUTOMATIC_LIMIT));
        }
    }
    if source.len() > options.max_retained_bytes {
        return Err(DecodeError::resource(
            DecodeLimit::RetainedBytes,
            source.len(),
            options.max_retained_bytes,
        ));
    }
    if options.recursion_limit == 0 || options.recursion_limit > MAX_RECURSION_LIMIT {
        return Err(DecodeError::resource(
            DecodeLimit::Nesting,
            options.recursion_limit as usize,
            MAX_RECURSION_LIMIT as usize,
        ));
    }
    Ok(())
}

pub(super) fn scan_fields<F>(
    source: &[u8],
    depth: u32,
    expected_end_group: Option<u32>,
    budget: &mut Budget,
    visit: F,
) -> Result<usize, DecodeError>
where
    F: FnMut(WireField) -> Result<(), DecodeError>,
{
    let mut visit = visit;
    scan_fields_dyn(source, depth, expected_end_group, budget, &mut visit)
}

fn scan_fields_dyn(
    source: &[u8],
    depth: u32,
    expected_end_group: Option<u32>,
    budget: &mut Budget,
    visit: &mut dyn FnMut(WireField) -> Result<(), DecodeError>,
) -> Result<usize, DecodeError> {
    budget.observe_depth(depth)?;
    let mut cursor = 0usize;
    while cursor < source.len() {
        let start = cursor;
        let (tag, after_tag) = read_varint(source, cursor)?;
        cursor = after_tag;
        let number = u32::try_from(tag >> 3)
            .map_err(|_| DecodeError::invalid("protobuf field number overflows u32"))?;
        let wire_type = u8::try_from(tag & 7)
            .map_err(|_| DecodeError::invalid("protobuf wire type overflows u8"))?;
        if number == 0 || number > 0x1fff_ffff {
            return Err(DecodeError::invalid(
                "protobuf field number is out of range",
            ));
        }
        budget.field()?;
        if wire_type == 4 {
            if expected_end_group == Some(number) {
                budget.charge_work(cursor - start)?;
                return Ok(cursor);
            }
            return Err(DecodeError::invalid("unexpected protobuf end-group"));
        }
        let mut payload_start = cursor;
        match wire_type {
            0 => {
                let (_, after_value) = read_varint(source, cursor)?;
                cursor = after_value;
            },
            1 => {
                cursor = cursor
                    .checked_add(8)
                    .ok_or_else(|| DecodeError::invalid("fixed64 length overflow"))?;
                if cursor > source.len() {
                    return Err(DecodeError::invalid("truncated protobuf fixed64"));
                }
            },
            2 => {
                let (length, after_length) = read_varint(source, cursor)?;
                let length = usize::try_from(length)
                    .map_err(|_| DecodeError::invalid("length-delimited field is too large"))?;
                payload_start = after_length;
                cursor = after_length
                    .checked_add(length)
                    .ok_or_else(|| DecodeError::invalid("length-delimited field overflows"))?;
                if cursor > source.len() {
                    return Err(DecodeError::invalid("truncated length-delimited field"));
                }
            },
            3 => {
                let nested = &source[cursor..];
                let consumed = scan_fields_dyn(
                    nested,
                    depth + 1,
                    Some(number),
                    budget,
                    &mut |_: WireField| Ok(()),
                )?;
                cursor = cursor
                    .checked_add(consumed)
                    .ok_or_else(|| DecodeError::invalid("group length overflows"))?;
            },
            5 => {
                cursor = cursor
                    .checked_add(4)
                    .ok_or_else(|| DecodeError::invalid("fixed32 length overflow"))?;
                if cursor > source.len() {
                    return Err(DecodeError::invalid("truncated protobuf fixed32"));
                }
            },
            _ => return Err(DecodeError::invalid("invalid protobuf wire type")),
        }
        budget.charge_work(cursor - start)?;
        visit(WireField {
            number,
            wire_type,
            span: Span {
                start,
                payload_start,
                payload_end: cursor,
                end: cursor,
            },
        })?;
    }
    if expected_end_group.is_some() {
        Err(DecodeError::invalid("unterminated protobuf group"))
    } else {
        Ok(cursor)
    }
}

pub(super) fn validate_theme_extension(
    source: &[u8],
    extension_field: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let extension = extension_from_field(extension_field)
        .ok_or_else(|| DecodeError::invalid("unknown TSS.ThemeArchive extension"))?;

    // The complete extension remains source-preserving and future fields are
    // accepted. Known repeated TSP.Reference lists still receive a strict
    // nested validation pass so callers can safely project their identifiers.
    scan_fields(source, depth, None, budget, |field| {
        if extension_reference_field(extension, field.number) {
            require_wire(field, 2, "theme preset reference")?;
        }
        Ok(())
    })?;

    let mut cursor = 0usize;
    while cursor < source.len() {
        let field = next_field(source, &mut cursor)
            .ok_or_else(|| DecodeError::invalid("theme extension source changed after scan"))?;
        if extension_reference_field(extension, field.number) {
            validate_reference(
                &source[field.span.payload_start..field.span.payload_end],
                depth + 1,
                budget,
            )?;
        }
    }
    Ok(())
}

pub(super) fn validate_reference(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut identifier = false;
    let mut deprecated_type = false;
    let mut deprecated_is_external = false;
    scan_fields(source, depth, None, budget, |field| {
        match field.number {
            1 => {
                if identifier {
                    return Err(DecodeError::duplicate("TSP.Reference.identifier"));
                }
                identifier = true;
                require_wire(field, 0, "TSP.Reference.identifier")?;
                if scalar_value(source, field)? == 0 {
                    return Err(DecodeError::invalid(
                        "TSP.Reference.identifier must be non-zero",
                    ));
                }
            },
            2 => {
                if deprecated_type {
                    return Err(DecodeError::duplicate("TSP.Reference.deprecated_type"));
                }
                deprecated_type = true;
                require_wire(field, 0, "TSP.Reference.deprecated_type")?;
                require_canonical_int32(
                    scalar_value(source, field)?,
                    "TSP.Reference.deprecated_type",
                )?;
            },
            3 => {
                if deprecated_is_external {
                    return Err(DecodeError::duplicate(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                deprecated_is_external = true;
                require_wire(field, 0, "TSP.Reference.deprecated_is_external")?;
                require_canonical_bool(
                    scalar_value(source, field)?,
                    "TSP.Reference.deprecated_is_external",
                )?;
            },
            _ => {},
        }
        Ok(())
    })?;
    if identifier {
        Ok(())
    } else {
        Err(DecodeError::missing("TSP.Reference.identifier"))
    }
}

pub(super) fn validate_uuid(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut lower = false;
    let mut upper = false;
    scan_fields(source, depth, None, budget, |field| {
        match field.number {
            1 => {
                if lower {
                    return Err(DecodeError::duplicate("TSP.UUID.lower"));
                }
                require_wire(field, 0, "TSP.UUID.lower")?;
                lower = true;
            },
            2 => {
                if upper {
                    return Err(DecodeError::duplicate("TSP.UUID.upper"));
                }
                require_wire(field, 0, "TSP.UUID.upper")?;
                upper = true;
            },
            _ => {},
        }
        Ok(())
    })?;
    if lower && upper {
        Ok(())
    } else {
        Err(DecodeError::invalid(
            "TSP.UUID.lower and upper are required",
        ))
    }
}

pub(super) fn validate_color(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeError> {
    let mut seen = [false; 11];
    scan_fields(source, depth, None, budget, |field| {
        match field.number {
            1 => {
                if seen[0] {
                    return Err(DecodeError::duplicate("TSP.Color.model"));
                }
                require_wire(field, 0, "TSP.Color.model")?;
                require_canonical_int32(scalar_value(source, field)?, "TSP.Color.model")?;
                seen[0] = true;
            },
            3..=11 => {
                let index = usize::try_from(field.number - 2).unwrap_or(usize::MAX);
                if seen.get(index).copied().unwrap_or(false) {
                    return Err(DecodeError::duplicate(format!(
                        "TSP.Color field {}",
                        field.number
                    )));
                }
                require_wire(field, 5, "TSP.Color component")?;
                if let Some(value) = seen.get_mut(index) {
                    *value = true;
                }
            },
            12 => {
                if seen[10] {
                    return Err(DecodeError::duplicate("TSP.Color.rgbspace"));
                }
                require_wire(field, 0, "TSP.Color.rgbspace")?;
                require_canonical_int32(scalar_value(source, field)?, "TSP.Color.rgbspace")?;
                seen[10] = true;
            },
            _ => {},
        }
        Ok(())
    })?;
    if seen[0] {
        Ok(())
    } else {
        Err(DecodeError::missing("TSP.Color.model"))
    }
}

fn scalar_value(source: &[u8], field: WireField) -> Result<u64, DecodeError> {
    let (value, end) = read_varint(source, field.span.payload_start)?;
    if end != field.span.end {
        return Err(DecodeError::invalid(
            "protobuf scalar payload has trailing bytes",
        ));
    }
    Ok(value)
}

fn require_canonical_bool(value: u64, field: &str) -> Result<bool, DecodeError> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeError::noncanonical(format!(
            "{field} bool scalar is not zero or one"
        ))),
    }
}

fn require_canonical_int32(value: u64, field: &str) -> Result<i32, DecodeError> {
    const MIN_SIGN_EXTENDED_INT32: u64 = 0xffff_ffff_8000_0000;
    if value > i32::MAX as u64 && value < MIN_SIGN_EXTENDED_INT32 {
        return Err(DecodeError::noncanonical(format!(
            "{field} is not a sign-extended int32"
        )));
    }
    Ok(value as u32 as i32)
}

pub(super) fn require_wire(field: WireField, expected: u8, name: &str) -> Result<(), DecodeError> {
    if field.wire_type == expected {
        Ok(())
    } else {
        Err(DecodeError::invalid(format!(
            "{name} has wire type {}, expected {expected}",
            field.wire_type
        )))
    }
}

pub(super) fn read_varint(source: &[u8], start: usize) -> Result<(u64, usize), DecodeError> {
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *source
            .get(start + index)
            .ok_or_else(|| DecodeError::invalid("truncated protobuf varint"))?;
        if index > 0 && byte == 0 {
            return Err(DecodeError::noncanonical(
                "protobuf varint is not canonically encoded",
            ));
        }
        if index == 9 && byte > 1 {
            return Err(DecodeError::invalid("protobuf varint is too long"));
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            return Ok((value, start + index + 1));
        }
    }
    Err(DecodeError::invalid("protobuf varint is too long"))
}

fn read_varint_unchecked(source: &[u8], start: usize) -> Option<(u64, usize)> {
    let mut value = 0u64;
    for index in 0..10usize {
        let byte = *source.get(start + index)?;
        if index > 0 && byte == 0 {
            return None;
        }
        if index == 9 && byte > 1 {
            return None;
        }
        value |= u64::from(byte & 0x7f) << (index * 7);
        if byte & 0x80 == 0 {
            return Some((value, start + index + 1));
        }
    }
    None
}

pub(super) fn next_field(source: &[u8], cursor: &mut usize) -> Option<WireField> {
    let start = *cursor;
    let (tag, after_tag) = read_varint_unchecked(source, start)?;
    let number = u32::try_from(tag >> 3).ok()?;
    let wire_type = u8::try_from(tag & 7).ok()?;
    if number == 0 || number > 0x1fff_ffff || wire_type == 4 || wire_type == 6 || wire_type == 7 {
        return None;
    }
    let mut payload_start = after_tag;
    let end = match wire_type {
        0 => read_varint_unchecked(source, after_tag)?.1,
        1 => after_tag.checked_add(8)?,
        2 => {
            let (length, after_length) = read_varint_unchecked(source, after_tag)?;
            payload_start = after_length;
            after_length.checked_add(usize::try_from(length).ok()?)?
        },
        3 => skip_group_unchecked(source, after_tag, number)?,
        5 => after_tag.checked_add(4)?,
        _ => return None,
    };
    if end > source.len() {
        return None;
    }
    *cursor = end;
    Some(WireField {
        number,
        wire_type,
        span: Span {
            start,
            payload_start,
            payload_end: end,
            end,
        },
    })
}

fn skip_group_unchecked(source: &[u8], mut cursor: usize, expected: u32) -> Option<usize> {
    while cursor < source.len() {
        let (tag, after_tag) = read_varint_unchecked(source, cursor)?;
        cursor = after_tag;
        let number = u32::try_from(tag >> 3).ok()?;
        let wire_type = u8::try_from(tag & 7).ok()?;
        match wire_type {
            0 => cursor = read_varint_unchecked(source, cursor)?.1,
            1 => cursor = cursor.checked_add(8)?,
            2 => {
                let (length, after_length) = read_varint_unchecked(source, cursor)?;
                cursor = after_length.checked_add(usize::try_from(length).ok()?)?;
            },
            3 => cursor = skip_group_unchecked(source, cursor, number)?,
            4 if number == expected => return Some(cursor),
            4 => return None,
            5 => cursor = cursor.checked_add(4)?,
            _ => return None,
        }
        if cursor > source.len() {
            return None;
        }
    }
    None
}

pub(super) fn payload(source: &[u8], span: Option<Span>) -> Option<&[u8]> {
    span.map(|span| span.payload(source))
}

pub(super) fn reference_snapshot(source: &[u8]) -> ThemeReferenceSnapshot {
    let mut identifier = 0u64;
    let mut deprecated_type = None;
    let mut deprecated_is_external = None;
    let mut cursor = 0usize;
    while cursor < source.len() {
        let Some(field) = next_field(source, &mut cursor) else {
            break;
        };
        let value =
            read_varint_unchecked(source, field.span.payload_start).map_or(0, |(value, _)| value);
        match field.number {
            1 => identifier = value,
            2 => {
                let value = value as u32;
                deprecated_type = Some(i32::from_ne_bytes(value.to_ne_bytes()));
            },
            3 => deprecated_is_external = Some(value != 0),
            _ => {},
        }
    }
    ThemeReferenceSnapshot {
        identifier,
        deprecated_type,
        deprecated_is_external,
    }
}

pub(super) fn extension_index(field_number: u32) -> Option<usize> {
    EXTENSION_FIELDS
        .iter()
        .position(|number| *number == field_number)
}

pub(super) fn extension_from_field(field_number: u32) -> Option<ThemeExtension> {
    match field_number {
        DRAWING_PRESETS_FIELD => Some(ThemeExtension::Drawing),
        TEXT_PRESETS_FIELD => Some(ThemeExtension::Text),
        CHART_PRESETS_FIELD => Some(ThemeExtension::Chart),
        TABLE_PRESETS_FIELD => Some(ThemeExtension::Table),
        APPLICATION_PRESETS_FIELD => Some(ThemeExtension::Application),
        _ => None,
    }
}

pub(super) fn extension_field(extension: ThemeExtension) -> u32 {
    match extension {
        ThemeExtension::Drawing => DRAWING_PRESETS_FIELD,
        ThemeExtension::Text => TEXT_PRESETS_FIELD,
        ThemeExtension::Chart => CHART_PRESETS_FIELD,
        ThemeExtension::Table => TABLE_PRESETS_FIELD,
        ThemeExtension::Application => APPLICATION_PRESETS_FIELD,
    }
}

pub(super) fn extension_patch_index(extension: ThemeExtension) -> usize {
    extension_index(extension_field(extension)).expect("known theme extension")
}

pub(super) fn extension_reference_field(extension: ThemeExtension, field_number: u32) -> bool {
    match extension {
        ThemeExtension::Drawing => (4..=9).contains(&field_number),
        ThemeExtension::Text => (1..=8).contains(&field_number),
        ThemeExtension::Chart => field_number == 1,
        ThemeExtension::Table => matches!(field_number, 1 | 2),
        ThemeExtension::Application => matches!(field_number, 1 | 2),
    }
}

pub(super) fn is_known_base_or_extension(number: u32) -> bool {
    matches!(
        number,
        LEGACY_STYLESHEET_FIELD
            | THEME_IDENTIFIER_FIELD
            | DOCUMENT_STYLESHEET_FIELD
            | OLD_PRESET_UUIDS_FIELD
            | NEW_PRESET_UUIDS_FIELD
            | COLOR_PRESETS_FIELD
            | DRAWING_PRESETS_FIELD
            | TEXT_PRESETS_FIELD
            | CHART_PRESETS_FIELD
            | TABLE_PRESETS_FIELD
            | APPLICATION_PRESETS_FIELD
    )
}

pub(super) fn field_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::Fields, usize::MAX, maximum)
}

pub(super) fn work_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::WorkBytes, usize::MAX, maximum)
}

pub(super) fn output_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::OutputBytes, usize::MAX, maximum)
}

pub(super) fn retained_overflow(maximum: usize) -> DecodeError {
    DecodeError::resource(DecodeLimit::RetainedBytes, usize::MAX, maximum)
}
