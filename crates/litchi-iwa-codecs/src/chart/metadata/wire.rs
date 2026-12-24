use super::{
    DecodeError, DecodeErrorKind, DecodeLimit, DecodeOptions, DecodeReport, MAX_RECURSION_LIMIT,
    NonZeroU64, REFERENCE_DEPRECATED_EXTERNAL_FIELD, REFERENCE_DEPRECATED_TYPE_FIELD,
    REFERENCE_IDENTIFIER_FIELD,
};

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) report: DecodeReport,
}

impl Budget {
    pub(super) fn new(options: DecodeOptions) -> Self {
        Self {
            options,
            report: DecodeReport::default(),
        }
    }

    pub(super) fn root_message(&mut self, bytes: usize, depth: u32) -> Result<(), DecodeErrorKind> {
        self.report.source_bytes = bytes;
        self.report.retained_bytes = bytes;
        if bytes > self.options.max_input_bytes {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Bytes {
                observed: bytes,
                maximum: self.options.max_input_bytes,
            }));
        }
        self.nested_message(bytes, depth)
    }

    pub(super) fn nested_message(
        &mut self,
        bytes: usize,
        depth: u32,
    ) -> Result<(), DecodeErrorKind> {
        self.observe_depth(depth)?;
        self.work(bytes.saturating_mul(2))
    }

    pub(super) fn buffa(&mut self, bytes: usize) -> Result<(), DecodeErrorKind> {
        self.work(bytes)
    }

    fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeErrorKind> {
        self.report.max_depth = self.report.max_depth.max(depth);
        if depth > self.options.max_depth {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.max_depth,
            }));
        }
        if depth > MAX_RECURSION_LIMIT {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: MAX_RECURSION_LIMIT,
            }));
        }
        Ok(())
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeErrorKind> {
        let observed = self.report.fields.saturating_add(1);
        self.report.fields = observed;
        if observed > self.options.max_fields {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Fields {
                observed,
                maximum: self.options.max_fields,
            }));
        }
        Ok(())
    }

    pub(super) fn work(&mut self, bytes: usize) -> Result<(), DecodeErrorKind> {
        let observed = self.report.work_bytes.saturating_add(bytes);
        self.report.work_bytes = observed;
        if observed > self.options.max_work_bytes {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Work {
                observed,
                maximum: self.options.max_work_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn label(
        &mut self,
        bytes: usize,
        _field: &'static str,
    ) -> Result<(), DecodeErrorKind> {
        let labels = self.report.label_count.saturating_add(1);
        if labels > self.options.max_label_count {
            self.report.label_count = labels;
            return Err(DecodeErrorKind::Limit(DecodeLimit::Labels {
                observed: labels,
                maximum: self.options.max_label_count,
            }));
        }
        // Publish the attempted label before checking its text budget so a
        // rejected decode reports both counters consistently.
        self.report.label_count = labels;
        let text = self.report.text_bytes.saturating_add(bytes);
        if text > self.options.max_text_bytes {
            self.report.text_bytes = text;
            return Err(DecodeErrorKind::Limit(DecodeLimit::Text {
                observed: text,
                maximum: self.options.max_text_bytes,
            }));
        }
        self.report.text_bytes = text;
        Ok(())
    }

    pub(super) fn finish_success(self) -> DecodeReport {
        self.report
    }

    pub(super) fn finish_error(self, kind: DecodeErrorKind) -> DecodeError {
        DecodeError::new(kind, self.report)
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) enum WireValue<'source> {
    Varint(u64),
    Fixed64,
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct WireField<'source> {
    pub(super) number: u32,
    wire_type: buffa::encoding::WireType,
    pub(super) value: WireValue<'source>,
}

impl<'source> WireField<'source> {
    pub(super) fn varint(self) -> Result<u64, DecodeErrorKind> {
        if self.wire_type != buffa::encoding::WireType::Varint {
            return Err(DecodeErrorKind::Wire(
                buffa::DecodeError::WireTypeMismatch {
                    field_number: self.number,
                    expected: buffa::encoding::WireType::Varint as u8,
                    actual: self.wire_type as u8,
                },
            ));
        }
        let WireValue::Varint(value) = self.value else {
            return Err(DecodeErrorKind::Projection);
        };
        Ok(value)
    }

    pub(super) fn length_delimited(self) -> Result<&'source [u8], DecodeErrorKind> {
        if self.wire_type != buffa::encoding::WireType::LengthDelimited {
            return Err(DecodeErrorKind::Wire(
                buffa::DecodeError::WireTypeMismatch {
                    field_number: self.number,
                    expected: buffa::encoding::WireType::LengthDelimited as u8,
                    actual: self.wire_type as u8,
                },
            ));
        }
        let WireValue::LengthDelimited(value) = self.value else {
            return Err(DecodeErrorKind::Projection);
        };
        Ok(value)
    }
}

#[derive(Debug, Clone, Copy)]
enum ParseItem<'source> {
    Field(WireField<'source>),
    EndGroup(u32),
}

pub(super) fn next_field<'source>(
    source: &mut &'source [u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<WireField<'source>>, DecodeErrorKind> {
    match parse_field(source, depth, budget)? {
        Some(ParseItem::Field(field)) => Ok(Some(field)),
        Some(ParseItem::EndGroup(number)) => Err(DecodeErrorKind::Wire(
            buffa::DecodeError::InvalidEndGroup(number),
        )),
        None => Ok(None),
    }
}

fn parse_field<'source>(
    source: &mut &'source [u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<ParseItem<'source>>, DecodeErrorKind> {
    if source.is_empty() {
        return Ok(None);
    }
    budget.observe_depth(depth)?;
    let (encoded_tag, canonical) =
        crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
    if !canonical {
        return Err(DecodeErrorKind::NonCanonical("protobuf field key"));
    }
    budget.field()?;
    let raw_tag = u32::try_from(encoded_tag)
        .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::InvalidFieldNumber))?;
    let field_number = raw_tag >> 3;
    if field_number == 0 || field_number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(DecodeErrorKind::Wire(
            buffa::DecodeError::InvalidFieldNumber,
        ));
    }
    let raw_wire = raw_tag & 7;
    let wire_type = buffa::encoding::WireType::from_u32(raw_wire).map_err(DecodeErrorKind::Wire)?;
    let value = match wire_type {
        buffa::encoding::WireType::Varint => {
            let (value, canonical) =
                crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
            if !canonical {
                return Err(DecodeErrorKind::NonCanonical("protobuf varint value"));
            }
            WireValue::Varint(value)
        },
        buffa::encoding::WireType::Fixed64 => {
            crate::input::take_exact(source, 8).map_err(DecodeErrorKind::Wire)?;
            WireValue::Fixed64
        },
        buffa::encoding::WireType::LengthDelimited => {
            let (length, canonical) =
                crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
            if !canonical {
                return Err(DecodeErrorKind::NonCanonical("length-delimited size"));
            }
            let length = usize::try_from(length)
                .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::MessageTooLarge))?;
            WireValue::LengthDelimited(
                crate::input::take_exact(source, length).map_err(DecodeErrorKind::Wire)?,
            )
        },
        buffa::encoding::WireType::StartGroup => {
            let child_depth = depth.saturating_add(1);
            budget.observe_depth(child_depth)?;
            skip_group(source, field_number, child_depth, budget)?;
            WireValue::Group
        },
        buffa::encoding::WireType::EndGroup => return Ok(Some(ParseItem::EndGroup(field_number))),
        buffa::encoding::WireType::Fixed32 => {
            crate::input::take_exact(source, 4).map_err(DecodeErrorKind::Wire)?;
            WireValue::Fixed32
        },
        _ => {
            return Err(DecodeErrorKind::Wire(buffa::DecodeError::InvalidWireType(
                raw_wire,
            )));
        },
    };
    Ok(Some(ParseItem::Field(WireField {
        number: field_number,
        wire_type,
        value,
    })))
}

fn skip_group(
    source: &mut &[u8],
    expected: u32,
    depth: u32,
    budget: &mut Budget,
) -> Result<(), DecodeErrorKind> {
    loop {
        match parse_field(source, depth, budget)? {
            Some(ParseItem::Field(_)) => {},
            Some(ParseItem::EndGroup(number)) if number == expected => return Ok(()),
            Some(ParseItem::EndGroup(number)) => {
                return Err(DecodeErrorKind::Wire(buffa::DecodeError::InvalidEndGroup(
                    number,
                )));
            },
            None => return Err(DecodeErrorKind::Wire(buffa::DecodeError::UnexpectedEof)),
        }
    }
}

pub(super) fn preflight_reference(
    source: &[u8],
    depth: u32,
    budget: &mut Budget,
) -> Result<Option<NonZeroU64>, DecodeErrorKind> {
    budget.nested_message(source.len(), depth)?;
    let mut identifier = None;
    let mut saw_identifier = false;
    let mut saw_deprecated_type = false;
    let mut saw_deprecated_external = false;
    let mut remaining = source;
    while let Some(field) = next_field(&mut remaining, depth, budget)? {
        match field.number {
            REFERENCE_IDENTIFIER_FIELD => {
                if saw_identifier {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSP.Reference.identifier",
                    ));
                }
                let value = field.varint()?;
                saw_identifier = true;
                identifier = NonZeroU64::new(value);
            },
            REFERENCE_DEPRECATED_TYPE_FIELD => {
                if saw_deprecated_type {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSP.Reference.deprecated_type",
                    ));
                }
                saw_deprecated_type = true;
                require_int32(field.varint()?)?;
            },
            REFERENCE_DEPRECATED_EXTERNAL_FIELD => {
                if saw_deprecated_external {
                    return Err(DecodeErrorKind::DuplicateSingular(
                        "TSP.Reference.deprecated_is_external",
                    ));
                }
                saw_deprecated_external = true;
                require_bool(field.varint()?)?;
            },
            _ => {},
        }
    }
    if saw_identifier {
        Ok(identifier)
    } else {
        Err(DecodeErrorKind::MissingRequired("TSP.Reference.identifier"))
    }
}

pub(super) fn require_bool(value: u64) -> Result<bool, DecodeErrorKind> {
    match value {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(DecodeErrorKind::NonCanonical(
            "bool scalar is not zero or one",
        )),
    }
}

pub(super) fn require_int32(value: u64) -> Result<i32, DecodeErrorKind> {
    if value <= i32::MAX as u64 {
        return Ok(value as i32);
    }
    if value >= 0xffff_ffff_8000_0000 {
        return Ok(value as i64 as i32);
    }
    Err(DecodeErrorKind::NonCanonical("int32 scalar encoding"))
}

pub(super) fn parse_unchecked_field<'source>(
    source: &mut &'source [u8],
) -> Result<Option<WireField<'source>>, DecodeErrorKind> {
    if source.is_empty() {
        return Ok(None);
    }
    let (encoded_tag, canonical) =
        crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
    if !canonical {
        return Err(DecodeErrorKind::NonCanonical("protobuf field key"));
    }
    let raw_tag = u32::try_from(encoded_tag)
        .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::InvalidFieldNumber))?;
    let number = raw_tag >> 3;
    if number == 0 {
        return Err(DecodeErrorKind::Wire(
            buffa::DecodeError::InvalidFieldNumber,
        ));
    }
    let wire_type =
        buffa::encoding::WireType::from_u32(raw_tag & 7).map_err(DecodeErrorKind::Wire)?;
    let value = match wire_type {
        buffa::encoding::WireType::Varint => WireValue::Varint(
            crate::input::take_varint_consuming(source)
                .map_err(DecodeErrorKind::Wire)?
                .0,
        ),
        buffa::encoding::WireType::Fixed64 => {
            crate::input::take_exact(source, 8).map_err(DecodeErrorKind::Wire)?;
            WireValue::Fixed64
        },
        buffa::encoding::WireType::LengthDelimited => {
            let length = usize::try_from(
                crate::input::take_varint_consuming(source)
                    .map_err(DecodeErrorKind::Wire)?
                    .0,
            )
            .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::MessageTooLarge))?;
            WireValue::LengthDelimited(
                crate::input::take_exact(source, length).map_err(DecodeErrorKind::Wire)?,
            )
        },
        buffa::encoding::WireType::StartGroup => {
            skip_unchecked_group(source, number)?;
            WireValue::Group
        },
        buffa::encoding::WireType::EndGroup => return Ok(None),
        buffa::encoding::WireType::Fixed32 => {
            crate::input::take_exact(source, 4).map_err(DecodeErrorKind::Wire)?;
            WireValue::Fixed32
        },
        _ => {
            return Err(DecodeErrorKind::Wire(buffa::DecodeError::InvalidWireType(
                raw_tag & 7,
            )));
        },
    };
    Ok(Some(WireField {
        number,
        wire_type,
        value,
    }))
}

fn skip_unchecked_group(source: &mut &[u8], expected: u32) -> Result<(), DecodeErrorKind> {
    while !source.is_empty() {
        let (tag, _) =
            crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
        let number = u32::try_from(tag >> 3)
            .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::InvalidFieldNumber))?;
        let wire =
            buffa::encoding::WireType::from_u32((tag & 7) as u32).map_err(DecodeErrorKind::Wire)?;
        if wire == buffa::encoding::WireType::EndGroup {
            if number == expected {
                return Ok(());
            }
            return Err(DecodeErrorKind::Wire(buffa::DecodeError::InvalidEndGroup(
                number,
            )));
        }
        match wire {
            buffa::encoding::WireType::Varint => {
                crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::Fixed64 => {
                crate::input::take_exact(source, 8).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::LengthDelimited => {
                let length = usize::try_from(
                    crate::input::take_varint_consuming(source)
                        .map_err(DecodeErrorKind::Wire)?
                        .0,
                )
                .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::MessageTooLarge))?;
                crate::input::take_exact(source, length).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::StartGroup => skip_unchecked_group(source, number)?,
            buffa::encoding::WireType::Fixed32 => {
                crate::input::take_exact(source, 4).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::EndGroup => unreachable!(),
            _ => {
                return Err(DecodeErrorKind::Wire(buffa::DecodeError::InvalidWireType(
                    (tag & 7) as u32,
                )));
            },
        }
    }
    Err(DecodeErrorKind::Wire(buffa::DecodeError::UnexpectedEof))
}
