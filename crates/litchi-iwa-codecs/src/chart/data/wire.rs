use super::{
    DecodeError, DecodeErrorKind, DecodeLimit, DecodeOptions, DecodeReport, MAX_RECURSION_LIMIT,
};

#[derive(Debug)]
pub(super) struct Budget {
    pub(super) options: DecodeOptions,
    pub(super) report: DecodeReport,
}

impl Budget {
    pub(super) const fn new(options: DecodeOptions, source_bytes: usize) -> Self {
        Self {
            options,
            report: DecodeReport {
                source_bytes,
                fields: 0,
                work_bytes: 0,
                max_depth: 0,
                cell_count: 0,
                label_count: 0,
                text_bytes: 0,
                allocations: 0,
                retained_bytes: source_bytes,
            },
        }
    }

    pub(super) fn root_message(&mut self) -> Result<(), DecodeErrorKind> {
        if self.report.source_bytes > self.options.max_input_bytes {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Bytes {
                observed: self.report.source_bytes,
                maximum: self.options.max_input_bytes,
            }));
        }
        self.nested_message(self.report.source_bytes, 1)
    }

    pub(super) fn nested_message(
        &mut self,
        bytes: usize,
        depth: u32,
    ) -> Result<(), DecodeErrorKind> {
        self.observe_depth(depth)?;
        let amount = bytes.checked_mul(2).unwrap_or(usize::MAX);
        self.work(amount)
    }

    pub(super) fn buffa(&mut self, bytes: usize) -> Result<(), DecodeErrorKind> {
        self.work(bytes)
    }

    pub(super) fn observe_depth(&mut self, depth: u32) -> Result<(), DecodeErrorKind> {
        self.report.max_depth = self.report.max_depth.max(depth);
        if depth > self.options.max_depth || depth > MAX_RECURSION_LIMIT {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Nesting {
                observed: depth,
                maximum: self.options.max_depth.min(MAX_RECURSION_LIMIT),
            }));
        }
        Ok(())
    }

    pub(super) fn field(&mut self) -> Result<(), DecodeErrorKind> {
        let observed = self.report.fields.checked_add(1).unwrap_or(usize::MAX);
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
        let observed = self
            .report
            .work_bytes
            .checked_add(bytes)
            .unwrap_or(usize::MAX);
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
        let count = self.report.label_count.checked_add(1).unwrap_or(usize::MAX);
        self.report.label_count = count;
        if count > self.options.max_label_count {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Labels {
                observed: count,
                maximum: self.options.max_label_count,
            }));
        }
        let text = self
            .report
            .text_bytes
            .checked_add(bytes)
            .unwrap_or(usize::MAX);
        self.report.text_bytes = text;
        if text > self.options.max_text_bytes {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Text {
                observed: text,
                maximum: self.options.max_text_bytes,
            }));
        }
        Ok(())
    }

    pub(super) fn cell(&mut self) -> Result<(), DecodeErrorKind> {
        let count = self.report.cell_count.checked_add(1).unwrap_or(usize::MAX);
        self.report.cell_count = count;
        if count > self.options.max_cells {
            return Err(DecodeErrorKind::Limit(DecodeLimit::Cells {
                observed: count,
                maximum: self.options.max_cells,
            }));
        }
        Ok(())
    }

    pub(super) fn finish_error(self, kind: DecodeErrorKind) -> DecodeError {
        DecodeError::new(kind, self.report)
    }
}

#[derive(Debug, Clone, Copy)]
pub(super) enum WireValue<'source> {
    Varint,
    Fixed64(&'source [u8]),
    LengthDelimited(&'source [u8]),
    Group,
    Fixed32,
}

#[derive(Debug, Clone, Copy)]
pub(super) struct WireField<'source> {
    pub(super) number: u32,
    pub(super) wire_type: buffa::encoding::WireType,
    pub(super) value: WireValue<'source>,
}

impl<'source> WireField<'source> {
    pub(super) fn fixed64(self) -> Result<&'source [u8], DecodeErrorKind> {
        if self.wire_type != buffa::encoding::WireType::Fixed64 {
            return Err(DecodeErrorKind::Wire(
                buffa::DecodeError::WireTypeMismatch {
                    field_number: self.number,
                    expected: buffa::encoding::WireType::Fixed64 as u8,
                    actual: self.wire_type as u8,
                },
            ));
        }
        let WireValue::Fixed64(value) = self.value else {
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
            let (_value, canonical) =
                crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
            if !canonical {
                return Err(DecodeErrorKind::NonCanonical("protobuf varint value"));
            }
            WireValue::Varint
        },
        buffa::encoding::WireType::Fixed64 => {
            WireValue::Fixed64(crate::input::take_exact(source, 8).map_err(DecodeErrorKind::Wire)?)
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
            let _ = crate::input::take_exact(source, 4).map_err(DecodeErrorKind::Wire)?;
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
    if number == 0 || number > buffa::encoding::MAX_FIELD_NUMBER {
        return Err(DecodeErrorKind::Wire(
            buffa::DecodeError::InvalidFieldNumber,
        ));
    }
    let wire_type =
        buffa::encoding::WireType::from_u32(raw_tag & 7).map_err(DecodeErrorKind::Wire)?;
    let value = match wire_type {
        buffa::encoding::WireType::Varint => {
            let _ = crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
            WireValue::Varint
        },
        buffa::encoding::WireType::Fixed64 => {
            WireValue::Fixed64(crate::input::take_exact(source, 8).map_err(DecodeErrorKind::Wire)?)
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
            let _ = crate::input::take_exact(source, 4).map_err(DecodeErrorKind::Wire)?;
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
                let _ =
                    crate::input::take_varint_consuming(source).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::Fixed64 => {
                let _ = crate::input::take_exact(source, 8).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::LengthDelimited => {
                let length = usize::try_from(
                    crate::input::take_varint_consuming(source)
                        .map_err(DecodeErrorKind::Wire)?
                        .0,
                )
                .map_err(|_error| DecodeErrorKind::Wire(buffa::DecodeError::MessageTooLarge))?;
                let _ = crate::input::take_exact(source, length).map_err(DecodeErrorKind::Wire)?;
            },
            buffa::encoding::WireType::StartGroup => skip_unchecked_group(source, number)?,
            buffa::encoding::WireType::Fixed32 => {
                let _ = crate::input::take_exact(source, 4).map_err(DecodeErrorKind::Wire)?;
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
