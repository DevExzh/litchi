//! Bounded XML emission for one row.

use std::io::Write;

use litchi_core::{Error, ExecutionContext, ExecutionError, Resource};

use super::{
    LocalLimit, MAX_PLAIN_TEXT_SPAN_BYTES, ProducerFailure, StreamingCell, StreamingLimits,
};

pub(super) struct RowWriter<'a> {
    output: &'a mut dyn Write,
    context: &'a ExecutionContext,
    maximum: usize,
    pub(super) bytes: usize,
    pub(super) failure: Option<ProducerFailure>,
}

impl<'a> RowWriter<'a> {
    pub(super) fn new(
        output: &'a mut dyn Write,
        context: &'a ExecutionContext,
        maximum: usize,
    ) -> Self {
        Self {
            output,
            context,
            maximum,
            bytes: 0,
            failure: None,
        }
    }

    fn fail_execution(&mut self, error: &ExecutionError) {
        ProducerFailure::record(&mut self.failure, ProducerFailure::Execution(error.clone()));
    }

    fn fail_limit(&mut self, limit: LocalLimit) {
        ProducerFailure::record(&mut self.failure, ProducerFailure::Limit(limit));
    }

    fn write_bytes(&mut self, bytes: &[u8]) -> litchi_core::Result<()> {
        if let Err(error) = self.context.check() {
            self.fail_execution(&error);
            return Err(Error::Other(error.to_string()));
        }
        let next = self
            .bytes
            .checked_add(bytes.len())
            .ok_or_else(|| Error::InvalidFormat("row XML byte counter overflow".to_string()))?;
        if next > self.maximum {
            self.fail_limit(LocalLimit {
                resource: "row XML bytes",
                observed: u64::try_from(next).unwrap_or(u64::MAX),
                limit: u64::try_from(self.maximum).unwrap_or(u64::MAX),
            });
            return Err(Error::InvalidFormat(
                "row XML fragment exceeds max_row_xml_bytes".to_string(),
            ));
        }
        let amount = u64::try_from(bytes.len())
            .map_err(|_| Error::InvalidFormat("row XML length exceeds u64".to_string()))?;
        if let Err(error) = self.context.consume(Resource::Work, amount) {
            self.fail_execution(&error);
            return Err(Error::Other(error.to_string()));
        }
        self.output.write_all(bytes)?;
        self.bytes = next;
        Ok(())
    }

    fn write_ascii(&mut self, text: &str) -> litchi_core::Result<()> {
        self.write_bytes(text.as_bytes())
    }

    /// Attempts the borrowed-span path for one already-safe UTF-8 span.
    ///
    /// `Fallback` deliberately leaves all failure state untouched. The caller
    /// then uses the scalar path so a row-window or aggregate-Work refusal
    /// reports the same first failing scalar write and cumulative usage as the
    /// original encoder. A cancellation is returned directly because it is an
    /// execution-policy failure rather than a batching boundary.
    fn write_plain_span(&mut self, bytes: &[u8]) -> litchi_core::Result<PlainSpanResult> {
        if let Err(error) = self.context.check() {
            self.fail_execution(&error);
            return Err(Error::Other(error.to_string()));
        }
        let Some(next) = self.bytes.checked_add(bytes.len()) else {
            return Ok(PlainSpanResult::Fallback);
        };
        if next > self.maximum {
            return Ok(PlainSpanResult::Fallback);
        }
        let Ok(amount) = u64::try_from(bytes.len()) else {
            return Ok(PlainSpanResult::Fallback);
        };
        if let Err(error) = self.context.consume(Resource::Work, amount) {
            if matches!(error, ExecutionError::ResourceLimit(_)) {
                return Ok(PlainSpanResult::Fallback);
            }
            self.fail_execution(&error);
            return Err(Error::Other(error.to_string()));
        }
        self.output.write_all(bytes)?;
        self.bytes = next;
        Ok(PlainSpanResult::Written)
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum PlainSpanResult {
    Written,
    Fallback,
}

pub(super) fn emit_scalar_row<'a, R>(
    output: &mut RowWriter<'_>,
    row: R,
    total_cells: usize,
    limits: StreamingLimits,
) -> litchi_core::Result<usize>
where
    R: IntoIterator<Item = StreamingCell<'a>>,
{
    charge_resource(output.context, Resource::Objects, 1, output)?;
    output.write_ascii("<table:table-row>")?;
    let mut cells = row.into_iter();
    let mut row_cells = 0usize;

    loop {
        if let Err(error) = output.context.check() {
            output.fail_execution(&error);
            return Err(Error::Other(error.to_string()));
        }
        let Some(cell) = cells.next() else {
            break;
        };
        let next_row_cells = row_cells
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("row cell counter overflow".to_string()))?;
        if next_row_cells > limits.max_cells_per_row {
            output.fail_limit(LocalLimit {
                resource: "cells per physical row",
                observed: u64::try_from(next_row_cells).unwrap_or(u64::MAX),
                limit: u64::try_from(limits.max_cells_per_row).unwrap_or(u64::MAX),
            });
            return Err(Error::InvalidFormat(
                "row exceeds max_cells_per_row".to_string(),
            ));
        }
        let next_total = total_cells
            .checked_add(next_row_cells)
            .ok_or_else(|| Error::InvalidFormat("cell counter overflow".to_string()))?;
        if next_total > limits.max_cells {
            output.fail_limit(LocalLimit {
                resource: "logical cells",
                observed: u64::try_from(next_total).unwrap_or(u64::MAX),
                limit: u64::try_from(limits.max_cells).unwrap_or(u64::MAX),
            });
            return Err(Error::InvalidFormat(
                "scalar stream exceeds max_cells".to_string(),
            ));
        }
        charge_resource(output.context, Resource::Objects, 1, output)?;
        match cell {
            StreamingCell::Number(value) => {
                if !value.is_finite() {
                    return Err(Error::InvalidFormat(
                        "scalar Number must be finite".to_string(),
                    ));
                }
                let lexical = value.to_string();
                output
                    .write_ascii("<table:table-cell office:value-type=\"float\" office:value=\"")?;
                write_attribute_ascii(output, &lexical)?;
                output.write_ascii("\"/>")?;
            },
            StreamingCell::Text(value) => {
                let value = value.as_ref();
                if value.len() > limits.max_text_bytes {
                    output.fail_limit(LocalLimit {
                        resource: "text bytes",
                        observed: u64::try_from(value.len()).unwrap_or(u64::MAX),
                        limit: u64::try_from(limits.max_text_bytes).unwrap_or(u64::MAX),
                    });
                    return Err(Error::InvalidFormat(
                        "scalar Text exceeds max_text_bytes".to_string(),
                    ));
                }
                charge_input(output.context, value.len(), output)?;
                validate_xml10_core(value)?;
                output.write_ascii("<table:table-cell office:value-type=\"string\"><text:p")?;
                if requires_xml_space_preserve(value) {
                    output.write_ascii(" xml:space=\"preserve\"")?;
                }
                output.write_ascii(">")?;
                write_text(output, value)?;
                output.write_ascii("</text:p></table:table-cell>")?;
            },
            StreamingCell::Boolean(value) => {
                let lexical = if value { "true" } else { "false" };
                output.write_ascii(
                    "<table:table-cell office:value-type=\"boolean\" office:boolean-value=\"",
                )?;
                output.write_ascii(lexical)?;
                output.write_ascii("\"/>")?;
            },
            StreamingCell::Empty => {
                output.write_ascii("<table:table-cell/>")?;
            },
        }
        row_cells = next_row_cells;
    }
    output.write_ascii("</table:table-row>")?;
    Ok(row_cells)
}

fn charge_resource(
    context: &ExecutionContext,
    resource: Resource,
    amount: u64,
    output: &mut RowWriter<'_>,
) -> litchi_core::Result<()> {
    if let Err(error) = context.consume(resource, amount) {
        output.fail_execution(&error);
        return Err(Error::Other(error.to_string()));
    }
    Ok(())
}

fn charge_input(
    context: &ExecutionContext,
    bytes: usize,
    output: &mut RowWriter<'_>,
) -> litchi_core::Result<()> {
    let amount = u64::try_from(bytes)
        .map_err(|_| Error::InvalidFormat("text length exceeds u64".to_string()))?;
    charge_resource(context, Resource::InputBytes, amount, output)
}

fn write_attribute_ascii(output: &mut RowWriter<'_>, value: &str) -> litchi_core::Result<()> {
    // Number lexical values contain only ASCII under f64::to_string.  The
    // helper still rejects unexpected control characters so this remains a
    // checked attribute boundary if the lexical producer changes.
    for byte in value.bytes() {
        if !(byte.is_ascii_graphic() || byte == b' ') || byte == b'"' || byte == b'&' {
            return Err(Error::InvalidFormat(
                "invalid character in generated XML attribute".to_string(),
            ));
        }
    }
    output.write_bytes(value.as_bytes())
}

fn write_text(output: &mut RowWriter<'_>, value: &str) -> litchi_core::Result<()> {
    // Scan one scalar at a time to retain cancellation polling while grouping
    // already-safe UTF-8 bytes into borrowed spans. The span cap bounds the
    // time before the next policy check and avoids a second text-sized buffer.
    // If cancellation arrives while a span is pending, that prefix is neither
    // charged nor serialized; Resource::Work measures encoded XML bytes, and
    // the common producer boundary discards the failed row.
    let mut span_start = 0usize;
    for (offset, character) in value.char_indices() {
        if let Err(error) = output.context.check() {
            output.fail_execution(&error);
            return Err(Error::Other(error.to_string()));
        }
        let character_end = offset + character.len_utf8();
        let space = character == ' '
            && (!litchi_odf_common::text::literal_space(value, offset)
                || value.as_bytes().get(offset + 1) == Some(&b' ')
                || (offset > 0 && value.as_bytes()[offset - 1] == b' '));
        if is_plain_text_character(character) && !space {
            let span_len = offset - span_start;
            if span_len != 0 && span_len + character.len_utf8() > MAX_PLAIN_TEXT_SPAN_BYTES {
                write_plain_span_or_scalars(output, &value[span_start..offset])?;
                span_start = offset;
            }
            if character_end - span_start == MAX_PLAIN_TEXT_SPAN_BYTES {
                write_plain_span_or_scalars(output, &value[span_start..character_end])?;
                span_start = character_end;
            }
            continue;
        }
        if span_start < offset {
            write_plain_span_or_scalars(output, &value[span_start..offset])?;
        }
        match character {
            '&' => output.write_ascii("&amp;")?,
            '<' => output.write_ascii("&lt;")?,
            '>' => output.write_ascii("&gt;")?,
            '"' => output.write_ascii("&quot;")?,
            '\'' => output.write_ascii("&apos;")?,
            '\r' => output.write_ascii("&#13;")?,
            ' ' => output.write_ascii("<text:s/>")?,
            '\n' => output.write_ascii("<text:line-break/>")?,
            '\t' => output.write_ascii("<text:tab/>")?,
            character => {
                let mut encoded = [0u8; 4];
                let encoded = character.encode_utf8(&mut encoded);
                output.write_bytes(encoded.as_bytes())?;
            },
        }
        span_start = character_end;
    }
    if span_start < value.len() {
        write_plain_span_or_scalars(output, &value[span_start..])?;
    }
    Ok(())
}

fn write_plain_span_or_scalars(output: &mut RowWriter<'_>, bytes: &str) -> litchi_core::Result<()> {
    match output.write_plain_span(bytes.as_bytes())? {
        PlainSpanResult::Written => Ok(()),
        PlainSpanResult::Fallback => write_plain_scalars(output, bytes),
    }
}

fn write_plain_scalars(output: &mut RowWriter<'_>, value: &str) -> litchi_core::Result<()> {
    for character in value.chars() {
        let mut encoded = [0u8; 4];
        let encoded = character.encode_utf8(&mut encoded);
        output.write_bytes(encoded.as_bytes())?;
    }
    Ok(())
}

const fn is_plain_text_character(character: char) -> bool {
    !matches!(character, '&' | '<' | '>' | '"' | '\'' | '\r' | '\n' | '\t')
}

fn requires_xml_space_preserve(value: &str) -> bool {
    value
        .bytes()
        .any(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r'))
}

fn validate_xml10_core(value: &str) -> litchi_core::Result<()> {
    if value.chars().all(is_xml10_character) {
        Ok(())
    } else {
        Err(Error::InvalidFormat(
            "text contains an XML 1.0-incompatible character".to_string(),
        ))
    }
}

const fn is_xml10_character(character: char) -> bool {
    matches!(
        character as u32,
        0x09 | 0x0A | 0x0D | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF
    )
}

#[cfg(test)]
mod tests;
