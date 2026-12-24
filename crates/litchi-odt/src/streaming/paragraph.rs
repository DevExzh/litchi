//! Bounded XML emission for one paragraph.

#[cfg(test)]
use std::io;
use std::io::Write;

use litchi_core::{Error, ExecutionContext, ExecutionError, Resource};

use super::{LocalLimit, MAX_PLAIN_TEXT_SPAN_BYTES, MAX_SPACE_COUNT, ProducerFailure};

pub(super) struct ParagraphWriter<'a> {
    output: &'a mut dyn Write,
    context: &'a ExecutionContext,
    maximum: usize,
    content_before: usize,
    content_maximum: usize,
    pub(super) bytes: usize,
    pub(super) failure: Option<ProducerFailure>,
}

impl<'a> ParagraphWriter<'a> {
    pub(super) fn new(
        output: &'a mut dyn Write,
        context: &'a ExecutionContext,
        maximum: usize,
        content_before: usize,
        content_maximum: usize,
    ) -> Self {
        Self {
            output,
            context,
            maximum,
            content_before,
            content_maximum,
            bytes: 0,
            failure: None,
        }
    }

    fn fail(&mut self, failure: ProducerFailure) {
        ProducerFailure::record(&mut self.failure, failure);
    }

    fn check(&mut self) -> litchi_core::Result<()> {
        if let Err(error) = self.context.check() {
            self.fail(ProducerFailure::Execution(error.clone()));
            return Err(Error::Other(error.to_string()));
        }
        Ok(())
    }

    fn write_bytes(&mut self, bytes: &[u8]) -> litchi_core::Result<()> {
        self.check()?;
        let next = self.bytes.checked_add(bytes.len()).ok_or_else(|| {
            Error::InvalidFormat("paragraph XML byte counter overflow".to_string())
        })?;
        let content_next = self
            .content_before
            .checked_add(next)
            .ok_or_else(|| Error::InvalidFormat("content XML byte counter overflow".to_string()))?;
        if content_next > self.content_maximum {
            self.fail(ProducerFailure::Limit(LocalLimit::new(
                "content XML bytes",
                content_next,
                self.content_maximum,
            )));
            return Err(Error::InvalidFormat(
                "content XML exceeds max_content_xml_bytes".to_string(),
            ));
        }
        if next > self.maximum {
            self.fail(ProducerFailure::Limit(LocalLimit::new(
                "paragraph XML bytes",
                next,
                self.maximum,
            )));
            return Err(Error::InvalidFormat(
                "paragraph XML exceeds max_paragraph_xml_bytes".to_string(),
            ));
        }
        let amount = u64::try_from(bytes.len())
            .map_err(|_| Error::InvalidFormat("paragraph XML length exceeds u64".to_string()))?;
        if let Err(error) = self.context.consume(Resource::Work, amount) {
            self.fail(ProducerFailure::Execution(error.clone()));
            return Err(Error::Other(error.to_string()));
        }
        self.output.write_all(bytes)?;
        self.bytes = next;
        Ok(())
    }

    /// Attempts the borrowed-span path for one already-safe UTF-8 span.
    ///
    /// `Fallback` deliberately leaves all failure state untouched. The caller
    /// then uses the scalar path so a paragraph/content limit or aggregate
    /// `Resource::Work` refusal reports the same first failing scalar write
    /// and cumulative usage as the original encoder. Cancellation is returned
    /// directly because it is an execution-policy failure rather than a
    /// batching boundary. `write_all` still copies into the common generated
    /// XML staging window; this is a borrowed-span path, not a no-copy promise.
    fn write_plain_span(&mut self, bytes: &[u8]) -> litchi_core::Result<PlainSpanResult> {
        self.check()?;
        let Some(next) = self.bytes.checked_add(bytes.len()) else {
            return Ok(PlainSpanResult::Fallback);
        };
        let Some(content_next) = self.content_before.checked_add(next) else {
            return Ok(PlainSpanResult::Fallback);
        };
        if content_next > self.content_maximum || next > self.maximum {
            return Ok(PlainSpanResult::Fallback);
        }
        let Ok(amount) = u64::try_from(bytes.len()) else {
            return Ok(PlainSpanResult::Fallback);
        };
        if let Err(error) = self.context.consume(Resource::Work, amount) {
            if matches!(&error, ExecutionError::ResourceLimit(_)) {
                return Ok(PlainSpanResult::Fallback);
            }
            self.fail(ProducerFailure::Execution(error.clone()));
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

pub(super) fn emit_paragraph(
    output: &mut ParagraphWriter<'_>,
    value: &str,
) -> litchi_core::Result<()> {
    if value.is_empty() {
        return output.write_bytes(b"<text:p/>");
    }
    output.write_bytes(b"<text:p>")?;
    let mut chars = value.char_indices().peekable();
    loop {
        output.check()?;
        let Some((start, character)) = chars.next() else {
            break;
        };
        match character {
            ' ' => {
                let mut count = 1usize;
                let mut end = start + 1;
                while let Some(&(next, ' ')) = chars.peek() {
                    output.check()?;
                    chars.next();
                    count = count.saturating_add(1);
                    end = next + 1;
                }
                let at_start = start == 0;
                let at_end = end == value.len();
                let adjacent_control = value[..start]
                    .chars()
                    .next_back()
                    .is_some_and(|ch| matches!(ch, '\t' | '\n'))
                    || value[end..]
                        .chars()
                        .next()
                        .is_some_and(|ch| matches!(ch, '\t' | '\n'));
                if count > 1 || at_start || at_end || adjacent_control {
                    write_space_controls(output, count)?;
                } else {
                    output.write_bytes(b" ")?;
                }
            },
            '\t' => output.write_bytes(b"<text:tab/>")?,
            '\n' => output.write_bytes(b"<text:line-break/>")?,
            '&' => output.write_bytes(b"&amp;")?,
            '<' => output.write_bytes(b"&lt;")?,
            '>' => output.write_bytes(b"&gt;")?,
            '"' => output.write_bytes(b"&quot;")?,
            '\'' => output.write_bytes(b"&apos;")?,
            character => {
                if !is_plain_text_character(character) {
                    let mut encoded = [0_u8; 4];
                    output.write_bytes(character.encode_utf8(&mut encoded).as_bytes())?;
                    continue;
                }
                let mut end = start + character.len_utf8();
                while let Some(&(next, next_character)) = chars.peek() {
                    if !is_plain_text_character(next_character) {
                        break;
                    }
                    let next_length = next_character.len_utf8();
                    let span_length = next - start;
                    if span_length > MAX_PLAIN_TEXT_SPAN_BYTES.saturating_sub(next_length) {
                        break;
                    }
                    output.check()?;
                    chars.next();
                    end = next + next_length;
                    if end - start == MAX_PLAIN_TEXT_SPAN_BYTES {
                        break;
                    }
                }
                write_plain_span_or_scalars(output, &value[start..end])?;
            },
        }
    }
    output.write_bytes(b"</text:p>")
}

fn write_plain_span_or_scalars(
    output: &mut ParagraphWriter<'_>,
    bytes: &str,
) -> litchi_core::Result<()> {
    match output.write_plain_span(bytes.as_bytes())? {
        PlainSpanResult::Written => Ok(()),
        PlainSpanResult::Fallback => write_plain_scalars(output, bytes),
    }
}

fn write_plain_scalars(output: &mut ParagraphWriter<'_>, value: &str) -> litchi_core::Result<()> {
    for character in value.chars() {
        let mut encoded = [0_u8; 4];
        output.write_bytes(character.encode_utf8(&mut encoded).as_bytes())?;
    }
    Ok(())
}

const fn is_plain_text_character(character: char) -> bool {
    !matches!(
        character,
        ' ' | '\t' | '\n' | '\r' | '&' | '<' | '>' | '"' | '\''
    )
}

fn write_space_controls(
    output: &mut ParagraphWriter<'_>,
    mut count: usize,
) -> litchi_core::Result<()> {
    while count != 0 {
        let chunk = count.min(MAX_SPACE_COUNT);
        let mut lexical = [0_u8; 20];
        let lexical = write_usize(&mut lexical, chunk);
        output.write_bytes(b"<text:s text:c=\"")?;
        output.write_bytes(lexical)?;
        output.write_bytes(b"\"/>")?;
        count -= chunk;
    }
    Ok(())
}

fn write_usize(buffer: &mut [u8; 20], mut value: usize) -> &[u8] {
    // Callers split runs at MAX_SPACE_COUNT, so this fixed buffer always has
    // room for the decimal spelling. Keeping the helper allocation-free also
    // keeps the retained paragraph window independent of space-run length.
    let mut cursor = buffer.len();
    if value == 0 {
        cursor -= 1;
        buffer[cursor] = b'0';
    } else {
        while value != 0 {
            cursor -= 1;
            buffer[cursor] = b'0' + (value % 10) as u8;
            value /= 10;
        }
    }
    &buffer[cursor..]
}

pub(super) enum PlainTextFailure {
    Invalid(Error),
    Execution(ExecutionError),
}

pub(super) fn validate_plain_text(
    value: &str,
    context: &ExecutionContext,
) -> Result<(), PlainTextFailure> {
    for character in value.chars() {
        if let Err(error) = context.check() {
            return Err(PlainTextFailure::Execution(error));
        }
        if character == '\r' {
            return Err(PlainTextFailure::Invalid(Error::InvalidFormat(
                "ODT plaintext stream refuses carriage return; choose an explicit line-ending policy".to_string(),
            )));
        }
        if !is_xml10_character(character) {
            return Err(PlainTextFailure::Invalid(Error::InvalidFormat(
                "ODT paragraph contains an XML 1.0-incompatible character".to_string(),
            )));
        }
    }
    Ok(())
}

const fn is_xml10_character(character: char) -> bool {
    matches!(character as u32, 0x09 | 0x0A | 0x0D | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

#[cfg(test)]
mod tests;
