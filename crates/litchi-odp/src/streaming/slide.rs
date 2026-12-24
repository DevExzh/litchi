//! Bounded XML emission for one slide.

use std::io::Write;

use litchi_core::{Error, ExecutionContext, ExecutionError, Resource};

use super::{LocalLimit, MAX_PLAIN_TEXT_SPAN_BYTES, ProducerFailure};

pub(super) struct SlideWriter<'a> {
    output: &'a mut dyn Write,
    context: &'a ExecutionContext,
    maximum: usize,
    content_before: usize,
    content_maximum: usize,
    pub(super) bytes: usize,
    pub(super) failure: Option<ProducerFailure>,
}

impl<'a> SlideWriter<'a> {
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
            self.fail(ProducerFailure::Limit(LocalLimit::new(
                "slide XML bytes",
                usize::MAX,
                self.maximum,
            )));
            Error::InvalidFormat("slide XML byte counter overflow".to_string())
        })?;
        let content_next = self.content_before.checked_add(next).ok_or_else(|| {
            self.fail(ProducerFailure::Limit(LocalLimit::new(
                "content XML bytes",
                usize::MAX,
                self.content_maximum,
            )));
            Error::InvalidFormat("content XML byte counter overflow".to_string())
        })?;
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
                "slide XML bytes",
                next,
                self.maximum,
            )));
            return Err(Error::InvalidFormat(
                "slide XML exceeds max_slide_xml_bytes".to_string(),
            ));
        }
        let amount = u64::try_from(bytes.len())
            .map_err(|_| Error::InvalidFormat("slide XML length exceeds u64".to_string()))?;
        if let Err(error) = self.context.consume(Resource::Work, amount) {
            self.fail(ProducerFailure::Execution(error.clone()));
            return Err(Error::Other(error.to_string()));
        }
        self.output.write_all(bytes)?;
        self.bytes = next;
        Ok(())
    }

    /// Attempt one borrowed ordinary-text span. A resource-limit Work refusal
    /// falls back to scalar writes so the first failing scalar and accepted
    /// prefix remain observable; cancellation and sink errors remain failures.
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

pub(super) fn emit_slide(
    output: &mut SlideWriter<'_>,
    index: usize,
    title: Option<&str>,
    body: &str,
) -> litchi_core::Result<()> {
    output.write_bytes(b"<draw:page draw:name=\"page")?;
    let mut ordinal = [0_u8; 20];
    output.write_bytes(write_usize(
        &mut ordinal,
        index
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("slide page name index overflow".to_string()))?,
    ))?;
    output.write_bytes(b"\" draw:style-name=\"dp1\" draw:master-page-name=\"Default\">")?;

    if let Some(title) = title {
        output.write_bytes(
            br#"<draw:frame draw:style-name="gr1" draw:text-style-name="P1" draw:layer="layout" presentation:class="title" svg:width="25.199cm" svg:height="3.506cm" svg:x="1.4cm" svg:y="0.962cm"><draw:text-box>"#,
        )?;
        emit_text_paragraphs(output, title, "P1")?;
        output.write_bytes(b"</draw:text-box></draw:frame>")?;
    }

    if !body.is_empty() {
        let y = if title.is_some() { "5.0cm" } else { "2.0cm" };
        output.write_bytes(
            br#"<draw:frame draw:style-name="gr2" draw:text-style-name="P2" draw:layer="layout" presentation:class="object" svg:width="25.199cm" svg:height="10cm" svg:x="1.4cm" svg:y=""#,
        )?;
        output.write_bytes(y.as_bytes())?;
        output.write_bytes(b"\"><draw:text-box>")?;
        emit_text_paragraphs(output, body, "P2")?;
        output.write_bytes(b"</draw:text-box></draw:frame>")?;
    }

    output.write_bytes(b"</draw:page>")
}

fn emit_text_paragraphs(
    output: &mut SlideWriter<'_>,
    value: &str,
    style: &str,
) -> litchi_core::Result<()> {
    for paragraph in value.split('\n') {
        output.write_bytes(b"<text:p text:style-name=\"")?;
        output.write_bytes(style.as_bytes())?;
        output.write_bytes(b"\">")?;
        emit_text_content(output, paragraph)?;
        output.write_bytes(b"</text:p>")?;
    }
    Ok(())
}

// Match the builder's whitespace encoding while writing bounded spans.
fn emit_text_content(output: &mut SlideWriter<'_>, value: &str) -> litchi_core::Result<()> {
    let mut chars = value.char_indices().peekable();
    while let Some((start, character)) = chars.next() {
        match character {
            ' ' => {
                let mut count = 1usize;
                while let Some(&(_, ' ')) = chars.peek() {
                    chars.next();
                    count = count.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("space-run counter overflow".to_string())
                    })?;
                    output.check()?;
                }
                if count == 1 && crate::authoring::builder::literal_space(value, start) {
                    output.write_bytes(b" ")?;
                } else if count == 1 {
                    output.write_bytes(b"<text:s/>")?;
                } else {
                    output.write_bytes(b"<text:s text:c=\"")?;
                    let mut lexical = [0_u8; 20];
                    output.write_bytes(write_usize(&mut lexical, count))?;
                    output.write_bytes(b"\"/>")?;
                }
            },
            '\t' => {
                output.write_bytes(b"<text:tab/>")?;
            },
            '\r' => {
                output.write_bytes(b"<text:line-break/>")?;
            },
            '&' => {
                output.write_bytes(b"&amp;")?;
            },
            '<' => {
                output.write_bytes(b"&lt;")?;
            },
            '>' => {
                output.write_bytes(b"&gt;")?;
            },
            '"' => {
                output.write_bytes(b"&quot;")?;
            },
            '\'' => {
                output.write_bytes(b"&apos;")?;
            },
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
    Ok(())
}

fn write_plain_span_or_scalars(
    output: &mut SlideWriter<'_>,
    bytes: &str,
) -> litchi_core::Result<()> {
    match output.write_plain_span(bytes.as_bytes())? {
        PlainSpanResult::Written => Ok(()),
        PlainSpanResult::Fallback => write_plain_scalars(output, bytes),
    }
}

fn write_plain_scalars(output: &mut SlideWriter<'_>, value: &str) -> litchi_core::Result<()> {
    for character in value.chars() {
        let mut encoded = [0_u8; 4];
        output.write_bytes(character.encode_utf8(&mut encoded).as_bytes())?;
    }
    Ok(())
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum PlainSpanResult {
    Written,
    Fallback,
}

const fn is_plain_text_character(character: char) -> bool {
    !matches!(
        character,
        ' ' | '\t' | '\n' | '\r' | '&' | '<' | '>' | '"' | '\''
    )
}

fn write_usize(buffer: &mut [u8; 20], mut value: usize) -> &[u8] {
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

pub(super) fn validate_plain_text(
    value: &str,
    context: &ExecutionContext,
) -> Result<(), PlainTextFailure> {
    for character in value.chars() {
        if let Err(error) = context.check() {
            return Err(PlainTextFailure::Execution(error));
        }
        if !is_xml10_character(character) {
            return Err(PlainTextFailure::Invalid(Error::InvalidFormat(
                "ODP plain slide contains an XML 1.0-incompatible character".to_string(),
            )));
        }
    }
    Ok(())
}

const fn is_xml10_character(character: char) -> bool {
    matches!(
        character as u32,
        0x09 | 0x0A | 0x0D | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF
    )
}

pub(super) enum PlainTextFailure {
    Invalid(Error),
    Execution(ExecutionError),
}
