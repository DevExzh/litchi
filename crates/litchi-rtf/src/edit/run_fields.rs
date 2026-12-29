//! Editing a run next to a field. The scanner skips complete destinations,
//! including the instruction and result, when mapping the editable text.

use super::{Error, OrdinaryRunSource, Package, mapped_run_sources};

pub(super) const CHANGES_TEXT: &str =
    "this edit would change other text or formatting, choose a different run";
pub(super) const CHANGES_PARAGRAPHS: &str =
    "this run edit would change surrounding paragraphs, choose a different run";
pub(super) const UNMAPPED: &str =
    "cannot locate the RTF run boundaries safely, save a new RTF copy in Word and retry";

/// The document has already opened successfully. A failed second decoding
/// or a malformed edit candidate does not mean the source is corrupt.
pub(super) fn uneditable(error: crate::Error) -> Error {
    match error {
        crate::Error::MalformedDocument(_)
        | crate::Error::InvalidStructure(_)
        | crate::Error::InvalidUnicode(_)
        | crate::Error::InvalidControlWord(_)
        | crate::Error::UnexpectedEof
        | crate::Error::LexerError(_)
        | crate::Error::ParserError(_) => Error::unsupported_source(UNMAPPED),
        other => other.into(),
    }
}

pub(super) fn sources(
    source: &Package,
    script_edit: bool,
    boundaries: Option<&mut Vec<usize>>,
) -> Result<Vec<OrdinaryRunSource>, Error> {
    if !script_edit && !source.revisions().is_empty() {
        return Err(tracked());
    }
    mapped_run_sources(source, boundaries)
}

pub(super) const fn tracked() -> Error {
    Error::unsupported_source("resolve tracked changes before editing RTF runs")
}

/// An insertion can shift a revision, but must never become part of it.
/// Check the actual result too, since even a paragraph mark can be revised.
pub(super) fn verify_revisions(source: &Package, next: &Package) -> Result<(), Error> {
    if source.revisions().len() != next.revisions().len()
        || source
            .revisions()
            .iter()
            .zip(next.revisions())
            .any(|(a, b)| {
                a.revision_type != b.revision_type
                    || a.id != b.id
                    || a.author != b.author
                    || a.date != b.date
                    || a.content != b.content
            })
    {
        return Err(tracked());
    }
    Ok(())
}

/// Table membership is inherited by formatting groups. Row definitions
/// alone do not put text in a cell. The reader enters one on \intbl or
/// a nested table level and restores body text on \pard.
#[derive(Clone, Copy, Default)]
pub(super) struct CellScope {
    in_table: bool,
    nested: bool,
}

impl CellScope {
    pub(super) fn skip(&mut self, token: &crate::lexer::Token<'_>) -> bool {
        use crate::lexer::{ControlWord as C, Token};
        match token {
            Token::Control(C::Pard) => *self = Self::default(),
            Token::Control(C::InTable) => self.in_table = true,
            Token::Control(C::TableNestingLevel(level)) => self.nested = level.unwrap_or(1) >= 2,
            _ => {},
        }
        self.in_table || self.nested
    }
}

/// The byte offset of each run within the story, including intervening
/// line breaks, which take a byte but have no run ordinal.
pub(super) fn positions(
    p: crate::text::Paragraph<'_>,
) -> impl Iterator<Item = (usize, crate::text::Run<'_>)> {
    let mut at = p.text_range().start;
    p.inlines().filter_map(move |item| match item {
        crate::text::Inline::Text(run) => {
            let start = at;
            at += run.text().len();
            Some((start, run))
        },
        crate::text::Inline::Break(_) => {
            at += 1;
            None
        },
    })
}

pub(super) fn verify(before: &Package, after: &Package) -> Result<(), Error> {
    // Replacing earlier text can move a field. Its instruction, cached
    // result (including nested fields), status and owner must be unchanged.
    if before.fields().len() != after.fields().len()
        || before.fields().iter().zip(after.fields()).any(|(a, b)| {
            a.instruction != b.instruction
                || a.result != b.result
                || a.status != b.status
                || a.owner != b.owner
                || a.result_events != b.result_events
                || a.shapes != b.shapes
                || a.shape_groups != b.shape_groups
        })
    {
        return Err(Error::unsupported_source(
            "the RTF run overlaps a field destination",
        ));
    }
    Ok(())
}

/// Some producers leave a result group outside its field. The reader
/// exposes that text on the ordinary run axis. Count it for addressing,
/// but never let a run replacement span it.
#[derive(Default)]
pub(super) struct Detached {
    depth: Option<usize>,
    touched: bool,
}

impl Detached {
    pub(super) fn opens(
        &mut self,
        tokens: &[crate::lexer::Token<'_>],
        open: usize,
        depth: usize,
    ) -> bool {
        if matches!(
            tokens.get(open + 1),
            Some(crate::lexer::Token::Control(
                crate::lexer::ControlWord::FieldResult
            ))
        ) {
            self.depth.get_or_insert(depth);
            return true;
        }
        false
    }

    pub(super) fn close(&mut self, depth: usize) {
        if self.depth == Some(depth) {
            self.depth = None;
        }
    }

    pub(super) fn text(&mut self) {
        self.touched |= self.depth.is_some();
    }

    pub(super) fn take(&mut self) -> bool {
        std::mem::take(&mut self.touched)
    }
}

/// A token of adjacent hex escapes carries one Latin-1 scalar per escape.
/// Its decoded UTF-8 length is unrelated to the source boundary.
pub(super) fn fallback_prefix(raw: &[u8], count: usize, decoded: usize) -> Result<usize, Error> {
    let raw_start = raw.len() - raw.trim_ascii_start().len();
    if raw.get(raw_start..).is_some_and(|s| s.starts_with(br"\'")) {
        let mut end = raw_start;
        for _ in 0..count {
            if !raw.get(end..end + 4).is_some_and(|part| {
                part.strip_prefix(br"\'")
                    .is_some_and(|digits| digits.iter().all(u8::is_ascii_hexdigit))
            }) {
                return Err(Error::unsupported_source("ambiguous RTF Unicode fallback"));
            }
            end += 4;
        }
        return Ok(end);
    }
    let leading = raw
        .iter()
        .take_while(|b| matches!(b, b'\r' | b'\n'))
        .count();
    Ok(leading + decoded)
}
