//! Editing a run next to a field. The scanner skips complete destinations,
//! including the instruction and result, when mapping the editable text.

use super::{Error, OrdinaryRunSource, Package, mapped_run_sources};

pub(super) fn sources(
    source: &Package,
    script_edit: bool,
) -> Result<Vec<OrdinaryRunSource>, Error> {
    // Keep the ordinary insertion constraints on unmodeled or positioned
    // content. Paragraph styles and generic fields have no editable text
    // of their own on the body's run axis.
    let isolated = source.tables().is_empty()
        && source.objects().is_empty()
        && source.pictures().is_empty()
        && source.shapes().is_empty()
        && source.revisions().is_empty()
        && source.annotations().is_empty()
        && source.notes().is_empty()
        && source.model().math_zones().is_empty()
        && source.model().form_fields().is_empty();
    mapped_run_sources(source, script_edit || isolated)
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
