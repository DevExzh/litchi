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
