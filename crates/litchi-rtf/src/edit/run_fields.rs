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
