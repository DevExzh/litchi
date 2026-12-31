//! Prepare embedded MathType objects for the main story.

use super::{Category, Location, ParagraphItem, Reason, Recorder, Result, Writer, write_error};

pub(super) fn encode(
    latex: &str,
    location: Location,
    recorder: &mut Recorder<'_>,
) -> Result<Option<(litchi_doc::EquationContent, bool)>> {
    let limits = recorder.options().equation_limits;
    match litchi_doc::EquationContent::from_latex(
        latex,
        &litchi_equation::MtefTarget::MathType,
        12.0,
        &limits,
    ) {
        Ok((content, losses)) => Ok(Some((content, !losses.is_empty()))),
        Err(_) => {
            recorder.dropped(
                Category::Equations,
                location,
                Reason::EquationConversionFailed,
            )?;
            Ok(None)
        },
    }
}

impl Writer<'_, '_, '_> {
    pub(super) fn push_equation(
        &mut self,
        latex: &str,
        location: Location,
        items: &mut Vec<ParagraphItem>,
    ) -> Result<()> {
        if let Some((content, degraded)) = encode(latex, location, self.recorder)? {
            let (field, units) = self.builder.math_type_field(content).map_err(write_error)?;
            self.cp += units;
            items.push(field);
            if degraded {
                self.recorder
                    .degraded(Category::Equations, location, Reason::Approximated)?;
            }
        }
        Ok(())
    }
}
