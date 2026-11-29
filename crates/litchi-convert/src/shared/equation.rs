//! Equation translation between MTEF (OLE equation objects in DOC, XLS and
//! PPT) and OMML (Office Math in DOCX, XLSX and PPTX), through
//! `litchi-equation`.
//!
//! Both directions go through the equation model of `litchi-equation`; a
//! translation that loses a construct is recorded as degraded, one that
//! fails as dropped.

use litchi_equation::{MtefTarget, OmmlHost};

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};

/// Translates an MTEF equation into an OMML `m:oMath` element for `host`.
///
/// `Ok(None)` when the equation could not be translated; the loss is then
/// recorded.
///
/// # Errors
///
/// [`Error::LossRefused`](crate::Error::LossRefused) under
/// [`OnLoss::Fail`](crate::OnLoss::Fail).
pub(crate) fn mtef_to_omml(
    mtef: &[u8],
    host: OmmlHost,
    location: Location,
    recorder: &mut Recorder<'_>,
) -> Result<Option<String>> {
    let limits = recorder.options().equation_limits;
    let translated = litchi_equation::mtef_to_latex(mtef, &limits)
        .and_then(|latex| litchi_equation::latex_to_omml(&latex, host, &limits));
    match translated {
        Ok(omml) => {
            if omml.losses().is_empty() {
                recorder.converted(Category::Equations, 1);
            } else {
                recorder.degraded(Category::Equations, location, Reason::Approximated)?;
            }
            Ok(Some(omml.into_xml()))
        },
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

/// Translates an OMML `m:oMath` element into the `Equation Native` stream of
/// an OLE equation object.
///
/// `Ok(None)` when the equation could not be translated; the loss is then
/// recorded.
///
/// # Errors
///
/// [`Error::LossRefused`](crate::Error::LossRefused) under
/// [`OnLoss::Fail`](crate::OnLoss::Fail).
pub(crate) fn omml_to_mtef(
    omml: &str,
    target: &MtefTarget,
    location: Location,
    recorder: &mut Recorder<'_>,
) -> Result<Option<Vec<u8>>> {
    let limits = recorder.options().equation_limits;
    match litchi_equation::omml_to_equation_native(omml, target, &limits) {
        Ok(native) => {
            if native.losses().is_empty() {
                recorder.converted(Category::Equations, 1);
            } else {
                recorder.degraded(Category::Equations, location, Reason::Approximated)?;
            }
            Ok(Some(native.into_bytes()))
        },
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::options::Options;

    const OMML: &str = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#;

    #[test]
    fn omml_round_trips_through_mtef() {
        let options = Options::new();
        let mut recorder = Recorder::new(&options);
        let mtef = omml_to_mtef(
            OMML,
            &MtefTarget::MathType,
            Location::Document,
            &mut recorder,
        )
        .unwrap()
        .unwrap();
        let omml = mtef_to_omml(&mtef, OmmlHost::Bare, Location::Document, &mut recorder)
            .unwrap()
            .unwrap();
        assert!(omml.contains("x"), "{omml}");
        let report = recorder.finish(()).report;
        assert_eq!(report.converted(Category::Equations), 2, "{report:?}");
    }

    #[test]
    fn untranslatable_equation_is_dropped() {
        let options = Options::new();
        let mut recorder = Recorder::new(&options);
        let omml = mtef_to_omml(
            b"not mtef",
            OmmlHost::Bare,
            Location::Document,
            &mut recorder,
        )
        .unwrap();
        assert_eq!(omml, None);
        assert_eq!(recorder.finish(()).report.findings().len(), 1);
    }
}
