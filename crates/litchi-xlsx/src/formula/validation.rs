//! Formula and defined-name references Excel rejects.

use litchi_core::{
    CheckCapabilityId, CheckStatus, CompatibilityImpact, IssueLocation, IssueSeverity,
    RepairAvailability, ValidateReport, ValidationCheck, ValidationIssue, ValidationLimitKind,
    ValidationLimits, ValidationReportError,
};
use litchi_opc::{OpcPackage, constants::content_type as ct};
use litchi_sheet::formula::{BinaryOp, Expr, SheetScope, Target, text};

use crate::raw::{formula, reference_scan};

/// Check formula and defined-name references for invalid sheet qualifiers.
/// Reports each affected package part once, without exposing formula contents.
///
/// # Errors
///
/// Returns an error if the findings exceed the validation report limits.
pub fn validate_references(
    package: &OpcPackage,
    limits: ValidationLimits,
) -> Result<ValidateReport, ValidationReportError> {
    let check = CheckCapabilityId::try_new("xlsx.formula.references", limits)?;
    let mut status = CheckStatus::Complete;
    let mut issues = Vec::new();
    for meta in package.iter_parts() {
        let workbook = match meta.content_type() {
            ct::SML_SHEET_MAIN
            | ct::SML_SHEET_MACRO_MAIN
            | ct::SML_TEMPLATE_MAIN
            | ct::SML_TEMPLATE_MACRO_MAIN => true,
            // Excel preserves chart series ranges such as #REF!$A$1:$A$3.
            ct::SML_WORKSHEET | ct::SML_TABLE => false,
            _ => continue,
        };
        let Ok(part) = package.get_part(meta.partname()) else {
            status = CheckStatus::blocked("Could not read a part containing formulas.", limits)?;
            continue;
        };
        // Numeric XML character references also contain '#'.
        if !workbook && !part.blob().contains(&b'#') {
            continue;
        }
        let mut finding = None;
        if reference_scan::visit_formulas(part.blob(), &mut |text| {
            if finding.is_none() {
                if formula::has_invalid_deleted_reference(text) {
                    finding = Some((
                        "xlsx.formula.deleted_reference",
                        "A formula or defined name joins #REF! directly to another reference. Use #REF! alone for a deleted sheet.",
                    ));
                } else if workbook && unqualified(text) {
                    finding = Some((
                        "xlsx.name.unqualified_reference",
                        "A defined name contains an unqualified cell reference. Specify the sheet before the address.",
                    ));
                }
            }
        })
        .is_err()
        {
            status = CheckStatus::blocked("Could not scan the formula XML.", limits)?;
        }
        if let Some((code, message)) = finding {
            if issues.len() == limits.max_issues() {
                return Err(ValidationReportError::Limit {
                    kind: ValidationLimitKind::Issues,
                    observed: issues.len() + 1,
                    limit: limits.max_issues(),
                });
            }
            let location = IssueLocation::try_new(
                Some(meta.partname().as_str()),
                None,
                None,
                None,
                None,
                limits,
            )?;
            issues.push(ValidationIssue::try_new(
                check.clone(),
                code,
                IssueSeverity::Error,
                message,
                [location],
                [],
                None,
                CompatibilityImpact::Interoperability,
                RepairAvailability::Unavailable,
                limits,
            )?);
        }
    }
    ValidateReport::try_new([ValidationCheck::new(check, status)], issues, limits)
}

// A name can use Excel's explicit current-sheet prefix (!A1). Do not
// diagnose other formula syntax the expression parser does not recognize.
fn unqualified(text: &str) -> bool {
    text.len() <= super::MAX_FORMULA_CHARACTERS * 4
        && text::parse(text).is_ok_and(|expr| has_unqualified_reference(&expr))
}

/// Whether a defined name uses a cell or area without a sheet qualifier.
/// A name has no implicit worksheet, even when it has local scope.
#[must_use]
pub fn has_unqualified_reference(expr: &Expr) -> bool {
    let local = |node: &Expr| matches!(node, Expr::Reference(r) if r.scope == SheetScope::Local && r.target != Target::Error);
    let mut bare = 0usize;
    let mut inherited = 0usize;
    expr.walk(&mut |node| match node {
        // Spaces around ':' turn an area into a range operator in the
        // parser. Excel still applies the first cell's sheet to both ends.
        Expr::Binary(BinaryOp::Range, first, last)
            if matches!(&**first, Expr::Reference(r) if r.scope != SheetScope::Local)
                && local(last) =>
        {
            inherited += 1
        },
        _ if local(node) => bare += 1,
        _ => {},
    });
    bare > inherited
}

#[test]
fn chart_ranges_with_a_deleted_sheet_are_valid() {
    use litchi_opc::{PackURI, part::BlobPart};
    let mut package = OpcPackage::new();
    let chart = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>#REF!$A$1:$A$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>
    </c:chartSpace>"#;
    package.add_part(Box::new(BlobPart::new(
        PackURI::new("/xl/charts/chart1.xml").unwrap(),
        ct::DML_CHART.into(),
        chart.to_vec(),
    )));
    let report = validate_references(&package, ValidationLimits::default()).unwrap();
    assert!(report.is_complete());
    assert!(!report.has_errors(), "{:?}", report.issues());
}
