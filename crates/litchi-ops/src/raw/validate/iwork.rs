//! Run the same native readers on the retained package, including lazy parts.
use super::{Error, Validation};
use crate::format::iwork::Owner;
#[cfg(any(feature = "pages", feature = "keynote"))]
use crate::format::iwork::{LeafError, leaf_error};
use crate::{Code, Result};
use litchi_core::FileFormat;
use litchi_core::{
    CheckCapabilityId, CheckStatus, CompatibilityImpact, IssueLocation, IssueSeverity,
    RepairAvailability, ValidateReport, ValidationCheck, ValidationIssue, ValidationLimits,
};

impl Validation {
    /// Recover the failing member of a recognizable iWork package when
    /// the normal opener could not build a complete archive catalog.
    ///
    /// # Errors
    /// Unrecognized inputs and non-structural failures keep their original errors.
    pub fn from_iwork_path_error(path: &std::path::Path, error: crate::Error) -> Result<Self> {
        if error.format().is_none()
            && matches!(error.code(), Code::UnsupportedFormat | Code::CorruptFile)
            && let Some((application, member)) = litchi_iwa_detect::damaged_package(path)
        {
            let format = crate::format::iwork::iwork_format(application);
            return Ok(Self {
                format,
                report: at(
                    Some("The iWork package contains a damaged archive."),
                    &member,
                    "/",
                )?,
            });
        }
        Self::from_iwork_open_error(error)
    }

    /// Turn a recognized iWork package rejected during open into a structural finding.
    /// Other failures retain their normal command error and exit status.
    ///
    /// # Errors
    /// Returns the original error for other formats and non-structural
    /// failures, or a report error if the finding exceeds its bounds.
    pub fn from_iwork_open_error(error: crate::Error) -> Result<Self> {
        let Some(format @ (FileFormat::Pages | FileFormat::Numbers | FileFormat::Keynote)) =
            error.format()
        else {
            return Err(error);
        };
        if error.code() != Code::CorruptFile {
            return Err(error);
        }
        Ok(Self {
            format,
            report: report(Some(
                "The iWork package failed structural or object reference checks.",
            ))?,
        })
    }
}

fn report(message: Option<&'static str>) -> Result<ValidateReport> {
    at(message, "Index/Document.iwa", "/")
}

fn at(message: Option<&'static str>, member: &str, path: &str) -> Result<ValidateReport> {
    let limits = ValidationLimits::default();
    let check = CheckCapabilityId::try_new("iwork.package", limits).map_err(Error::Report)?;
    let issue = message
        .map(|message| {
            let part = (!member.is_empty()
                && member.len() <= limits.max_location_text_bytes()
                && !member.chars().any(char::is_control))
            .then_some(member);
            let location = IssueLocation::try_new(part, Some(path), None, None, None, limits)?;
            ValidationIssue::try_new(
                check.clone(),
                "iwork.package.invalid",
                IssueSeverity::Error,
                message,
                [location],
                [],
                None,
                CompatibilityImpact::Interoperability,
                RepairAvailability::Unavailable,
                limits,
            )
        })
        .transpose()
        .map_err(Error::Report)?;
    Ok(ValidateReport::try_new(
        [ValidationCheck::new(check, CheckStatus::Complete)],
        issue,
        limits,
    )
    .map_err(Error::Report)?)
}

#[cfg(feature = "pages")]
fn pages_tables(package: &litchi_pages::Package) -> Result<()> {
    let map = |error| leaf_error(LeafError::PagesTableCells(error), FileFormat::Pages);
    let tables = package.body_table_reader().map_err(map)?;
    let mut index = 0;
    while let Some(table) = tables.table(index) {
        table.cells().map_err(map)?;
        index += 1;
    }
    Ok(())
}

pub(super) fn validate(owner: &Owner) -> Result<ValidateReport> {
    let format = owner.format();
    let data = match owner {
        #[cfg(feature = "pages")]
        Owner::Pages(package) => {
            if let Err(error) = package.validate() {
                return Validation::from_iwork_open_error(error.into()).map(|v| v.report);
            }
            if let Err(error) = pages_tables(package) {
                return match error.code() {
                    Code::CorruptFile | Code::InvalidValue => report(Some(
                        "The Pages table grid or its cell references are invalid.",
                    )),
                    _ => Err(error),
                };
            }
            package.validate_package_references()
        },
        #[cfg(feature = "keynote")]
        Owner::Keynote(package) => {
            // Resolving the show decodes its slide references and tables.
            if let Err(error) = package.validate() {
                return Validation::from_iwork_open_error(leaf_error(
                    LeafError::Keynote(error),
                    format,
                ))
                .map(|v| v.report);
            }
            package.validate_package_references()
        },
        // Numbers validates the full workbook at open under the caller's limits.
        #[cfg(feature = "numbers")]
        Owner::Numbers(package) => package.validate_package_references(),
    };
    match data {
        Ok(()) => report(None),
        Err(litchi_core::Error::ComponentNotFound(_)) => {
            report(Some("A declared iWork data file is missing."))
        },
        Err(litchi_core::Error::InvalidFormat(_)) => report(Some(
            "The iWork package has an invalid author or media reference.",
        )),
        Err(error) => Err(crate::Error::from(error).with_format(format)),
    }
}
