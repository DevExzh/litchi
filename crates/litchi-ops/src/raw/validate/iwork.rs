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
        #[cfg(feature = "numbers")]
        if error.format() == Some(FileFormat::Numbers)
            && error.code() == Code::CorruptFile
            && let Some(source) = litchi_iwa_detect::packaged_source(path)
            && let Some(member) = litchi_numbers::Package::missing_member(source)
        {
            return Ok(Self {
                format: FileFormat::Numbers,
                report: at(Some(MISSING), &member, "/")?,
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

const MISSING: &str = "A declared iWork package member is missing.";

fn report(message: Option<&'static str>) -> Result<ValidateReport> {
    at(message, "Index/Document.iwa", "/")
}

fn at(message: Option<&'static str>, member: &str, path: &str) -> Result<ValidateReport> {
    at_object(message, member, path, None)
}

fn at_object(
    message: Option<&'static str>,
    member: &str,
    path: &str,
    object: Option<u64>,
) -> Result<ValidateReport> {
    let limits = ValidationLimits::default();
    let check = CheckCapabilityId::try_new("iwork.package", limits).map_err(Error::Report)?;
    let issue = message
        .map(|message| {
            let part = (!member.is_empty()
                && member.len() <= limits.max_location_text_bytes()
                && !member.chars().any(char::is_control))
            .then_some(member);
            let location = IssueLocation::try_new(part, Some(path), None, None, object, limits)?;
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
fn pages_tables(package: &litchi_pages::Package) -> Result<Option<String>> {
    let map = |error| leaf_error(LeafError::PagesTableCells(error), FileFormat::Pages);
    let tables = package.body_table_reader().map_err(map)?;
    let mut index = 0;
    while let Some(table) = tables.table(index) {
        if let Err(error) = table.cells().map_err(map) {
            return match error.code() {
                Code::CorruptFile | Code::InvalidValue => {
                    Ok(Some(format!("/body/tbl[{}]", index + 1)))
                },
                _ => Err(error),
            };
        }
        index += 1;
    }
    Ok(None)
}

pub(super) fn validate(owner: &Owner) -> Result<ValidateReport> {
    let format = owner.format();
    let mut object = None;
    let (data, problem) = match owner {
        #[cfg(feature = "pages")]
        Owner::Pages(package) => {
            let problem = match package
                .validate()
                .map_err(crate::Error::from)
                .and_then(|()| pages_tables(package))
            {
                Ok(path) => path,
                Err(e) if matches!(e.code(), Code::CorruptFile | Code::InvalidValue) => {
                    Some("/body".to_owned())
                },
                Err(e) => return Err(e),
            };
            (package.validate_package_references_at(&mut object), problem)
        },
        #[cfg(feature = "keynote")]
        Owner::Keynote(package) => {
            // Resolving the show decodes its slide references and tables.
            let problem = match package
                .validate()
                .map_err(|e| leaf_error(LeafError::Keynote(e), format))
            {
                Ok(()) => None,
                Err(e) if e.code() == Code::CorruptFile => Some("/".to_owned()),
                Err(e) => return Err(e),
            };
            (package.validate_package_references_at(&mut object), problem)
        },
        #[cfg(feature = "numbers")]
        Owner::Numbers(package) => (
            package.validate_package_references_at(&mut object),
            None::<String>,
        ),
    };
    let path = problem.as_deref().unwrap_or("/");
    match data {
        Ok(()) if problem.is_some() => at(
            Some("The iWork table grid or its object references are invalid."),
            "Index/Document.iwa",
            path,
        ),
        Ok(()) => report(None),
        Err(litchi_core::Error::ComponentNotFound(member)) => at(Some(MISSING), &member, path),
        Err(litchi_core::Error::InvalidFormat(member)) if object.is_some() => at_object(
            Some("An iWork comment has an invalid author or reply reference."),
            &member,
            path,
            object,
        ),
        Err(litchi_core::Error::InvalidFormat(member)) => at(
            Some("The iWork package has an invalid author or media reference."),
            &member,
            path,
        ),
        Err(error) => Err(crate::Error::from(error).with_format(format)),
    }
}
