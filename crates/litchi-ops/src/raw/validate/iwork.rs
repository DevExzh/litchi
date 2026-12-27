//! Run the same native readers on the retained package, including lazy parts.
use super::{Error, Validation};
use crate::format::iwork::Owner;
#[cfg(any(feature = "pages", feature = "keynote"))]
use crate::format::iwork::{LeafError, leaf_error};
use crate::{Code, Result};
use litchi_core::FileFormat;
use litchi_core::{
    CheckCapabilityId, CheckStatus, CompatibilityImpact, IssueSeverity, RepairAvailability,
    ValidateReport, ValidationCheck, ValidationIssue, ValidationLimits,
};

impl Validation {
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
    let limits = ValidationLimits::default();
    let check = CheckCapabilityId::try_new("iwork.package", limits).map_err(Error::Report)?;
    let issue = message
        .map(|message| {
            ValidationIssue::try_new(
                check.clone(),
                "iwork.package.invalid",
                IssueSeverity::Error,
                message,
                [],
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
    // Apple also lists assets with no stored file. Only a declared
    // materialized length commits the package to supplying a member.
    let missing = match owner {
        #[cfg(feature = "pages")]
        Owner::Pages(package) => {
            use litchi_pages::drawable::lifecycle::Error as MediaError;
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
            match package.media_assets() {
                Ok(assets) => assets
                    .iter()
                    .any(|a| a.declared_size().is_some() && !a.is_materialized()),
                Err(MediaError::Limit { .. }) => return Err(resource(format, Code::LimitExceeded)),
                Err(MediaError::Allocation { .. }) => {
                    return Err(resource(format, Code::InternalError));
                },
                Err(_) => return report(Some(INVALID_MEDIA)),
            }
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
            let Ok(assets) = package.media_assets() else {
                return report(Some(INVALID_MEDIA));
            };
            assets
                .iter()
                .any(|a| a.declared_size().is_some() && !a.is_materialized())
        },
        #[cfg(feature = "numbers")]
        Owner::Numbers(package) => {
            // Numbers already validated the full workbook at open under
            // the caller's limits. Only media are loaded separately.
            use litchi_numbers::sheet::drawable::media::Error as MediaError;
            match package.media_assets() {
                Ok(assets) => assets
                    .iter()
                    .any(|a| a.declared_size().is_some() && !a.is_materialized()),
                Err(MediaError::Limit { .. }) => return Err(resource(format, Code::LimitExceeded)),
                Err(MediaError::Allocation { .. }) => {
                    return Err(resource(format, Code::InternalError));
                },
                Err(_) => return report(Some(INVALID_MEDIA)),
            }
        },
    };
    report(missing.then_some("A referenced iWork data file is missing."))
}

const INVALID_MEDIA: &str = "The iWork media inventory is invalid.";

#[cfg(any(feature = "pages", feature = "numbers"))]
fn resource(format: FileFormat, code: Code) -> crate::Error {
    crate::Error::new(
        code,
        "The iWork media inventory exceeded the available resources",
    )
    .with_format(format)
}
