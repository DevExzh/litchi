//! Publish a calculated report and its cache as one worksheet edit.
use super::{
    Code, Commit, FileFormat, Path, Props, Result, Xlsb, authored, error, feature_path, xlsb,
};
use crate::format::workbook::objects::pivot::request::{parse, spelled};
use litchi_core::edit::RefusalKind;
use litchi_sheet::pivot::Error as PivotError;
use xlsb::package::PackageError;

fn refusal(e: PackageError, props: &Props<'_>) -> crate::Error {
    let (key, code, message) = match &e {
        PackageError::Refused(r) => (
            r.operation(),
            if r.kind() == RefusalKind::InvalidValue {
                Code::InvalidValue
            } else {
                Code::UnsupportedProperty
            },
            r.reason().to_owned(),
        ),
        PackageError::Pivot(PivotError::PivotField { key, .. }) => {
            (*key, Code::InvalidValue, e.to_string())
        },
        PackageError::Pivot(PivotError::Occupied(_)) => {
            ("position", Code::InvalidValue, e.to_string())
        },
        _ => return authored(e),
    };
    error(code, message).with_property_wire(spelled(key, props).unwrap_or(key))
}

impl Xlsb {
    fn publish_pivot(
        &self,
        commit: xlsb::sheet::settings::Commit,
        maximum: usize,
    ) -> Result<Commit> {
        let staged = super::Staged {
            parts: commit.diagnostics().parts(),
            retained: commit.patch().retained_bytes(),
            package: commit.into_package(),
        };
        self.publish_staged(Ok(staged), 1, maximum)
    }

    pub(super) fn remove_pivot(
        &self,
        sheet: usize,
        index: usize,
        maximum: usize,
    ) -> Result<Commit> {
        let base = self.editor_for_write()?;
        let commit = base
            .remove_pivot(
                sheet,
                index,
                xlsb::sheet::settings::EditOptions::default().max_snapshot_bytes(maximum),
            )
            .map_err(authored)?;
        self.publish_pivot(commit, maximum)
    }
    pub(super) fn add_pivot(
        &self,
        sheet: usize,
        props: &Props<'_>,
        maximum: usize,
    ) -> Result<(Commit, Path<'static>)> {
        let base = self.editor_for_write()?;
        let request = parse(FileFormat::Xlsb, props, true, None)?;
        let (commit, i) = base
            .add_pivot(
                sheet,
                &request,
                xlsb::sheet::settings::EditOptions::default().max_snapshot_bytes(maximum),
            )
            .map_err(|e| refusal(e, props))?;
        Ok((
            self.publish_pivot(commit, maximum)?,
            feature_path(sheet, "pivottable", Some(i)),
        ))
    }
}
