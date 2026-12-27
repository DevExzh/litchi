//! Publish a calculated report and its cache as one worksheet edit.
use super::{
    Code, Commit, FileFormat, Path, Props, Result, Xlsb, authored, error, feature_path, xlsb,
};
use crate::format::workbook::objects::{
    Object,
    pivot::request::{index, parse, spelled},
};
use litchi_core::edit::RefusalKind;
use litchi_sheet::pivot::Error as PivotError;
use xlsb::package::PackageError;

fn refusal(e: PackageError, props: &Props<'_>, first: Option<&str>) -> crate::Error {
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
    let direct = spelled(key, props).or_else(|| {
        matches!(key, "colGrandTotals" | "rowGrandTotals")
            .then(|| spelled("grandTotals", props))
            .flatten()
    });
    let code = if first.is_some() && direct.is_none() {
        Code::UnsupportedProperty
    } else {
        code
    };
    error(code, message).with_property_wire(direct.or(first).unwrap_or(key))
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

    pub(super) fn set_pivot(
        &self,
        sheet: usize,
        feature: &super::Feature,
        props: &Props<'_>,
        maximum: usize,
    ) -> Result<Commit> {
        let super::Data::Object(Object::Pivot(report)) = &feature.data else {
            unreachable!("pivot path resolved to a different feature")
        };
        let request = parse(FileFormat::Xlsb, props, false, Some(report))?;
        let mut keys = props.iter().map(|(key, _)| key.as_str());
        let first = keys
            .clone()
            .find(|k| matches!(index(k, false), Some(11 | 17..=21 | 32..=34)))
            .or_else(|| keys.next());
        let commit = self
            .editor_for_write()?
            .change_pivot(
                sheet,
                feature.index as usize,
                request,
                xlsb::sheet::settings::EditOptions::default().max_snapshot_bytes(maximum),
            )
            .map_err(|e| refusal(e, props, first))?;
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
            .map_err(|e| refusal(e, props, None))?;
        Ok((
            self.publish_pivot(commit, maximum)?,
            feature_path(sheet, "pivottable", Some(i)),
        ))
    }
}
