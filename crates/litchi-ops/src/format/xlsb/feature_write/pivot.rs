//! Publish a calculated report and its cache as one worksheet edit.
use super::{
    Code, Commit, FileFormat, Path, Props, Result, Xlsb, authored, error, feature_path, xlsb,
};
use crate::format::workbook::objects::{
    Object,
    pivot::{
        request::{index, parse, spelled},
        value,
    },
};
use litchi_core::edit::RefusalKind;
use litchi_sheet::pivot::Error as PivotError;
use xlsb::package::PackageError;

#[cold]
#[inline(never)]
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
        PackageError::PivotContent(key, message) => {
            (*key, Code::UnsupportedProperty, message.clone())
        },
        PackageError::Pivot(PivotError::PivotField { key, .. }) => {
            (*key, Code::InvalidValue, e.to_string())
        },
        PackageError::Pivot(PivotError::Occupied(_)) => {
            ("position", Code::InvalidValue, e.to_string())
        },
        _ => return authored(e),
    };
    // Creation does not accept blankRows or repeatLabels. Resolve edit
    // refusals in the set vocabulary, including compound assignments.
    let direct = if first.is_some() {
        // Prefer a direct match over the setting which implies it.
        spelled(key, props).or_else(|| {
            let wanted = index(key, false);
            props.iter().map(|(k, _)| k.as_str()).find(|k| {
                matches!(
                    (wanted, index(k, false)),
                    (Some(7 | 8), Some(13)) | (Some(11), Some(32)) | (Some(1), Some(2..=6))
                )
            })
        })
    } else {
        spelled(key, props)
    };
    let code = if first.is_some() && direct.is_none() {
        Code::UnsupportedProperty
    } else {
        code
    };
    error(code, message).with_property_wire(direct.or(first).unwrap_or(key))
}

impl Xlsb {
    #[inline(never)]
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
            .map_err(|e| {
                if let PackageError::PivotContent(_, message) = e {
                    error(Code::UnsupportedProperty, message)
                } else if let PackageError::Refused(reason) = e {
                    error(Code::UnsupportedProperty, reason.reason())
                } else if let PackageError::Pivot(PivotError::Occupied(at)) = e {
                    error(
                        Code::UnsupportedProperty,
                        format!("the pivot report overlaps another range at {at}"),
                    )
                } else {
                    authored(e)
                }
            })?;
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
        let mut request = parse(FileFormat::Xlsb, props, false, Some(report))?;
        let mut fields = None;
        for (key, prop) in props.iter() {
            let Some(i) = index(key.as_str(), false) else {
                continue;
            };
            if i >= crate::format::workbook::objects::PIVOT.len() {
                return Err(error(
                    Code::UnsupportedProperty,
                    "this pivot option cannot be written to an XLSB workbook",
                )
                .with_property_wire(key.as_str()));
            }
            if matches!(i, 17..=21)
                && let Some(crate::node::Value::Text(old)) = value(report, i)
                && prop.as_text() == Some(old.as_ref())
            {
                continue;
            }
            if matches!(i, 17..=21 | 33..=34) {
                fields.get_or_insert(key.as_str());
            }
        }
        let first = fields.or_else(|| props.iter().next().map(|(k, _)| k.as_str()));
        let base = self.editor_for_write()?;
        let options = xlsb::sheet::settings::EditOptions::default().max_snapshot_bytes(maximum);
        let index = feature.index as usize;
        let commit = if props.len() == 1
            && request.settings.name.as_ref() == Some(&report.table.name)
        {
            base.edit_worksheet_settings_with_options(options)?.commit()
        } else if fields.is_some() {
            base.change_pivot(sheet, index, request, options)
        } else {
            base.set_pivot_settings(sheet, index, std::mem::take(&mut request.settings), options)
        }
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
