//! XLSX worksheet pivot creation and report settings.
use super::{
    Code, Commit, FileFormat, Props, Result, SemanticLimits, Xlsx, authored, error,
    part_edit_options,
};
use crate::format::workbook::objects::pivot::request::{index, parse, rebuilds, spelled};
pub(crate) use crate::format::workbook::objects::pivot::{PROPS, value};
/// Name the property that an error is about as the caller spelled it. What
/// concerns the whole report belongs to the key `first` of a change.
fn refusal(e: litchi_xlsx::Error, props: &Props<'_>, first: Option<&str>) -> crate::Error {
    use litchi_core::edit::RefusalKind::InvalidValue;
    // A new source can lack a field that the caller did not name.
    let blamed = |key| {
        spelled(key, props)
            .or_else(|| spelled("source", props))
            .unwrap_or(key)
    };
    let (name, nonsense, text) = match &e {
        litchi_xlsx::Error::Refused(e) => (
            blamed(e.operation()),
            e.kind() == InvalidValue,
            e.reason().to_owned(),
        ),
        litchi_xlsx::Error::PivotField { key, .. } => (blamed(key), true, e.to_string()),
        litchi_xlsx::Error::PivotOccupied(_) => ("position", true, e.to_string()),
        litchi_xlsx::Error::PivotContent(_) => ("", false, e.to_string()),
        _ => return authored(e),
    };
    let key = spelled(name, props);
    // A change can meet wrong values that its caller did not give.
    let code = if nonsense && (key.is_some() || first.is_none()) {
        Code::InvalidValue
    } else {
        Code::UnsupportedProperty
    };
    let known = || index(name, true).map_or("source", |_| name);
    error(code, text).with_property_wire(key.or(first).unwrap_or_else(known))
}

impl Xlsx {
    pub(super) fn add_pivot(
        &self,
        sheet: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, super::Path<'static>)> {
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let request = parse(FileFormat::Xlsx, props, true, None)?;
        let (commit, i) = base
            .add_pivot(sheet, &request, part_edit_options(&base, maximum))
            .map_err(|e| refusal(e, props, None))?;
        let bytes = commit.patch().retained_bytes();
        let commit = self.publish_with_limit(base, commit.into_package(), true, bytes, maximum)?;
        Ok((commit, super::feature_path(sheet, "pivottable", Some(i))))
    }
}

impl Xlsx {
    pub(super) fn remove_pivot(
        &self,
        base: litchi_xlsx::Package,
        sheet: usize,
        index: usize,
        maximum: usize,
    ) -> Result<Commit> {
        let commit = base.remove_pivot(sheet, index, part_edit_options(&base, maximum))?;
        let bytes = commit.patch().retained_bytes();
        self.publish_with_limit(base, commit.into_package(), true, bytes, maximum)
    }

    pub(super) fn set_pivot(
        &self,
        sheet: usize,
        index: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let mut keys = props.iter().map(|(key, _)| key.as_str());
        let first = keys.find(|key| self::index(key, false).is_some_and(rebuilds));
        let mut report = None;
        if first.is_some()
            && let Some(sheet) = base.workbook_ref().sheet(sheet).map_err(authored)?
        {
            report = sheet
                .iter_pivot_reports(Default::default())
                .map_err(authored)?
                .nth(index)
                .transpose()
                .map_err(authored)?;
        }
        let request = parse(FileFormat::Xlsx, props, false, report.as_ref())?;
        let options = part_edit_options(&base, maximum);
        let commit = match first {
            Some(first) => base
                .change_pivot(sheet, index, &request, options)
                .map_err(|e| refusal(e, props, Some(first)))?,
            None => base
                .set_pivot_settings(sheet, index, &request.settings, options)
                .map_err(authored)?,
        };
        let changed = commit.diagnostics().changed();
        let bytes = commit.patch().retained_bytes();
        self.publish_with_limit(base, commit.into_package(), changed, bytes, maximum)
    }
}
