//! Column number formats and their companion layout properties.

use super::super::{feature_write::native, spec::COLUMN_FORMAT, write::WriteCommit};
use super::{
    Axis, Code, LayoutAssignments, LayoutTarget, Result, SemanticLimits, Xls, admit_layout,
    fitted_widths, refusal,
};
use crate::Props;
use litchi_xls::sheet_features::edit::ColumnFormat;

pub(in crate::format::xls) fn admit(props: &Props<'_>) -> Result<Option<ColumnFormat>> {
    if !props
        .iter()
        .any(|(key, _)| COLUMN_FORMAT.lookup(key.as_str()).is_some())
    {
        return Ok(None);
    }
    let mut code = None;
    let mut rest = Props::new();
    for (key, value) in props.iter() {
        if COLUMN_FORMAT.lookup(key.as_str()).is_some() {
            if code.replace(value).is_some() {
                return Err(
                    refusal(Code::InvalidArgument, "duplicate column number format")
                        .with_property_wire("numberformat"),
                );
            }
        } else {
            rest.push(key.reborrow(), value.reborrow());
        }
    }
    let code = code
        .and_then(|value| value.as_text())
        .filter(|code| litchi_xls::NumberFormat::is_valid_code(code))
        .ok_or_else(|| {
            refusal(Code::InvalidValue, "expected a valid Excel number format")
                .with_property_wire("numberformat")
        })?;
    let LayoutAssignments {
        size,
        hidden,
        level,
        collapsed,
        autofit,
    } = admit_layout(Axis::Column, &rest)?;
    let mut change = ColumnFormat::default();
    change.code = code.to_owned();
    change.width = size;
    change.hidden = hidden;
    change.level = level;
    change.collapsed = collapsed;
    change.best_fit = autofit;
    Ok(Some(change))
}

pub(in crate::format::xls) fn apply(
    file: &Xls,
    sheet: usize,
    changes: &[ColumnFormat],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
    edit.set_column_formats(sheet, changes)
        .map_err(|err| native(err).with_property_wire("numberformat"))?;
    file.publish_features(edit.commit().map_err(native)?, limits)
}

pub(super) fn set(
    file: &Xls,
    targets: &[LayoutTarget],
    mut change: ColumnFormat,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    super::super::structure::admit(
        targets.len(),
        targets.len().saturating_mul(16 + change.code.len()),
        limits,
    )?;
    let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
    for group in targets.chunk_by(|a,b|matches!((a,b),(LayoutTarget::Column{sheet:a,..},LayoutTarget::Column{sheet:b,..}) if a==b)){
        let LayoutTarget::Column{sheet,..}=group[0] else {unreachable!("column targets only")};
        let widths=if change.best_fit==Some(true){Some(fitted_widths(file,sheet,group)?)}else{None};
        let mut changes=Vec::with_capacity(group.len());
        for t in group{
            let &LayoutTarget::Column{column,..}=t else {unreachable!("column targets only")};
            change.column=column;
            if let Some(widths)=&widths {change.width=Some(widths[usize::from(column)]).filter(|v|*v!=0);}
            changes.push(change.clone());
        }
        edit.set_column_formats(sheet,&changes).map_err(|err|native(err).with_property_wire("numberformat"))?;
    }
    file.publish_features(edit.commit().map_err(native)?, limits)
}
