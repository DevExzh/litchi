//! Replay a sparse worksheet block in one native edit. The keys are
//! ordinary cell properties qualified with the cell's A1 address.
use super::super::{
    CellOperation, CellTarget, Commit, Xlsx, admit_properties_with_limits, apply_operation,
    edit_with_snapshot_limit, expanded_target_limit, import, native_error, per_target_charge,
    prepare_border_change, prepare_fill_changes, staged_bytes_limit,
};
use crate::{
    Code, Error, Key, PropValue, Props, Result, path::PathArg, transaction::SemanticLimits,
};
use litchi_xlsx::Address;
use std::collections::HashSet;

impl Xlsx {
    pub(crate) fn import_cells(
        &self,
        path: &PathArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.check_source()?;
        let result = write(self, path, props, limits);
        self.check_source()?;
        result
    }
}

fn address(key: &Key<'_>) -> Option<Address> {
    Address::from_a1(key.as_str().split_once('.')?.0).ok()
}

// Bind a native refusal to the exact field of the current cell. Only
// target-dependent errors may be skipped. Syntax and value errors stay fatal.
#[cold]
fn qualify(mut error: Error, group: &[(Key<'_>, PropValue<'_>)], props: &Props<'_>) -> Error {
    if matches!(
        error.code(),
        Code::UnsupportedCapability | Code::DocumentProtected
    ) {
        error = error.caused_by_argument(Code::UnsupportedProperty);
    }
    // Skipping a refused key must not make a split cell assignment valid.
    if error.code() == Code::UnsupportedProperty {
        let at = address(&group[0].0);
        if props.iter().filter(|(k, _)| address(k) == at).count() != group.len() {
            return ungrouped();
        }
    }
    let field = error.property_wire().unwrap_or_default();
    let key = group.iter().max_by_key(|(key, _)| {
        let suffix = key.as_str().split_once('.').expect("address checked").1;
        let canonical = super::super::CELL_WRITE_TABLE
            .lookup(suffix)
            .map_or(suffix, |(_, e)| e.spec.name);
        if suffix.eq_ignore_ascii_case(field) || canonical.eq_ignore_ascii_case(field) {
            4
        } else if canonical == "border.color" && field.starts_with("border.") {
            3
        } else if matches!(canonical, "value" | "formula" | "clear" | "runs") {
            2
        } else {
            u8::from(canonical == "type")
        }
    });
    match key {
        Some((k, _)) => error.with_property_wire(k.as_str()),
        None => error,
    }
}

fn ungrouped() -> Error {
    Error::new(
        Code::InvalidArgument,
        "group each cell's properties together",
    )
}

fn write(
    file: &Xlsx,
    path: &PathArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let origin = import::origin(file, path)?;
    if origin.cell || props.is_empty() {
        return Err(Error::new(
            Code::InvalidArgument,
            "a cell block requires a worksheet and cell assignments",
        ));
    }
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_with_snapshot_limit(budget)?;
    let mut edit = edit_with_snapshot_limit(&source, budget)?;
    let sheet = source
        .workbook_ref()
        .sheet(origin.sheet)?
        .ok_or_else(|| Error::new(Code::NotFound, "missing worksheet"))?;
    let mut staged = 0usize;
    let mut seen = HashSet::new();
    for group in props
        .as_slice()
        .chunk_by(|a, b| address(&a.0) == address(&b.0))
    {
        let Some(at) = address(&group[0].0) else {
            return Err(Error::new(
                Code::InvalidArgument,
                "expected an A1 address followed by a cell property",
            )
            .with_property_wire(group[0].0.as_str()));
        };
        if !seen.insert(at) {
            return Err(ungrouped());
        }
        if seen.len() > limits.max_expanded_targets() {
            return Err(expanded_target_limit(
                seen.len(),
                limits.max_expanded_targets(),
            ));
        }
        let mut fields = Props::new();
        for (k, v) in group {
            staged = staged.saturating_add(
                k.as_str().len() + size_of_val(&(k, v)) + v.as_text().map_or(0, str::len),
            );
            if staged > limits.max_staged_bytes() {
                return Err(staged_bytes_limit(staged, limits.max_staged_bytes()));
            }
            let (_, key) = k.as_str().split_once('.').expect("address checked");
            fields.push(Key::wire(key), v.reborrow());
        }
        let op =
            admit_properties_with_limits(&fields, limits).map_err(|e| qualify(e, group, props))?;
        staged = staged.saturating_add(per_target_charge(&op, limits)?);
        if staged > limits.max_staged_bytes() {
            return Err(staged_bytes_limit(staged, limits.max_staged_bytes()));
        }
        let target = [CellTarget {
            sheet: origin.sheet,
            address: at,
        }];
        // Sparse blocks have no range owner. Never turn an array
        // expression into a scalar or hide an equal partial assignment.
        if let Some(key) = super::super::array::key(&fields) {
            return Err(qualify(
                Error::new(
                    Code::UnsupportedProperty,
                    "use a separate arrayformula set for the whole output range",
                )
                .with_property_wire(key),
                group,
                props,
            ));
        }
        if op.payload.is_some()
            && let Some(area) = sheet.array_at(at)?
        {
            return Err(qualify(
                Error::new(
                    Code::UnsupportedProperty,
                    format!("edit the entire array {area}"),
                ),
                group,
                props,
            ));
        }
        let fill =
            prepare_fill_changes(file, &target, &op).map_err(|e| qualify(e, group, props))?;
        let border = prepare_border_change(file, &target, &op).map_err(|e| {
            // The colors were already validated. Only the target can
            // lack the line needed to apply a valid border color.
            let e = if e.code() == Code::InvalidValue {
                e.caused_by_argument(Code::UnsupportedProperty)
            } else {
                e
            };
            qualify(e, group, props)
        })?;
        apply_operation(&mut edit, &target, &op, &fill, &border).map_err(|mut e| {
            // Admission already checked the type and any supplied value.
            // Only the stored content can refuse this conversion now.
            if matches!(op.payload, Some(CellOperation::Retype(_)))
                && matches!(e.code(), Code::InvalidArgument | Code::InvalidValue)
                && e.property_wire() == Some("type")
            {
                e = e.caused_by_argument(Code::UnsupportedProperty);
            }
            qualify(e, group, props)
        })?;
    }
    let native = edit.commit().map_err(|error| {
        if let litchi_xlsx::Error::EditBlocked { address: at, .. } = &error
            && let Some(group) = props
                .as_slice()
                .chunk_by(|a, b| address(&a.0) == address(&b.0))
                .find(|g| address(&g[0].0) == Some(*at))
        {
            return qualify(native_error(error), group, props);
        }
        native_error(error)
    })?;
    Commit::from_native_with_limit(file, source, native, budget)
}
