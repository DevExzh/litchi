//! Replay a sparse worksheet block in one native edit. The keys are
//! ordinary cell properties qualified with the cell's A1 address.
use super::super::{
    CellTarget, Commit, Xlsx, admit_properties_with_limits, apply_operation,
    edit_with_snapshot_limit, expanded_target_limit, import, native_error, per_target_charge,
    prepare_border_change, prepare_fill_changes, staged_bytes_limit,
};
use crate::{Code, Error, Key, Props, Result, path::PathArg, transaction::SemanticLimits};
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
    let mut staged = 0usize;
    let mut seen = HashSet::new();
    let address = |k: &Key<'_>| {
        k.as_str()
            .split_once('.')
            .and_then(|(s, _)| Address::from_a1(s).ok())
    };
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
            return Err(Error::new(
                Code::InvalidArgument,
                "group each cell's properties together",
            ));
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
        let op = admit_properties_with_limits(&fields, limits).map_err(|e| {
            if let Some(name) = e.property_wire()
                && let Some((key, _)) = group.iter().find(|(key, _)| {
                    key.as_str()
                        .split_once('.')
                        .is_some_and(|(_, s)| s.eq_ignore_ascii_case(name))
                })
            {
                return e.with_property_wire(key.as_str());
            }
            e
        })?;
        staged = staged.saturating_add(per_target_charge(&op, limits)?);
        if staged > limits.max_staged_bytes() {
            return Err(staged_bytes_limit(staged, limits.max_staged_bytes()));
        }
        let target = [CellTarget {
            sheet: origin.sheet,
            address: at,
        }];
        let fill = prepare_fill_changes(file, &target, &op)?;
        let border = prepare_border_change(file, &target, &op)?;
        apply_operation(&mut edit, &target, &op, &fill, &border)?;
    }
    let native = edit.commit().map_err(native_error)?;
    Commit::from_native_with_limit(file, source, native, budget)
}
