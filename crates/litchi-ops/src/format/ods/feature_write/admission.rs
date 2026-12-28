//! Resolve aliases and validate ODS feature assignments once by index.

use super::{Arg, FileFormat, Operation, Props, Result, duplicate_property, property_error};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Entry};

pub(super) fn indexed<K: Copy>(
    fields: &'static super::features::Fields<K>,
    op: Operation,
    props: &Props<'_>,
) -> Result<impl Iterator<Item = (K, &'static str, Arg)> + use<K>> {
    let fields_by_index = admitted(fields.specs, op, props, fields.resolve)?;
    Ok(fields_by_index
        .into_iter()
        .map(|(i, name, arg)| (fields.keys[i], name, arg)))
}

#[inline(never)]
fn admitted(
    specs: &[PropSpec],
    op: Operation,
    props: &Props<'_>,
    resolve: fn(&str) -> Result<usize>,
) -> Result<Vec<(usize, &'static str, Arg)>> {
    let mut admitted = Vec::with_capacity(props.len());
    for (key, value) in props.iter() {
        let i = resolve(key.as_str()).map_err(|e| property_error(e, key.as_str()))?;
        let spec = specs[i];
        let access = match (spec.admission.gap, spec.access.add, spec.access.set) {
            (Some(gap), _, _) => Access::Gap(gap),
            (_, true, true) => Access::SetAndAdd(i),
            (_, true, false) => Access::Add(i),
            (_, false, true) => Access::Set(i),
            _ => Access::ReadOnly,
        };
        let entry = Entry {
            spec,
            access,
            constraint: spec.admission.constraint,
            clear: spec.admission.clear,
        };
        let field = entry
            .prepare(op, value, |pos, scalar| {
                Ok((pos, spec.name, Arg::of(scalar)))
            })
            .map_err(|e| e.with_format(FileFormat::Ods))?;
        if admitted.iter().any(|(held, _, _)| *held == i) {
            return Err(duplicate_property(spec.name));
        }
        admitted.push(field);
    }
    Ok(admitted)
}
