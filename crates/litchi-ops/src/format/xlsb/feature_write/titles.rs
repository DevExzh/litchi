//! XLSB worksheet print-title assignments.

use super::{
    Code, Commit, FeatureEdit as _, Operation, Props, Result, Scalar, Xlsb, authored, error,
    invalid, xlsb,
};
use crate::format::xlsb::{spec::TITLES, write::SheetTarget};

impl Xlsb {
    pub(in crate::format::xlsb) fn set_titles(
        &self,
        positions: &[SheetTarget],
        props: &Props<'_>,
        title: &'static str,
        maximum: usize,
    ) -> Result<Commit> {
        let mut bands = [None, None];
        for (key, value) in props.iter() {
            let Some((index, entry)) = TITLES.lookup(key.as_str()) else {
                // Warning mode retries without the named title, retaining the
                // ordinary worksheet assignment that was already supported.
                return Err(error(
                    Code::UnsupportedProperty,
                    "set print titles separately from other sheet properties",
                )
                .with_property_wire(title));
            };
            if bands[index].is_some() {
                return Err(
                    error(Code::InvalidArgument, "duplicate print title assignment")
                        .with_property_wire(entry.spec.name),
                );
            }
            bands[index] = Some(entry.prepare(Operation::Set, value, |_, v| match v {
                Some(Scalar::Text(text)) => Ok(text.to_owned()),
                _ => Err(invalid(entry.spec.name, "expected a print title band")),
            })?);
        }
        let base = self.editor_for_write()?;
        let mut edit = xlsb::sheet::settings::Edit::open(&base, maximum)?;
        for pos in positions {
            edit.set_print_titles(pos.tab, bands[0].as_deref(), bands[1].as_deref())
                .map_err(|e| match e {
                    xlsb::package::PackageError::Unrecognized { typ, val } => invalid(typ, val),
                    xlsb::package::PackageError::UnsupportedFeature(reason) => {
                        error(Code::UnsupportedCapability, reason).with_property_wire(title)
                    },
                    _ => authored(e).with_property_wire(title),
                })?;
        }
        self.publish(edit, props.len(), maximum)
    }
}
