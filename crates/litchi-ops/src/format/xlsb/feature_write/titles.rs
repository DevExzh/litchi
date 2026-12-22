//! XLSB worksheet print-title assignments.

use super::{Commit, Operation, Props, Result, Xlsb, admit, authored, native, xlsb};
use crate::format::xlsb::{spec::TITLES, write::SheetTarget};

impl Xlsb {
    pub(in crate::format::xlsb) fn set_titles(
        &self,
        positions: &[SheetTarget],
        props: &Props<'_>,
        maximum: usize,
    ) -> Result<Commit> {
        let mut bands = [None, None];
        for (index, _, arg) in admit(&TITLES, Operation::Set, props)? {
            bands[index] = arg.text();
        }
        let base = self.editor_for_write()?;
        let mut edit =
            base.edit_worksheet_settings_with_options(feature_edit_options!(settings, maximum))?;
        for pos in positions {
            edit.set_print_titles(pos.tab, bands[0].as_deref(), bands[1].as_deref())
                .map_err(authored)?;
        }
        self.publish(edit.commit().map_err(native)?, props.len(), maximum)
    }
}
