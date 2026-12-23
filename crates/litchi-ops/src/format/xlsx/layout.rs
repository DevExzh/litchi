//! XLSX-only layout assignments. The ordinary sheet read table stays unchanged.

use super::Xlsx;
use super::spec::write_only;
use super::write::Commit;
use crate::format::workbook::settings::DIRECTION;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, ValueType};
use crate::{Code, Error, Props, Result};
use litchi_core::FileFormat;
use litchi_xlsx::{page_margins::PageMargin, workbook::settings::SheetLayout};

#[derive(Clone, Copy)]
pub(super) enum Setter {
    Direction,
    Gridlines,
    Headings,
    Format,
    Insert,
    Sort,
    Filter,
    Margin(usize),
    Rows,
    Columns,
}

const fn entry(name: &'static str, setter: Setter) -> Entry<Setter> {
    let ty = match setter {
        Setter::Direction => ValueType::Token(&DIRECTION),
        Setter::Rows | Setter::Columns => ValueType::Text,
        _ => ValueType::Bool,
    };
    Entry {
        spec: write_only(name, ty),
        access: Access::Set(setter),
        constraint: Constraint::None,
        clear: false,
    }
}

const fn layout(index: usize, setter: Setter) -> Entry<Setter> {
    let shared = super::spec::print::LAYOUT[index];
    Entry {
        spec: write_only(shared.spec.name, shared.spec.ty),
        access: Access::Set(setter),
        constraint: shared.constraint,
        clear: false,
    }
}

pub(super) const TABLE: Table<Setter, 15, 0> = Table::new(
    [
        entry("direction", Setter::Direction),
        layout(0, Setter::Gridlines),
        layout(1, Setter::Headings),
        entry("protection.formatCells", Setter::Format),
        entry("protection.insertRows", Setter::Insert),
        entry("protection.sort", Setter::Sort),
        entry("protection.autoFilter", Setter::Filter),
        layout(2, Setter::Margin(0)),
        layout(3, Setter::Margin(1)),
        layout(4, Setter::Margin(2)),
        layout(5, Setter::Margin(3)),
        layout(6, Setter::Margin(4)),
        layout(7, Setter::Margin(5)),
        entry("printTitleRows", Setter::Rows),
        entry("printTitleCols", Setter::Columns),
    ],
    [],
);

fn admit(props: &Props<'_>) -> Result<SheetLayout> {
    let mut update = SheetLayout::default();
    let mut seen = [false; TABLE.readable().len()];
    for (key, value) in props.iter() {
        let (index, entry) = TABLE.resolve(key.as_str())?;
        if std::mem::replace(&mut seen[index], true) {
            return Err(Error::new(
                Code::InvalidArgument,
                "duplicate worksheet layout assignment",
            )
            .with_property_wire(entry.spec.name));
        }
        entry.prepare(Operation::Set, value, |setter, v| {
            let invalid = || Error::new(Code::InvalidValue, "invalid worksheet layout value");
            match (setter, v) {
                (Setter::Direction, Some(Scalar::Token(t))) => {
                    update.right_to_left = Some(t == "rtl")
                },
                (Setter::Gridlines, Some(Scalar::Bool(v))) => update.gridlines = Some(v),
                (Setter::Headings, Some(Scalar::Bool(v))) => update.headings = Some(v),
                (Setter::Format, Some(Scalar::Bool(v))) => update.format_cells = Some(v),
                (Setter::Insert, Some(Scalar::Bool(v))) => update.insert_rows = Some(v),
                (Setter::Sort, Some(Scalar::Bool(v))) => update.sort = Some(v),
                (Setter::Filter, Some(Scalar::Bool(v))) => update.auto_filter = Some(v),
                (Setter::Margin(i), Some(Scalar::Number(v))) => {
                    update.margins[i] = Some(PageMargin::from_inches(v).map_err(|_| invalid())?)
                },
                (Setter::Rows, Some(Scalar::Text(t))) if update.repeat_rows(t) => {},
                (Setter::Columns, Some(Scalar::Text(t))) if update.repeat_columns(t) => {},
                _ => return Err(invalid()),
            }
            Ok(())
        })?;
    }
    Ok(update)
}

impl Xlsx {
    pub(super) fn set_layout(
        &self,
        positions: &[usize],
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let update = admit(props).map_err(|e| e.with_format(FileFormat::Xlsx))?;
        let maximum = limits.max_snapshot_bytes();
        let source = self.editor_for_write_with_snapshot_limit(maximum)?;
        let options = litchi_xlsx::EditOptions::default().with_max_retained_bytes(maximum);
        let native = source.set_sheet_layout(positions, update, options)?;
        let changed = native.diagnostics().changed();
        let bytes = native.patch().retained_bytes();
        let target = native.into_package();
        let after = if changed {
            self.adopt_workbook(target.clone())
        } else {
            self.clone()
        };
        let mut commit = Commit::from_metadata(
            self,
            after,
            source,
            target,
            changed,
            props.len(),
            bytes,
            maximum,
        )?;
        commit.check_settings_ownership = true;
        Ok(commit)
    }
}

impl super::node::Node<'_> {
    pub(crate) fn dump_omissions(&self) -> (bool, bool) {
        use super::node::{Item, SheetHandle};
        let Item::Sheet(sheet) = self.item() else {
            return (false, false);
        };
        if !sheet.handle.is_grid() {
            return (false, false);
        }
        let tables = match &sheet.handle {
            SheetHandle::Source { sheet } => sheet.has_tables(),
            SheetHandle::Eager { sheet, .. } => sheet.has_tables(),
        };
        let columns = sheet
            .grid()
            .and_then(|grid| grid.columns())
            .is_ok_and(|mut cols| cols.next().is_some());
        (tables.unwrap_or(false), columns)
    }

    pub(crate) fn dump_omits_print_titles(&self) -> bool {
        super::node::defined_names(self.file())
            .iter()
            .any(|entry| entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles"))
    }
}
