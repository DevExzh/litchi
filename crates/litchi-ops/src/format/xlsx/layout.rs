//! XLSX-only layout assignments. The ordinary sheet read table stays unchanged.

use super::Xlsx;
use super::node::{Item, Node, SheetHandle};
use super::spec::write_only;
use super::write::Commit;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, Tokens, ValueType};
use crate::{Code, Error, Key, Props, Result};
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
static DIRECTION: Tokens = Tokens::new("sheet direction", &["ltr", "rtl"], &[]);

const fn entry(name: &'static str, setter: Setter) -> Entry<Setter> {
    let ty = match setter {
        Setter::Direction => ValueType::Token(&DIRECTION),
        Setter::Margin(_) => ValueType::Number,
        Setter::Rows | Setter::Columns => ValueType::Text,
        _ => ValueType::Bool,
    };
    Entry {
        spec: write_only(name, ty),
        access: Access::Set(setter),
        constraint: match setter {
            Setter::Margin(_) => Constraint::Number {
                min: 0.0,
                max: 49.0_f64.next_down(),
            },
            _ => Constraint::None,
        },
        clear: false,
    }
}

pub(super) const TABLE: Table<Setter, 15, 0> = Table::new(
    [
        entry("direction", Setter::Direction),
        entry("gridlines", Setter::Gridlines),
        entry("headings", Setter::Headings),
        entry("protection.formatCells", Setter::Format),
        entry("protection.insertRows", Setter::Insert),
        entry("protection.sort", Setter::Sort),
        entry("protection.autoFilter", Setter::Filter),
        entry("margin.left", Setter::Margin(0)),
        entry("margin.right", Setter::Margin(1)),
        entry("margin.top", Setter::Margin(2)),
        entry("margin.bottom", Setter::Margin(3)),
        entry("margin.header", Setter::Margin(4)),
        entry("margin.footer", Setter::Margin(5)),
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

impl Node<'_> {
    /// Only direct tab properties belong to the sheet creation command.
    /// Resolve layout first so conditional values cannot leak from a view
    /// that has already selected a compatibility branch.
    pub(crate) fn dump_sheet(
        &self,
        index: &mut litchi_xlsx::workbook::settings::LayoutIndex,
        warnings: &mut Vec<Error>,
    ) -> Result<(Props<'static>, Props<'static>, bool)> {
        let Item::Sheet(sheet) = self.item() else {
            return Ok((Props::new(), Props::new(), false));
        };
        let mut tab = Props::with_capacity(1).with(
            Key::wire("name"),
            super::node::sheet_name(self.file(), sheet.position).to_owned(),
        );
        let mut props = Props::new();
        if !sheet.handle.is_grid() {
            return Ok((tab, props, false));
        }
        let replay = self.file().0.owner.finish(|| {
            let mut replay = match &sheet.handle {
                SheetHandle::Eager { sheet, .. } => sheet.layout_replay_with(index)?,
                SheetHandle::Source { sheet } => sheet.layout_replay_with(index)?,
            };
            let read = |key| {
                sheet
                    .handle
                    .sheet_settings(self.file(), sheet.position, Some(key))
            };
            if replay.has_tab_color && !replay.skipped_tab_color {
                if let Some(color) = read("tabColor")?.color
                    && let text = color.to_string()
                    && ValueType::Color(crate::value::ColorContext::Spreadsheet)
                        .coerce(&text)
                        .is_ok()
                {
                    tab.push(Key::wire("tabColor"), text);
                } else {
                    replay.skipped_tab_color = true;
                }
            }
            if replay.has_filter && !replay.skipped_filter {
                if let Some(range) = read("autoFilter")?.filter {
                    tab.push(Key::wire("autoFilter"), range);
                } else {
                    replay.skipped_filter = true;
                }
            }
            Ok(replay)
        })?;
        for (skipped, block) in [
            (replay.skipped_view, "sheet view"),
            (
                replay.skipped_view_options && !replay.skipped_view,
                "sheet view mode, zoom or pane settings",
            ),
            (replay.skipped_tab_color, "sheet tab colour"),
            (replay.skipped_filter, "sheet filter"),
            (
                replay.skipped_filter_options && !replay.skipped_filter,
                "sheet filter criteria or sorting",
            ),
            (
                replay.skipped_protection,
                "sheet protection, including any credentials and restrictions",
            ),
            (replay.skipped_margins, "page margins"),
            (replay.skipped_print_options, "print options"),
            (replay.skipped_titles, "print titles"),
        ] {
            if skipped {
                let number = self.sheet_position() + 1;
                let message = format!(
                    "dump skipped {block} on sheet {number} because it cannot be replayed exactly"
                );
                warnings.push(
                    Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Xlsx),
                );
            }
        }
        let value = replay.layout;
        if let Some(rtl) = value.right_to_left {
            props.push(Key::wire("direction"), if rtl { "rtl" } else { "ltr" });
        }
        for (key, flag) in [
            ("gridlines", value.gridlines),
            ("headings", value.headings),
            ("protection.formatCells", value.format_cells),
            ("protection.insertRows", value.insert_rows),
            ("protection.sort", value.sort),
            ("protection.autoFilter", value.auto_filter),
        ] {
            if let Some(flag) = flag {
                props.push(Key::wire(key), flag);
            }
        }
        for (key, margin) in [
            "margin.left",
            "margin.right",
            "margin.top",
            "margin.bottom",
            "margin.header",
            "margin.footer",
        ]
        .into_iter()
        .zip(value.margins)
        {
            if let Some(margin) = margin {
                props.push(Key::wire(key), margin.inches());
            }
        }
        if let Some((a, b)) = value.title_rows {
            props.push(
                Key::wire("printTitleRows"),
                format!("{}:{}", a.get() + 1, b.get() + 1),
            );
        }
        if let Some((a, b)) = value.title_columns {
            props.push(
                Key::wire("printTitleCols"),
                format!("{}:{}", a.a1(), b.a1()),
            );
        }
        Ok((tab, props, replay.enable_protection))
    }
}
