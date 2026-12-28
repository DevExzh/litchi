//! Table rows.
//!
//! `/slide[N]/table[M]/tr[R]` reads one `a:tr` (`height`). `add` under a
//! table inserts a row (`height`, default the first row's; OfficeCLI's
//! `cols` check; seed texts `c1`…`c20`) at a start, end or position
//! placement or beside a sibling row; `set height` resizes it; `remove`
//! deletes it. The frame's height follows the sum of the row heights, as
//! OfficeCLI keeps it, and vertical merges grow or shrink when rows change inside them.
//!
//! `add(/slide[N], table, {rows, cols, data, x, y, width, height, name})`
//! inserts a table (OfficeCLI's defaults: three by three, `data` rows split
//! by `;` and cells by `,`, padded to the widest row).
//!
//! `set(/slide[N]/table[M], {name, firstRow, lastRow, firstCol, lastCol,
//! bandedRows, bandedCols})` renames the frame and changes the table's
//! style switches.
//!
//! Source owners are promoted to an eager package, as column writes are.

mod scale;
pub(super) use scale::grid_matches;

use std::sync::Arc;

use litchi_core::Position;
use litchi_core::selector::Path;

use super::node::{Item, TableItem, TreeItem};
use super::spec::{
    Kind, ROW_WRITE_TABLE, RowSetter, TABLE_SWITCHES, TABLE_WRITE_TABLE, TableKey, TableSetter,
};
use super::structure::{bound, error};
use super::write::{Commit, Proof, native_snapshot_budget, opened_edit_options, validate_text};
use super::{Editable, Nav, Pptx};
use crate::path::PathArg;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, NewNode, Placement, Props, Result};

/// The slide of a top-level slide table.
fn slide_table(table: &TreeItem) -> Result<usize> {
    let Some(slide) = table.container.slide() else {
        return Err(error(
            Code::UnsupportedCapability,
            "master and layout tables are not editable",
        ));
    };
    if table.handle.parent().is_some() {
        return Err(error(
            Code::UnsupportedCapability,
            "table row writes require a top-level slide table",
        ));
    }
    Ok(slide as usize)
}

enum Change {
    Insert {
        position: usize,
        height: Option<i64>,
        texts: Vec<String>,
    },
    Height {
        row: usize,
        height: i64,
    },
    Remove {
        row: usize,
    },
}

// Office's built-in table style references, in the OfficeCLI vocabulary.
const TABLE_STYLES: &[(&str, &str)] = &[
    ("medium1", "{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}"),
    ("medium2", "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}"),
    ("medium3", "{8EC20E35-A176-4012-BC5E-935CFFF8708E}"),
    ("medium4", "{D7AC3CCA-C797-4891-BE02-D94E43425B78}"),
    ("light1", "{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}"),
    ("light2", "{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}"),
    ("light3", "{616DA210-FB5B-4158-B5E0-FEB733F419BA}"),
    ("dark1", "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}"),
    ("dark2", "{5202B0CA-FC54-4496-8BCA-5EF66A818D29}"),
    ("none", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"),
    ("light1-accent1", "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}"),
    ("light1-accent2", "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}"),
    ("light1-accent3", "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}"),
    ("light1-accent4", "{D27102A9-8310-4765-A935-A1911B00CA55}"),
    ("light1-accent5", "{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}"),
    ("light1-accent6", "{68D230F3-CF80-4859-8CE7-A43EE81993B5}"),
    ("light2-accent1", "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}"),
    ("light2-accent2", "{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}"),
    ("light2-accent3", "{F2DE63D5-997A-4646-A377-4702673A728D}"),
    ("light2-accent4", "{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}"),
    ("light2-accent5", "{5A111915-BE36-4E01-A7E5-04B1672EAD32}"),
    ("light2-accent6", "{912C8C85-51F0-491E-9774-3900AFEF0FD7}"),
    ("light3-accent1", "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}"),
    ("light3-accent2", "{5DA37D80-6434-44D0-A028-1B22A696006F}"),
    ("light3-accent3", "{8799B23B-EC83-4686-B30A-512413B5E67A}"),
    ("light3-accent4", "{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}"),
    ("light3-accent5", "{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}"),
    ("light3-accent6", "{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}"),
    ("medium1-accent1", "{B301B821-A1FF-4177-AEE7-76D212191A09}"),
    ("medium1-accent2", "{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}"),
    ("medium1-accent3", "{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}"),
    ("medium1-accent4", "{1E171933-4619-4E11-9A3F-F7608DF75F80}"),
    ("medium1-accent5", "{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}"),
    ("medium1-accent6", "{10A1B5D5-9B99-4C35-A422-299274C87663}"),
    ("medium2-accent1", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"),
    ("medium2-accent2", "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}"),
    ("medium2-accent3", "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}"),
    ("medium2-accent4", "{00A15C55-8517-42AA-B614-E9B94910E393}"),
    ("medium2-accent5", "{7DF18680-E054-41AD-8BC1-D1AEF772440D}"),
    ("medium2-accent6", "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}"),
    ("medium3-accent1", "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}"),
    ("medium3-accent2", "{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}"),
    ("medium3-accent3", "{EB344D84-9AFB-497E-A393-DC336BA19D2E}"),
    ("medium3-accent4", "{EB9631B5-78F2-41C9-869B-9F39066F8104}"),
    ("medium3-accent5", "{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}"),
    ("medium3-accent6", "{2A488322-F2BA-4B5B-9748-0D474271808F}"),
    ("medium4-accent1", "{69CF1AB2-1976-4502-BF36-3FF5EA218861}"),
    ("medium4-accent2", "{8A107856-5554-42FB-B03E-39F5DBC370BA}"),
    ("medium4-accent3", "{0505E3EF-67EA-436B-97B2-0124C06EBD24}"),
    ("medium4-accent4", "{C4B1156A-380E-4F78-BDF5-A606A8083BF9}"),
    ("medium4-accent5", "{22838BEF-8BB2-4498-84A7-C5851F593DF1}"),
    ("medium4-accent6", "{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}"),
    ("dark1-accent1", "{125E5076-3810-47DD-B79F-674D7AD40C01}"),
    ("dark1-accent2", "{37CE84F3-28C3-443E-9E96-99CF82512B78}"),
    ("dark1-accent3", "{D03447BB-5D67-496B-8E87-E561075AD55C}"),
    ("dark1-accent4", "{E929F9F4-4A8F-4326-A1B4-22849713DDAB}"),
    ("dark1-accent5", "{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}"),
    ("dark1-accent6", "{AF606853-7671-496A-8E4F-DF71F8EC918B}"),
    ("dark2-accent1", "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}"),
    ("dark2-accent3", "{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}"),
    ("dark2-accent5", "{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}"),
];

fn style_id(name: &str) -> Result<String> {
    if let Some((_, guid)) = TABLE_STYLES
        .iter()
        .find(|(n, g)| n.eq_ignore_ascii_case(name) || g.eq_ignore_ascii_case(name))
    {
        return Ok((*guid).to_owned());
    }
    Err(error(
        Code::InvalidValue,
        "unknown named PowerPoint table style",
    ))
}

pub(super) fn insertion_error(err: crate::Error, props: &Props<'_>) -> crate::Error {
    if err.code() == Code::UnsupportedProperty
        && let crate::error::Source::Pptx(litchi_pptx::Error::Refused(refusal)) = err.leaf()
        && let Some((key, _)) = props
            .iter()
            .find(|(key, _)| key.eq_ignore_ascii_case(refusal.operation()))
    {
        return err.with_property_wire(key.as_str());
    }
    err
}

pub(super) fn dimension_error(error: litchi_pptx::Error, property: &'static str) -> crate::Error {
    let error = super::write::native_error(error);
    if error.code() == Code::InvalidValue {
        error.with_property_wire(property)
    } else {
        error
    }
}

impl Pptx {
    fn change_rows(
        &self,
        table: &TreeItem,
        change: Change,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Option<Position>)> {
        let slide = slide_table(table)?;
        let shape = table.handle.position().get();
        let source = if matches!(&change, Change::Height { .. }) {
            self.editable_owner_for_write()?
        } else {
            self.editable_owner()?
        };
        let mut native = self.native_edit(&source, limits)?;
        let mut inserted = None;
        match change {
            Change::Insert {
                position,
                height,
                texts,
            } => {
                let texts: Vec<&str> = texts.iter().map(String::as_str).collect();
                inserted = Some(
                    native
                        .insert_table_row_located(
                            slide,
                            shape,
                            Position::new(position),
                            height,
                            &texts,
                        )
                        .map_err(|e| dimension_error(e, "height"))?,
                );
            },
            Change::Height { row, height } => {
                native
                    .set_table_row_height(slide, shape, Position::new(row), height)
                    .map_err(|e| dimension_error(e, "height"))?;
            },
            Change::Remove { row } => native.remove_table_row(slide, shape, Position::new(row))?,
        }
        self.commit_native(source, native).map(|c| (c, inserted))
    }

    /// Start a native edit of the whole package of `source`.
    pub(super) fn native_edit(
        &self,
        source: &Editable,
        limits: &SemanticLimits,
    ) -> Result<litchi_pptx::opened::Edit> {
        super::smartart::eager(source, self.0.ooxml_limits)?
            .edit_with_options(opened_edit_options(native_snapshot_budget(limits)))
            .map_err(super::write::native_error)
    }

    /// Publish a native drawing edit over `source`.
    pub(super) fn commit_native(
        &self,
        source: Editable,
        native: litchi_pptx::opened::Edit,
    ) -> Result<Commit> {
        let (target, patch) = native.commit()?.into_parts();
        let target = Arc::new(target);
        let after = if patch.is_noop() {
            self.clone()
        } else {
            self.adopt_eager(Arc::clone(&target))
        };
        Ok(Commit::new(
            after,
            source,
            Editable::Eager(target),
            Proof::Eager(patch),
            1,
        ))
    }
    /// Apply table dimensions, styling and name in the same native edit.
    pub(super) fn try_set_table(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
        payload_limit: usize,
    ) -> Result<Option<Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path
            .path()
            .steps()
            .last()
            .is_some_and(|step| step.name().eq_ignore_ascii_case("table"))
        {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let table = match node.item() {
            Item::Tree(tree) if tree.kind == Kind::Table => tree.clone(),
            _ => return Ok(None),
        };
        drop(node);
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let options = TableOptions::parse(props, Operation::Set, limits)?;
        let slide = slide_table(&table)?;
        let shape = table.handle.position().get();
        let source = self.editable_owner_for_write()?;
        let mut native = self.native_edit(&source, limits)?;
        options
            .scale(&table, &mut native, slide, shape, limits)
            .map_err(|e| super::write::request::spelled(props, e))?;
        let grid = if options.needs_grid() {
            table.table_grid()?
        } else {
            None
        };
        options.apply(
            &mut native,
            slide,
            shape,
            grid.as_deref().map(Vec::as_slice),
            limits,
            payload_limit,
        )?;
        self.commit_native(source, native).map(Some)
    }
}

#[derive(Default)]
struct TableOptions {
    rows: Option<i64>,
    cols: Option<i64>,
    frame: [Option<i64>; 4],
    data: Option<String>,
    name: Option<String>,
    style: Option<String>,
    switches: [Option<bool>; TABLE_SWITCHES.len()],
    widths: Option<Vec<i64>>,
    row_height: Option<i64>,
    borders: [Option<Option<litchi_pptx::table::CellBorder>>; 7],
    fills: [Option<litchi_pptx::opened::CellFill>; 2],
}

impl TableOptions {
    fn parse(props: &Props<'_>, operation: Operation, limits: &SemanticLimits) -> Result<Self> {
        let mut options = Self::default();
        let mut seen = 0_u32;
        for (key, value) in props.iter() {
            let (index, entry) = TABLE_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let bit = 1_u32 << index;
            if seen & bit != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a table property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            seen |= bit;
            if matches!(operation, Operation::Add)
                && let crate::registry::Access::Add(TableSetter::Fill(row)) = entry.access
                && let Some(fill) = super::write::paint::cell_gradient(value)
            {
                options.fills[usize::from(row)] =
                    Some(fill.map_err(|e| e.with_property_wire(key.as_str()))?);
                continue;
            }
            let prepared = entry.prepare(operation, value, |setter, value| {
                match (setter, value) {
                    (TableSetter::Rows, Some(Scalar::Int(value))) => options.rows = Some(value),
                    (TableSetter::Cols, Some(Scalar::Int(value))) => options.cols = Some(value),
                    (TableSetter::Data, Some(Scalar::Text(value))) => {
                        validate_text(value).map_err(|e| e.with_property_wire("data"))?;
                        options.data = Some(value.to_owned());
                    },
                    (TableSetter::Fill(row), Some(Scalar::Color(color))) => {
                        options.fills[usize::from(row)] =
                            Some(super::write::text::cell_fill(&color)?);
                    },
                    (TableSetter::Border(index), value) => {
                        options.borders[usize::from(index)] =
                            Some(value.map(super::borders::parse).transpose()?);
                    },
                    (TableSetter::ColWidths, Some(Scalar::Text(value))) => {
                        let count = value.split([',', ';']).count();
                        bound(
                            LimitKind::ExpandedTargets,
                            count,
                            limits.max_expanded_targets(),
                        )?;
                        bound(
                            LimitKind::StagedBytes,
                            count.saturating_mul(size_of::<i64>()),
                            limits.max_staged_bytes(),
                        )?;
                        let widths_in_emu = value
                            .split([',', ';'])
                            .map(|w| {
                                crate::value::Length::parse_in(
                                    w.trim(),
                                    crate::value::LengthContext::Emu,
                                )
                                .map(|v| v.emu())
                                .map_err(|_| {
                                    error(Code::InvalidValue, "expected a list of column widths")
                                })
                            })
                            .collect::<Result<Vec<_>>>()?;
                        options.widths = Some(widths_in_emu);
                    },
                    (TableSetter::RowHeight, Some(Scalar::Length(value))) => {
                        options.row_height = Some(value.emu())
                    },
                    (TableSetter::Style, Some(Scalar::Text(value))) => {
                        options.style = Some(style_id(value)?)
                    },
                    (TableSetter::Name, Some(Scalar::Text(value))) => {
                        validate_text(value).map_err(|e| e.with_property_wire("name"))?;
                        options.name = Some(value.to_owned());
                    },
                    (TableSetter::Switch(switch), Some(Scalar::Bool(on))) => {
                        options.switches[usize::from(switch)] = Some(on);
                    },
                    (setter, Some(Scalar::Length(length))) => {
                        let index = match setter {
                            TableSetter::X => 0,
                            TableSetter::Y => 1,
                            TableSetter::Width => 2,
                            _ => 3,
                        };
                        options.frame[index] = Some(length.emu());
                    },
                    _ => {},
                }
                Ok(())
            });
            prepared.map_err(|e| super::write::property_error(e, key.as_str()))?;
        }
        if matches!(operation, Operation::Set) && seen == 0 {
            return Err(error(Code::MissingProperty, "nothing to set"));
        }
        Ok(options)
    }

    fn needs_grid(&self) -> bool {
        self.row_height.is_some()
            || self.borders.iter().any(Option::is_some)
            || self.fills.iter().any(Option::is_some)
    }

    fn apply(
        self,
        native: &mut litchi_pptx::opened::Edit,
        slide: usize,
        shape: usize,
        grid: Option<&[u32]>,
        limits: &SemanticLimits,
        payload_limit: usize,
    ) -> Result<()> {
        if self.borders.iter().any(Option::is_some) || self.fills.iter().any(Option::is_some) {
            let grid =
                grid.ok_or_else(|| error(Code::UnsupportedCapability, "the table has no grid"))?;
            super::borders::set_cells(
                native,
                slide,
                Position::new(shape),
                grid,
                self.borders,
                self.fills,
                &limits.with_staged_budget(payload_limit),
            )?;
        }
        if let Some(widths) = &self.widths {
            native
                .set_table_column_widths(slide, shape, widths)
                .map_err(|e| crate::Error::from(e).with_property_wire("colWidths"))?;
        }
        if let Some(height) = self.row_height {
            let rows = grid.map_or(0, <[u32]>::len);
            bound(
                LimitKind::ExpandedTargets,
                rows,
                limits.max_expanded_targets(),
            )?;
            native
                .set_table_row_heights(slide, shape, height)
                .map_err(|e| crate::Error::from(e).with_property_wire("rowHeight"))?;
        }
        if let Some(name) = &self.name {
            native.set_shape_name(slide, shape, name)?;
        }
        if self.style.is_some() || self.switches.iter().any(Option::is_some) {
            native.set_table_properties(slide, shape, |properties| {
                if let Some(style) = self.style {
                    properties.style_id = Some(style);
                }
                for (key, on) in TABLE_SWITCHES.iter().zip(self.switches) {
                    let Some(on) = on else {
                        continue;
                    };
                    let slot = match key {
                        TableKey::FirstRow => &mut properties.first_row,
                        TableKey::LastRow => &mut properties.last_row,
                        TableKey::FirstCol => &mut properties.first_col,
                        TableKey::LastCol => &mut properties.last_col,
                        TableKey::BandedRows => &mut properties.band_row,
                        _ => &mut properties.band_col,
                    };
                    *slot = on;
                }
            })?;
        }
        Ok(())
    }
}

impl Pptx {
    /// `add(/slide[N]/table[M], tr, {height, cols, c1…c20})`.
    pub(super) fn add_row(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let nav = Nav::new(self);
        let resolved = crate::path::resolve::get(&nav, &parent)?;
        let Item::Tree(table) = resolved.item() else {
            return Err(error(Code::UnsupportedType, "rows require a table parent"));
        };
        if table.kind != Kind::Table {
            return Err(error(Code::UnsupportedType, "rows require a table parent"));
        }
        let table = table.clone();
        let parent_path = crate::node::Project::path(&resolved).to_string();
        drop(resolved);
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let rows = table.table_grid()?.map_or(0, |grid| grid.len());
        // The grid is read only when a key checks or seeds columns.
        let columns = if node.props().iter().any(|(key, _)| {
            key.as_str()
                .get(..1)
                .is_some_and(|first| first.eq_ignore_ascii_case("c"))
        }) {
            super::columns::widths(&table)?.len()
        } else {
            0
        };
        let position = match node.placement() {
            None | Some(Placement::End) => rows,
            Some(Placement::Start) => 0,
            Some(Placement::Position(position)) => position.get().min(rows),
            Some(Placement::Before(path) | Placement::After(path)) => {
                let sibling = crate::path::resolve::get(&nav, path)?;
                let Item::Row(TableItem {
                    table: sibling_table,
                    row,
                    ..
                }) = sibling.item()
                else {
                    return Err(error(
                        Code::InvalidArgument,
                        "a row goes beside a row of the same table",
                    ));
                };
                if sibling_table.container.slide() != table.container.slide()
                    || sibling_table.handle.position() != table.handle.position()
                {
                    return Err(error(
                        Code::InvalidArgument,
                        "a row goes beside a row of the same table",
                    ));
                }
                *row as usize + usize::from(matches!(node.placement(), Some(Placement::After(_))))
            },
            Some(Placement::Into(..)) => {
                return Err(error(
                    Code::UnsupportedCapability,
                    "a row is placed at the start, the end, a position or beside a sibling",
                ));
            },
        };
        let mut height = None;
        let mut texts: Vec<String> = Vec::new();
        let mut staged = size_of::<i64>();
        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
        let mut seen = 0_u32;
        for (key, value) in node.props().iter() {
            let (index, entry) = ROW_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            let bit = 1_u32 << index;
            if seen & bit != 0 {
                return Err(error(
                    Code::InvalidArgument,
                    "a row property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            seen |= bit;
            entry.prepare(Operation::Add, value, |setter, value| {
                match (setter, value) {
                    (RowSetter::Height, Some(Scalar::Length(length))) => {
                        height = Some(length.emu());
                    },
                    (RowSetter::Cols, Some(Scalar::Int(cols))) => {
                        if usize::try_from(cols).ok() != Some(columns) {
                            return Err(error(
                                Code::InvalidValue,
                                "cols does not match the table's grid; a row has one cell per grid column",
                            )
                            .with_property_wire("cols")
                            .with_suggestion("omit cols, or add a column first"));
                        }
                    },
                    (RowSetter::Cell(column), Some(Scalar::Text(text))) => {
                        let column = usize::from(column);
                        if column >= columns {
                            return Err(error(
                                Code::OutOfRange,
                                "the seed text names a column past the table's grid",
                            )
                            .with_property_wire(entry.spec.name));
                        }
                        staged = staged.saturating_add(text.len());
                        bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                        validate_text(text).map_err(|e| e.with_property_wire(entry.spec.name))?;
                        if texts.len() <= column {
                            texts.resize(column + 1, String::new());
                        }
                        text.clone_into(&mut texts[column]);
                    },
                    _ => {},
                }
                Ok(())
            })?;
        }
        let (commit, inserted) = self
            .change_rows(
                &table,
                Change::Insert {
                    position,
                    height,
                    texts,
                },
                limits,
            )
            .map_err(|err| insertion_error(err, node.props()))?;
        let inserted = inserted
            .ok_or_else(|| error(Code::InternalError, "missing grid insertion position"))?;
        let text = format!("{parent_path}/tr[{}]", inserted.get() + 1);
        let path = Path::parse(&text)
            .map(Path::into_owned)
            .map_err(|_| error(Code::InternalError, "the row path does not parse"))?;
        Ok((commit, path))
    }

    /// A `set` on a row path; `None` for other targets.
    pub(super) fn try_set_row(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(item) = self.row_target(target)? else {
            return Ok(None);
        };
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let mut height = None;
        for (key, value) in props.iter() {
            let (_, entry) = ROW_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            entry.prepare(Operation::Set, value, |setter, value| {
                if let (RowSetter::Height, Some(Scalar::Length(length))) = (setter, value) {
                    height = Some(length.emu());
                }
                Ok(())
            })?;
        }
        let Some(height) = height else {
            return Err(error(Code::MissingProperty, "nothing to set").with_property_wire("height"));
        };
        self.change_rows(
            &item.table,
            Change::Height {
                row: item.row as usize,
                height,
            },
            limits,
        )
        .map(|(commit, _)| Some(commit))
    }

    /// A `remove` of a row path; `None` for other targets.
    pub(super) fn try_remove_row(
        &self,
        target: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        let Some(item) = self.row_target(target)? else {
            return Ok(None);
        };
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        self.change_rows(
            &item.table,
            Change::Remove {
                row: item.row as usize,
            },
            limits,
        )
        .map(|(commit, _)| Some(commit))
    }

    /// The row a path target names.
    fn row_target(&self, target: &TargetArg<'_>) -> Result<Option<TableItem>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path.path().steps().last().is_some_and(|step| {
            step.name().eq_ignore_ascii_case("tr") || step.name().eq_ignore_ascii_case("row")
        }) {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        Ok(match node.item() {
            Item::Row(item) => Some(item.clone()),
            _ => None,
        })
    }
}

/// OfficeCLI's table frame defaults (EMU).
const TABLE_X: i64 = 457_200;
const TABLE_Y: i64 = 1_600_200;
const TABLE_WIDTH: i64 = 8_229_600;
const TABLE_ROW_HEIGHT: i64 = 370_840;

impl Pptx {
    /// `add(/slide[N], table, {rows, cols, data, x, y, width, height, name})`.
    pub(super) fn add_table(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let resolved = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = resolved.item() else {
            return Err(error(
                Code::UnsupportedType,
                "tables require a slide parent",
            ));
        };
        let slide = slide.position as usize;
        drop(resolved);
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "table insertion supports end placement",
            )
            .with_suggestion("omit placement or use Placement::End"));
        }
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let request = super::write::request::Request::for_add(Kind::Table, node.props(), limits)?;
        let mut options = TableOptions::parse(node.props(), Operation::Add, limits)?;
        let TableOptions {
            rows, cols, frame, ..
        } = options;
        let data = options.data.take();
        // `data` fixes the grid, which `rows`/`cols` may only widen
        // (OfficeCLI); without data the grid is `rows` × `cols`, three by
        // three by default.
        let mut cells: Vec<Vec<String>> = match &data {
            Some(data) => data
                .split(';')
                .map(|row| row.split(',').map(|cell| cell.trim().to_owned()).collect())
                .collect(),
            None => Vec::new(),
        };
        let wanted = |value: Option<i64>| value.and_then(|value| usize::try_from(value).ok());
        let (row_count, col_count) = if data.is_some() {
            let width = cells.iter().map(Vec::len).max().unwrap_or(0);
            (
                cells.len().max(wanted(rows).unwrap_or(0)),
                width.max(wanted(cols).unwrap_or(0)),
            )
        } else {
            (wanted(rows).unwrap_or(3), wanted(cols).unwrap_or(3))
        };
        if row_count == 0 || col_count == 0 {
            return Err(error(
                Code::InvalidValue,
                "a table has at least one row and one column",
            )
            .with_property_wire("data"));
        }
        cells.resize_with(row_count, Vec::new);
        for row in &mut cells {
            row.resize(col_count, String::new());
        }
        let bounds = (
            frame[0].unwrap_or(TABLE_X),
            frame[1].unwrap_or(TABLE_Y),
            frame[2].unwrap_or(TABLE_WIDTH),
            frame[3].unwrap_or(TABLE_ROW_HEIGHT.saturating_mul(row_count as i64)),
        );
        let scene = self
            .slide_scene(slide)?
            .ok_or_else(|| error(Code::PathNotFound, "slide parent is missing"))?;
        let ordinal = scene
            .roots()
            .filter(|shape| super::steps::tree_kind(shape) == Some(Kind::Table))
            .count();
        options
            .name
            .get_or_insert_with(|| format!("Table {}", ordinal + 1));
        let source = self.editable_owner()?;
        let mut edit = self.native_edit(&source, limits)?;
        let id = edit.add_table(slide, &cells, bounds)?;
        let (position, ordinal) =
            edit.inserted_shape_location(slide, id, litchi_pptx::opened::InsertedKind::Table)?;
        let grid = options
            .needs_grid()
            .then(|| vec![col_count as u32; row_count]);
        options.apply(
            &mut edit,
            slide,
            position.get(),
            grid.as_deref(),
            limits,
            request
                .limits(super::write::request::Owner::Payload, limits)
                .max_staged_bytes(),
        )?;
        let commit = self.commit_native(source, edit)?;
        let path = Path::parse(&format!(
            "/slide[{}]/table[{}]",
            slide + 1,
            ordinal.get() + 1
        ))
        .map(Path::into_owned)
        .map_err(|_| error(Code::InternalError, "the table path does not parse"))?;
        commit
            .after
            .verify_inserted_drawing(&path, Kind::Table, id, 0)?;
        Ok((commit, path))
    }
}

impl super::Node<'_> {
    pub(crate) fn dump_table_index(&self) -> Option<&litchi_pptx::table::shape::TableIndex> {
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        tree.table_index().ok()
    }

    /// The table add verb trims each field and uses unescaped delimiters.
    pub(crate) fn table_data(&self, add: &mut Props<'static>, data: String) -> Option<()> {
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        let table = tree.table_index().ok()?;
        let options = TableOptions::parse(add, Operation::Add, &SemanticLimits::default()).ok()?;
        let cols = options.cols? as usize;
        let rows = options.rows?;
        let max = i128::from(litchi_drawingml::coordinate::MAX_EMU);
        if options
            .row_height
            .is_some_and(|h| h <= 0 || i128::from(h) * i128::from(rows) > max)
            || options.widths.is_some_and(|w| {
                w.len() != cols
                    || w.iter().any(|&v| v <= 0)
                    || w.iter().map(|&n| i128::from(n)).sum::<i128>() > max
            })
            || tree.table_grid().ok()??.iter().any(|&n| n as usize != cols)
        {
            return None;
        }
        // add defaults to a header and banded rows even if the source
        // has no tblPr. The other switches default to off.
        for name in ["firstRow", "bandedRows"] {
            if add.get(crate::Key::wire(name)).is_none() {
                add.push(crate::Key::wire(name), false);
            }
        }
        if let Some(style) = table.properties().ok()?.and_then(|p| p.style_id.as_deref())
            && let Ok(style) = style_id(style)
        {
            add.push(crate::Key::wire("style"), style);
        }
        if table.grid().ok()?.len() != rows as usize
            || (0..rows as usize).any(|row| table.cell_count(row).ok() != Some(cols))
        {
            return None;
        }
        add.push(crate::Key::wire("data"), data);
        Some(())
    }

    /// The cell texts as `data` spells them, if it can.
    pub(crate) fn table_text(&self) -> Option<String> {
        let Item::Tree(tree) = self.item() else {
            return None;
        };
        let table = tree.table_index().ok()?;
        let mut data = String::new();
        for row in 0..table.grid().ok()?.len() {
            for col in 0..table.cell_count(row).ok()? {
                let value = table.cell(row, col).ok()??.text().ok()?;
                if value.contains([',', ';', '\r', '\n']) || value.trim() != value {
                    return None;
                }
                if col > 0 {
                    data.push(',');
                } else if row > 0 {
                    data.push(';');
                }
                data.push_str(&value);
            }
        }
        Some(data)
    }
}
