//! Resolve structural table edits against one physical native table.
use super::super::elements::{Element, table};
use super::super::spec::{CELL_WRITE_TABLE, COLUMN_WRITE_TABLE, ROW_WRITE_TABLE};
use super::{Kind, Node, Plan, Ppt, WriteCommit, elements::Action, unsupported_target};
use crate::{
    Code, Error, Result,
    placement::Placement,
    registry::Operation,
    transaction::{LimitKind, SemanticLimits},
    value::Scalar,
};
use litchi_core::{FileFormat, Position};
use litchi_ppt::slide_order::TableChange;

/// PPT separates paragraphs with CR. Preserve a producer's literal LF
/// when a caller writes back the text reported by the reader.
pub(super) fn cell_text(text: String, current: Option<&str>) -> String {
    if text.contains('\n') && current != Some(text.as_str()) {
        text.replace("\r\n", "\r").replace('\n', "\r")
    } else {
        text
    }
}

pub(super) fn hidden_appearance(key: &str) -> Error {
    Error::new(Code::UnsupportedProperty,
        "formatting would lose a hidden table edge. Split the merged cells or format them in PowerPoint")
        .with_format(FileFormat::Ppt).with_property_wire(key)
}

// Older frame-only resizes left the native row minimums in child space.
// PowerPoint uses those minimums even if the slide anchor is already right.
pub(super) fn stale_row(node: &Node<'_>) -> Result<Option<litchi_ppt::slide_order::DrawingChange>> {
    use litchi_ppt::odraw::{
        Limits, RecordKind,
        prop::{Id, Props},
    };
    let Some(target) = node.native_shape_target() else {
        return Ok(None);
    };
    let table = table(node)?;
    let reader = node.file().reader()?;
    let Some(page) = reader.slide_at(target.slide().get())? else {
        return Ok(None);
    };
    let Some(art) = page.officeart_drawing()? else {
        return Ok(None);
    };
    let Some(shape) = art.shapes().iter().find(|s| s.id() == table.id()) else {
        return Ok(None);
    };
    if shape
        .group_bounds()
        .is_none_or(|b| b.bottom.checked_sub(b.top) == Some(table.height()))
    {
        return Ok(None);
    }
    let Some(opt) = shape
        .meta()
        .find(RecordKind::TertiaryOpt)
        .map_err(litchi_ppt::Error::from)?
    else {
        return Ok(None);
    };
    if opt.instance() != 2 {
        return Ok(None);
    }
    let props = Props::parse_with_duplicate_ids(&opt, Limits::default())
        .map_err(litchi_ppt::Error::from)?;
    if let Some(rows) = props.get_array(Id::GroupTableRowProperties)
        && rows.element_size() == 4
        && usize::from(rows.element_count()) == table.rows()
    {
        for (i, (value, expected)) in rows.elements().zip(table.row_heights()).enumerate() {
            if value != expected.to_le_bytes() {
                return Ok(Some(litchi_ppt::slide_order::DrawingChange::ResizeRow(
                    Position::new(i),
                    expected,
                )));
            }
        }
    }
    Ok(None)
}

pub(super) fn local_size(node: &Node<'_>, row: bool, n: i32) -> Result<i32> {
    let scale = super::super::elements::band_scale(node, row)
        .ok_or_else(|| unsupported_target("repair the missing group bounds in PowerPoint"))?;
    let local = (f64::from(n) / scale).round();
    if !(1.0..=f64::from(i32::MAX)).contains(&local) {
        return Err(super::invalid_geometry(
            "the size is outside the group coordinate range",
        ));
    }
    Ok(local as i32)
}

/// The source-order path includes every group, so sibling tables with
/// the same kind-specific ordinal have distinct selection identities.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(super) struct Address {
    pub root: super::NativeTarget,
    path: std::sync::Arc<[usize]>,
}

impl Address {
    pub(super) fn members(&self) -> &[usize] {
        &self.path[1..]
    }
}

pub(super) fn target(node: &Node<'_>) -> Result<Address> {
    let item = node
        .shape_item()
        .ok_or_else(|| unsupported_target("select a native PPT table"))?;
    Ok(Address {
        root: super::NativeTarget::new(Position::new(item.slide), Position::new(item.path[0])),
        path: item.path.clone(),
    })
}

fn publish(
    file: &Ppt,
    node: &Node<'_>,
    change: TableChange,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let target = target(node)?;
    super::bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    super::bound(
        LimitKind::StagedBytes,
        size_of_val(&target.root) + size_of_val(&change),
        limits.max_staged_bytes(),
    )?;
    let native = super::stage_structural(file, 1, limits, |edit| {
        edit.change_table_at(target.root, target.members(), change, None, &[])
    })?;
    file.check_source_for_write()?;
    super::finish_commit(file, native, limits)
}

pub(super) fn remove(
    file: &Ppt,
    nodes: &[Node<'_>],
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let [node] = nodes else {
        return Err(unsupported_target(
            "remove one PPT table row or column at a time",
        ));
    };
    let change = match node.element_item() {
        Some(Element::Row { row, .. }) => TableChange::RemoveRow(Position::new(*row)),
        Some(Element::Column { column, .. }) => TableChange::RemoveColumn(Position::new(*column)),
        _ => return Err(unsupported_target("remove a whole table row or column")),
    };
    publish(file, node, change, limits)
}

pub(super) fn insert(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    kind: Kind,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    if parent.element() != Kind::Table {
        return Err(unsupported_target(
            "insert a row or column under a native PPT table",
        ));
    }
    let table = table(parent)?;
    let row = kind == Kind::Row;
    let target = target(parent)?;
    let end = if row { table.rows() } else { table.columns() };
    let at = match node.placement() {
        None | Some(Placement::End) => Position::new(end),
        Some(Placement::Start) => Position::new(0),
        Some(Placement::Position(p)) if row => Position::new(p.get().min(end)),
        Some(Placement::Before(path) | Placement::After(path)) if row => {
            let sibling = crate::path::resolve::get(&super::Nav::new(file), path)?;
            let Some(Element::Row { row, .. }) = sibling
                .element_item()
                .filter(|_| self::target(&sibling).is_ok_and(|s| s == target))
            else {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "select a sibling row in the same table",
                )
                .with_format(FileFormat::Ppt));
            };
            Position::new(*row + usize::from(matches!(node.placement(), Some(Placement::After(_)))))
        },
        Some(Placement::Position(p)) if p.get() <= end => *p,
        Some(Placement::Position(_)) => {
            return Err(super::out_of_range("position is outside the table"));
        },
        _ => {
            return Err(unsupported_target(
                "use start, end or a position for a table insertion",
            ));
        },
    };
    super::bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    let base = size_of_val(&target.root) + size_of::<TableChange>();
    let authored = super::authored_charge(node.props(), 1, limits)?;
    let mut staged = base.saturating_add(authored);
    let mut size = None;
    let mut texts = Vec::new();
    let mut seen = 0u32;
    let mut covered = None;
    let change = if row {
        TableChange::InsertRow(at)
    } else {
        TableChange::InsertColumn(at)
    };
    for (key, value) in node.props().iter() {
        let (index, entry) = if row {
            ROW_WRITE_TABLE.resolve(key.as_str())
        } else {
            COLUMN_WRITE_TABLE.resolve(key.as_str())
        }
        .map_err(|e| {
            e.with_format(FileFormat::Ppt)
                .with_property_wire(key.as_str().to_owned())
        })?;
        if seen & (1 << index) != 0 {
            return Err(
                Error::new(Code::InvalidArgument, "a table property was assigned twice")
                    .with_format(FileFormat::Ppt)
                    .with_property_wire(entry.spec.name),
            );
        }
        seen |= 1 << index;
        entry
            .prepare(Operation::Add, value, |col, v| {
                match v {
                    Some(Scalar::Length(len)) => {
                        let units = super::master_from_emu(len.emu(), entry.spec.name)?;
                        size = Some(i32::try_from(units).ok().filter(|n| *n > 0).ok_or_else(
                            || super::invalid_geometry("expected a positive table dimension"),
                        )?);
                    },
                    Some(Scalar::Int(n)) if usize::try_from(n).ok() != Some(table.columns()) => {
                        return Err(super::invalid_geometry("cols must match the table grid"));
                    },
                    Some(Scalar::Text(text)) => {
                        if col >= table.columns() {
                            return Err(super::out_of_range("seed text is past the last column"));
                        }
                        // A column seed must fit every row. Check all keys
                        // before reporting a skipped assignment.
                        let pos = at.get();
                        if !text.is_empty()
                            && let Some((r, c, ..)) =
                                change.inserted_merges(table).find(|&(r, c, w, _)| {
                                    !row || ((r < pos || c < col) && (c..c + w).contains(&col))
                                })
                        {
                            covered = Some((key.as_str(), r + 1, c + 1));
                        }
                        if !row {
                            staged = staged.saturating_add(
                                text.len().saturating_mul(table.rows().saturating_sub(1)),
                            );
                        }
                        super::bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
                        if texts.len() <= col {
                            texts.resize(col + 1, String::new());
                        }
                        texts[col] = cell_text(text.to_owned(), None);
                    },
                    _ => {},
                }
                Ok(())
            })
            .map_err(|e| {
                e.with_format(FileFormat::Ppt)
                    .with_property_wire(entry.spec.name)
            })?;
    }
    super::bound(LimitKind::StagedBytes, staged, limits.max_staged_bytes())?;
    if let Some((key, r, c)) = covered {
        return Err(Error::new(
            Code::UnsupportedProperty,
            format!("the merge at tr[{r}]/tc[{c}] covers this insertion. Omit the seed text or edit that cell"),
        )
        .with_format(FileFormat::Ppt)
        .with_property_wire(key));
    }
    let size = size.map(|n| local_size(parent, row, n)).transpose()?;
    let native = super::stage_structural(file, 1, limits, |edit| {
        let seeds = texts.iter().map(String::as_str).collect::<Vec<_>>();
        edit.change_table_at(target.root, target.members(), change, size, &seeds)
    })?;
    let path = crate::path::Path::from_steps(
        parent
            .steps()
            .iter()
            .cloned()
            .map(|step| step.to_step())
            .chain(std::iter::once(
                crate::node::PathStep::at(kind.name(), at).to_step(),
            )),
    );
    Ok((super::finish_commit(file, native, limits)?, path))
}

pub(super) fn merge(nodes: &[Node<'_>], props: &crate::props::Props<'_>) -> Result<Vec<Plan>> {
    let [node] = nodes else {
        return Err(unsupported_target("select one top-left cell to merge"));
    };
    let Some(Element::Cell { row, column, .. }) = node.element_item() else {
        return Err(unsupported_target("select a table cell"));
    };
    let table = table(node)?;
    let Some((width, height)) = table.cell_span(*row, *column) else {
        return Err(unsupported_target(
            "select the top-left cell of the merged region",
        ));
    };
    let mut spans = [None, None];
    let mut property = None;
    let mut mixed = false;
    for (key, value) in props.iter() {
        let (_, entry) = CELL_WRITE_TABLE.resolve(key.as_str())?;
        let axis = match entry.spec.name {
            "rowspan" => 0,
            "colspan" => 1,
            _ => {
                mixed = true;
                continue;
            },
        };
        property.get_or_insert((entry.spec.name, key.as_str()));
        entry
            .prepare(Operation::Set, value, |_, scalar| {
                let bad = || {
                    Error::new(
                        Code::InvalidValue,
                        "a table span needs one positive integer",
                    )
                    .with_format(FileFormat::Ppt)
                };
                let Some(Scalar::Int(n)) = scalar else {
                    return Err(bad());
                };
                if spans[axis]
                    .replace(usize::try_from(n).ok().filter(|&n| n > 0).ok_or_else(bad)?)
                    .is_some()
                {
                    return Err(bad());
                }
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Ppt))?;
    }
    let (property, spelling) = property.ok_or_else(|| unsupported_target("select a cell span"))?;
    if mixed {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "set table cell spans separately from content and formatting",
        )
        .with_format(FileFormat::Ppt)
        .with_property_wire(spelling));
    }
    let change = TableChange::Merge {
        row: Position::new(*row),
        column: Position::new(*column),
        rows: spans[0].unwrap_or(height),
        columns: spans[1].unwrap_or(width),
    };
    Ok(vec![Plan::Element(Action::Table(
        target(node)?,
        change,
        property,
    ))])
}

/// Attribute a layout refusal to the size or span that requested it. A
/// failed native operation still aborts this entire staging transaction.
pub(super) fn stage(mut action: Action, edit: &mut litchi_ppt::package::edit::Edit) -> Result<()> {
    use litchi_ppt::slide_order::DrawingChange;
    if let Action::CellRun(run) = &mut action {
        let key = std::mem::take(&mut run.key);
        return action
            .stage(edit)
            .map_err(|e| super::presentation::named_error(super::native_edit_error(e), &key));
    }
    let property = match &action {
        Action::Table(_, _, key) => *key,
        Action::Size(_, DrawingChange::ResizeRow(..)) => "height",
        Action::Size(_, DrawingChange::ResizeColumn(..)) => "width",
        _ => return action.stage(edit).map_err(super::native_edit_error),
    };
    action.stage(edit).map_err(|e| {
        use litchi_ppt::{
            package::edit::Error::Native,
            slide_order::{Error::Refused, Refusal},
        };
        let code = match &e {
            Native(Refused(Refusal::UnsupportedElement { .. })) => Code::UnsupportedProperty,
            Native(Refused(Refusal::InvalidElementValue { .. })) => Code::InvalidValue,
            _ => return super::native_edit_error(e),
        };
        super::native_edit_error(e)
            .caused_by_argument(code)
            .with_property_wire(property)
    })
}

#[derive(Clone, Debug)]
pub(super) struct CellRun {
    pub table: Address,
    pub cell: (Position, Position),
    pub change: litchi_ppt::slide_order::TableRun,
    pub key: String,
}

pub(super) fn run_key(props: &crate::Props<'_>, text: Option<&str>) -> Result<String> {
    let key = props
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("text"))
        .or_else(|| props.iter().next())
        .ok_or_else(|| unsupported_target("select a run property"))?
        .0
        .as_str();
    if text.is_some_and(|s| {
        s.chars()
            .any(|c| c < ' ' && c != '\t' || matches!(c, '\u{fffe}' | '\u{ffff}'))
    }) {
        return Err(super::elements::invalid(
            "run text cannot contain line breaks or invalid XML characters",
        )
        .with_property_wire(key));
    }
    Ok(key.to_owned())
}
