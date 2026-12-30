//! Unified ODS writes over the leaf `Package::edit` transaction.
//!
//! Every verb resolves its targets against this immutable snapshot, admits
//! the unified property shape through the registry, and stages the whole
//! operation in one leaf [`litchi_ods::document::Edit`]: cell values,
//! formulas, styles and merge spans through the worksheet family (one
//! `set_cells` per sheet), sheets and rows through the leaf's provenance
//! splices, named ranges through the definitions family, annotations through
//! the annotation family and `meta.xml` through `Edit::set_metadata`. The
//! leaf commit publishes a new package; this handle never changes.

mod cells;
pub(crate) mod coalesce;
pub(super) mod date;
pub(crate) mod find;
pub(super) mod formatting;
pub(super) mod formula;
pub(crate) mod import;
mod insert;

use std::collections::BTreeMap;
use std::num::NonZeroUsize;

use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_ods::annotations::Annotation;
use litchi_ods::document::{ColumnEdit, Edit, LogicalRowOperation, SheetPosition};
use litchi_ods::model::names::{Definition, Range as NamedRange, Scope};
use litchi_ods::worksheet::{CellChange, Selector};
use litchi_ods::{Cell, Package, Row, Sheet};

use self::cells::{
    CellAssignments, MergeEdit, cell_coordinates, clear_content, merge_range, set_cells,
};
use super::layout::Changes;
use super::node::{Item, Node};
use super::spec::{COMMENT_WRITE_TABLE, CommentSetter, Kind, NAME_WRITE_TABLE, NameSetter};
use super::{Nav, Ods, OdsOwner, core_error, odf_error};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::path::PathArg;
use crate::placement::Placement;
use crate::props::{IntoProps, Props};
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::Scalar;
use litchi_ods::advanced::sheet_features::layout::Target as LayoutTarget;

/// The native proof of one unified ODS write.
pub(crate) enum Patch {
    Flat(bool),
    /// A primary document transaction.
    Document(litchi_ods::document::Patch),
    /// A `/metadata` commit of the metadata family.
    Metadata(litchi_ods::metadata::Patch),
}

impl Patch {
    pub(crate) fn is_noop(&self) -> bool {
        match self {
            Self::Document(patch) => patch.is_noop(),
            Self::Flat(changed) => !changed,
            Self::Metadata(patch) => patch.is_noop(),
        }
    }
}

/// The native proof and immutable endpoints of one unified ODS write.
pub(crate) struct Commit {
    pub(crate) before: Ods,
    pub(crate) after: Ods,
    pub(crate) patch: Patch,
    pub(crate) operations: usize,
    pub(crate) snapshot_bytes: usize,
}

/// One resolved target, owned so the write does not borrow a node.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Target {
    Workbook,
    Sheet(u32),
    Run(u32, (u32, u32), usize),
    Cell {
        sheet: u32,
        row: u32,
        column: u32,
    },
    Range {
        sheet: u32,
        rect: (u32, u32, u32, u32),
    },
    Row {
        sheet: u32,
        index: u32,
    },
    Column {
        sheet: u32,
        index: u32,
    },
    Name(usize),
    Comment(usize),
    Merge {
        sheet: u32,
        rect: (u32, u32, u32, u32),
    },
    /// A worksheet feature, written through `feature_write`.
    Feature(u32),
}

impl Target {
    fn of(node: &Node<'_>) -> Self {
        let sheet = node.sheet_position();
        match node.item() {
            Item::Workbook => Self::Workbook,
            Item::Sheet(_) => Self::Sheet(sheet),
            Item::Cell(cell) => Self::Cell {
                sheet,
                row: cell.at.0,
                column: cell.at.1,
            },
            Item::Range(range) => Self::Range {
                sheet,
                rect: range.rect,
            },
            Item::Row(row) => Self::Row {
                sheet,
                index: row.index,
            },
            Item::Column(column) => Self::Column {
                sheet,
                index: column.index,
            },
            Item::NamedRange(index) => Self::Name(*index),
            Item::Comment(comment) => Self::Comment(comment.entry),
            Item::Merge(merge) => Self::Merge {
                sheet,
                rect: merge.rect,
            },
            Item::Run { at, index, .. } => Self::Run(sheet, *at, *index),
            Item::Feature(_) => Self::Feature(sheet),
        }
    }

    fn element(self) -> Kind {
        match self {
            Self::Workbook => Kind::Workbook,
            Self::Sheet(_) => Kind::Sheet,
            Self::Run(..) => Kind::Run,
            Self::Cell { .. } => Kind::Cell,
            Self::Range { .. } => Kind::Range,
            Self::Row { .. } => Kind::Row,
            Self::Column { .. } => Kind::Column,
            Self::Name(_) => Kind::NamedRange,
            Self::Comment(_) => Kind::Comment,
            Self::Merge { .. } => Kind::MergeCell,
            Self::Feature(_) => Kind::Hyperlink,
        }
    }
}

fn refusal(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Ods)
}

fn limit(kind: LimitKind, observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind,
        observed,
        maximum,
    })
    .with_format(FileFormat::Ods)
}

/// A leaf staging failure. The leaf reports a document shape it will not
/// rewrite (dependencies, unmodeled markup) and a malformed authored value
/// with the same `InvalidFormat` it uses for corrupt input; at a write call
/// site the input already parsed, so those authored failures are re-coded as
/// `code` while keeping the typed leaf error. A typed `Refused` keeps its
/// `RefusalKind` classification.
pub(super) fn leaf(error: litchi_core::Error, code: Code) -> Error {
    match error {
        litchi_core::Error::InvalidFormat(_)
        | litchi_core::Error::ParseError(_)
        | litchi_core::Error::Unsupported(_) => core_error(error).caused_by_argument(code),
        other => core_error(other),
    }
}

/// The same caller-argument classification for the ODF-owned leaf errors.
/// Typed limits, refusals, conflicts and source publication diagnostics retain
/// their native classification and payload.
pub(super) fn odf_leaf(error: litchi_odf_common::Error, code: Code) -> Error {
    match error {
        litchi_odf_common::Error::Core(
            error @ (litchi_core::Error::InvalidFormat(_)
            | litchi_core::Error::ParseError(_)
            | litchi_core::Error::Unsupported(_)),
        ) => core_error(error).caused_by_argument(code),
        other => odf_error(other),
    }
}

impl Ods {
    /// Admit an edit: the source is current. A flat spreadsheet edits its
    /// packaged projection.
    pub(crate) fn admit_edit(&self) -> Result<()> {
        self.check_source()
    }

    /// The package one edit starts from.
    pub(crate) fn editable_package(&self) -> Result<Package> {
        self.admit_edit()?;
        self.materialized()
    }

    /// A new leaf edit over this snapshot.
    pub(super) fn leaf_edit(&self) -> Result<Edit> {
        self.editable_package()?.edit().map_err(odf_error)
    }

    /// A new handle over a committed package, keeping this handle's origin.
    /// A flat spreadsheet republishes the edit of its projection into its
    /// flat bytes, element by element.
    pub(crate) fn with_package(&self, package: Package) -> Result<Self> {
        if let OdsOwner::Flat(owner) = self.owner() {
            let options = owner.options();
            let xml = owner.projection_xml();
            let flat = xml.as_bytes();
            let flat_limits = litchi_odf_common::flat::Limits::from_options(options);
            let parts =
                litchi_odf_common::flat::Parts::split(flat, &flat_limits).map_err(odf_error)?;
            let bytes = parts
                .merge_package_projection(flat, package.as_bytes(), &flat_limits)
                .map_err(odf_error)?;
            let bytes = owner.restore_charts(bytes).map_err(odf_error)?;
            let next = Self::from_flat(bytes, &crate::OpenOptions::new().odf_options(options))?;
            return Ok(next.with_origin(self.origin()));
        }
        Self::from_package_with_options(package, self.origin(), self.odf_options())
    }

    /// Whether two handles share one immutable state.
    pub(crate) fn same_snapshot(&self, other: &Self) -> bool {
        self.same_inner(other)
    }

    /// Whether two handles publish the same exact bytes.
    pub(crate) fn same_content(&self, other: &Self) -> Result<bool> {
        if self.same_inner(other) {
            return Ok(true);
        }
        if let (Some(left), Some(right)) = (self.flat_bytes(), other.flat_bytes()) {
            return Ok(left == right);
        }
        Ok(self.materialized()?.as_bytes() == other.materialized()?.as_bytes())
    }

    /// Set properties on a path or a scoped query under the default
    /// semantic limits.
    pub(crate) fn set<'p, 'v>(
        &self,
        target: TargetArg<'p>,
        props: impl IntoProps<'v>,
    ) -> Result<Commit> {
        self.set_with_limits(target, props, &SemanticLimits::default())
    }

    /// Set cell, range, sheet, named-range, annotation or `/metadata`
    /// properties in one leaf edit.
    pub(crate) fn set_with_limits<'p, 'v>(
        &self,
        mut target: TargetArg<'p>,
        props: impl IntoProps<'v>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.admit_edit()?;
        if target.is_selector()
            && let Some(tab) = crate::path::resolve::sheet_target(&Nav::new(self), &target)?
        {
            target = tab;
        }
        let props = Props::from_props(props)?;
        if props.len() > limits.max_operations() {
            return Err(limit(
                LimitKind::Operations,
                props.len(),
                limits.max_operations(),
            ));
        }
        if let Some(commit) = super::feature_write::try_set(self, &target, &props, limits)? {
            self.check_source()?;
            return Ok(commit);
        }
        let result = if super::metadata::is_target(&target) && !is_sheet_property(&props) {
            super::metadata::set(self, &props, limits)
        } else {
            let targets = resolve(self, &target, limits)?;
            set_targets(self, &targets, &props, limits)
        };
        self.check_source()?;
        result
    }

    /// Remove under the default semantic limits.
    pub(crate) fn remove<'p>(&self, target: TargetArg<'p>) -> Result<Commit> {
        self.remove_with_limits(target, &SemanticLimits::default())
    }

    /// Remove cell content, sheets, rows, named ranges, annotations or merge
    /// spans in one leaf edit.
    pub(crate) fn remove_with_limits<'p>(
        &self,
        mut target: TargetArg<'p>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.admit_edit()?;
        if target.is_selector()
            && let Some(tab) = crate::path::resolve::sheet_target(&Nav::new(self), &target)?
        {
            target = tab;
        }
        if let Some(commit) = super::feature_write::try_remove(self, &target, limits)? {
            self.check_source()?;
            return Ok(commit);
        }
        let targets = resolve(self, &target, limits)?;
        let result = remove_targets(self, &targets, limits);
        self.check_source()?;
        result
    }

    /// Add a worksheet, a row, a named range or an annotation.
    pub(crate) fn add<'p, 'n>(
        &self,
        parent: PathArg<'p>,
        node: NewNode<'n>,
    ) -> Result<(Commit, Path<'static>)> {
        self.add_with_limits(parent, node, &SemanticLimits::default())
    }

    /// [`Self::add`] under explicit limits.
    pub(crate) fn add_with_limits<'p, 'n>(
        &self,
        parent: PathArg<'p>,
        node: NewNode<'n>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        self.admit_edit()?;
        let parent = Target::of(&crate::path::resolve::get(&Nav::new(self), &parent)?);
        let result = add(self, parent, &node, limits);
        self.check_source()?;
        result
    }

    /// Move a worksheet or a row.
    pub(crate) fn move_to<'p, 'q>(
        &self,
        path: PathArg<'p>,
        placement: Placement<'q>,
    ) -> Result<Commit> {
        self.move_to_with_limits(path, placement, &SemanticLimits::default())
    }

    /// [`Self::move_to`] under explicit limits.
    pub(crate) fn move_to_with_limits<'p, 'q>(
        &self,
        path: PathArg<'p>,
        placement: Placement<'q>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.admit_edit()?;
        let target = Target::of(&crate::path::resolve::get(&Nav::new(self), &path)?);
        let result = move_target(self, target, &placement, limits);
        self.check_source()?;
        result
    }

    /// Swap two worksheets or two rows.
    pub(crate) fn swap<'p, 'q>(&self, left: PathArg<'p>, right: PathArg<'q>) -> Result<Commit> {
        self.swap_with_limits(left, right, &SemanticLimits::default())
    }

    /// [`Self::swap`] under explicit limits.
    pub(crate) fn swap_with_limits<'p, 'q>(
        &self,
        left: PathArg<'p>,
        right: PathArg<'q>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        self.admit_edit()?;
        let nav = Nav::new(self);
        let left = Target::of(&crate::path::resolve::get(&nav, &left)?);
        let right = Target::of(&crate::path::resolve::get(&nav, &right)?);
        let result = swap_targets(self, left, right, limits);
        self.check_source()?;
        result
    }
}

fn is_sheet_property(props: &Props<'_>) -> bool {
    props
        .iter()
        .any(|(key, _)| super::layout::is_sheet_key(key.as_str()))
}

/// Resolve a path or a scoped query into owned targets.
fn resolve(file: &Ods, target: &TargetArg<'_>, limits: &SemanticLimits) -> Result<Vec<Target>> {
    let mut targets = Vec::new();
    if let Some(path) = target.path() {
        targets.push(Target::of(&crate::path::resolve::get(
            &Nav::new(file),
            path,
        )?));
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(refusal(
                Code::InvalidSelector,
                "a mutation query must not carry compile diagnostics",
            ));
        }
        for node in walk {
            if targets.len() >= limits.max_expanded_targets() {
                return Err(limit(
                    LimitKind::ExpandedTargets,
                    targets.len().saturating_add(1),
                    limits.max_expanded_targets(),
                ));
            }
            targets.push(Target::of(&node?));
        }
    } else {
        return Err(refusal(Code::InvalidArgument, "the write target is empty"));
    }
    Ok(targets)
}

/// Commit `edit` and wrap its endpoints. Named definitions that stand too
/// early for Excel move to their place, unless the edit fails with that.
pub(super) fn finish(
    file: &Ods,
    edit: Edit,
    operations: usize,
    limits: &SemanticLimits,
) -> Result<Commit> {
    if let Some(ordered) = edit.with_ordered_definitions()
        && let Ok(commit) = publish(file, ordered, operations, limits)
    {
        return Ok(commit);
    }
    publish(file, edit, operations, limits)
}

fn publish(file: &Ods, edit: Edit, operations: usize, limits: &SemanticLimits) -> Result<Commit> {
    let commit = edit.commit().map_err(odf_error)?;
    let changed = commit.diagnostics().changed();
    let calc_only = commit
        .diagnostics()
        .calc_only()
        .then(|| commit.displaced_rules().to_owned());
    let (package, patch) = commit.into_parts();
    let before = file.materialized()?.as_bytes().len();
    let snapshot_bytes = if changed {
        before.saturating_add(package.as_bytes().len())
    } else {
        0
    };
    if snapshot_bytes > limits.max_snapshot_bytes() {
        return Err(limit(
            LimitKind::SnapshotBytes,
            snapshot_bytes,
            limits.max_snapshot_bytes(),
        ));
    }
    let after = if changed {
        file.with_package(package)?
    } else {
        file.clone()
    };
    if changed && let Some(displaced) = calc_only {
        let _ = after.cache().calc_only.set(displaced);
    }
    Ok(Commit {
        before: file.clone(),
        after,
        patch: Patch::Document(patch),
        operations,
        snapshot_bytes,
    })
}

/// The exact no-op commit of this snapshot.
pub(super) fn no_op(file: &Ods, limits: &SemanticLimits) -> Result<Commit> {
    finish(file, file.leaf_edit()?, 0, limits)
}

// ---------------------------------------------------------------- set

fn set_targets(
    file: &Ods,
    targets: &[Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let Some(first) = targets.first() else {
        return no_op(file, limits);
    };
    match first.element() {
        Kind::Run => {
            let [Target::Run(sheet, at, index)] = targets else {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "set one ODS run at a time",
                ));
            };
            super::runs::set(file, *sheet, *at, *index, props, limits)
        },
        Kind::Workbook => super::settings::set(file, props, limits),
        Kind::Cell | Kind::Range => set_cells(file, targets, props, limits, Operation::Set),
        Kind::Sheet | Kind::Row | Kind::Column => set_sheet(file, targets, props, limits),
        Kind::NamedRange => set_name(file, targets, props, limits),
        Kind::Comment => set_comment(file, targets, props, limits),
        _ => Err(refusal(
            Code::UnsupportedElement,
            "ODS writes set the workbook, cells, ranges, sheets, named ranges and annotations",
        )
        .with_suggestion("see `capabilities()` for the settable ODS elements")),
    }
}

impl Ods {
    pub(super) fn maps_allowed(&self) -> bool {
        *self.cache().map_names.get_or_init(|| {
            let Ok(xml) = self.format_xml() else {
                return false;
            };
            if !xml.contains(":map") && !xml.contains(":conditional-format") {
                return false;
            }
            let common = match self.owner() {
                OdsOwner::Eager { workbook, .. } => workbook.styles_xml(),
                #[cfg(any(unix, windows))]
                OdsOwner::Source { spreadsheet, .. } => match spreadsheet.styles_xml() {
                    Ok(styles) => styles,
                    Err(_) => return false,
                },
                OdsOwner::Flat(_) => None,
            };
            litchi_ods::advanced::sheet_features::map_namespaces(xml, common)
        })
    }

    pub(super) fn cell_formats(&self, name: &str) -> Option<&litchi_ods::advanced::CellFormats> {
        use litchi_ods::advanced::CellFormats;
        let cache = self.cache();
        if let Some(all) = cache.cell_formats.get() {
            return all.as_deref();
        }
        let read = |first: bool| {
            let common = match self.owner() {
                OdsOwner::Eager { workbook, .. } => workbook.styles_xml(),
                #[cfg(any(unix, windows))]
                OdsOwner::Source { spreadsheet, .. } => spreadsheet.styles_xml().ok()?,
                OdsOwner::Flat(_) => None,
            };
            let xml = self.format_xml().ok()?;
            let limits = self.odf_options().xml_limits_value();
            if first {
                CellFormats::selected(xml, common, limits, name)
            } else {
                CellFormats::read(xml, common, limits).ok()
            }
            .map(Box::new)
        };
        if let Some(first) = cache.first_style.get_or_init(|| read(true)).as_deref()
            && first.selected_name() == Some(name)
        {
            return Some(first);
        }
        cache.cell_formats.get_or_init(|| read(false)).as_deref()
    }

    // OpenDocument 1.3 Part 3 §19.619. A row default
    // takes precedence over the column default on an unstyled cell.
    pub(super) fn default_cell_style(
        &self,
        sheet: u32,
        row: u32,
        col: u32,
    ) -> Result<Option<&str>> {
        let sheets = self.worksheets()?;
        let data = sheets
            .get(sheet as usize)
            .ok_or_else(super::node::missing_sheet)?;
        if let Some(name) = self
            .cache()
            .rows(sheets, sheet as usize)?
            .row(data, row as usize)
            .and_then(|r| r.default_cell_style_name.as_deref())
        {
            return Ok(Some(name));
        }
        let (s, c) = (sheet as usize, col as usize);
        let default = self.column_default(s, c)?;
        Ok(default.or_else(|| {
            self.cell_formats("Default")?
                .get("Default")
                .map(|_| "Default")
        }))
    }

    pub(super) fn column_default(&self, s: usize, c: usize) -> Result<Option<&str>> {
        match self.owner() {
            OdsOwner::Eager { workbook, .. } => workbook.column_default(s, c),
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => spreadsheet.column_default(s, c),
            OdsOwner::Flat(flat) => flat.column_default(s, c),
        }
        .map_err(|e| odf_leaf(e, Code::UnsupportedCapability))
    }
}

/// Stage per-sheet cell replacements through the worksheet family, in
/// batches the leaf admits.
pub(super) fn stage_cells(
    edit: &mut Edit,
    changes: BTreeMap<u32, BTreeMap<(u32, u32), Cell>>,
) -> Result<()> {
    stage_ordered_cells(edit, changes, None)
}

fn stage_ordered_cells(
    edit: &mut Edit,
    changes: BTreeMap<u32, BTreeMap<(u32, u32), Cell>>,
    order: Option<&BTreeMap<(u32, u32, u32), usize>>,
) -> Result<()> {
    edit.worksheets(|worksheets| {
        for (sheet, cells) in changes {
            let mut batch = Vec::new();
            for ((row, column), cell) in cells {
                let position = order.map_or(0, |items| items[&(sheet, row, column)]);
                batch.push(
                    CellChange::new(row as usize, column as usize, cell).with_order(position),
                );
                if batch.len() == litchi_ods::worksheet::MAX_CELL_CHANGES {
                    worksheets.set_cells(
                        Selector::Position(Position::new(sheet as usize)),
                        std::mem::take(&mut batch),
                    )?;
                }
            }
            if !batch.is_empty() {
                worksheets.set_cells(Selector::Position(Position::new(sheet as usize)), batch)?;
            }
        }
        Ok(())
    })
    .map_err(|error| odf_leaf(error, Code::InvalidValue))
}

fn single<T: Copy>(
    targets: &[Target],
    pick: impl Fn(Target) -> Option<T>,
    what: &'static str,
) -> Result<T> {
    match targets {
        [target] => pick(*target).ok_or_else(|| refusal(Code::UnsupportedElement, what)),
        _ => Err(refusal(Code::InvalidArgument, what)),
    }
}

fn set_sheet(
    file: &Ods,
    targets: &[Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let (position, target) = single(
        targets,
        |t| {
            Some(match t {
                Target::Sheet(s) => (s, LayoutTarget::Sheet),
                Target::Row { sheet, index } => (sheet, LayoutTarget::Row(index)),
                Target::Column { sheet, index } => (sheet, LayoutTarget::Column(index)),
                _ => return None,
            })
        },
        "an ODS layout edit requires one sheet, row or column",
    )?;
    let changes = Changes::parse(file, target, props, Operation::Set, position as usize)?;
    if target == LayoutTarget::Sheet {
        changes.check_visibility(file, position as usize)?;
    }
    let current = &file
        .worksheets()?
        .get(position as usize)
        .ok_or_else(super::node::missing_sheet)?
        .name;
    let name = changes.name.as_ref().unwrap_or(current);
    let mut edit = file.leaf_edit()?;
    if current != name {
        validate_sheet_name(file, Some(position as usize), name)
            .map_err(|e| e.with_property_wire(changes.name_key().unwrap_or("name")))?;
        edit.rename_sheet(current, name)
            .map_err(|error| file.structural_error(error, changes.name_key()))?;
    }
    changes.apply(&mut edit, name, target)?;
    let commit = finish(file, edit, props.len(), limits).map_err(|e| changes.refusal(e))?;
    changes.check_filter(&commit.after, name)?;
    Ok(commit)
}

/// Refuse an invalid sheet name or one another sheet holds (ODF names
/// compare as LibreOffice does: case-insensitively).
fn validate_sheet_name(file: &Ods, except: Option<usize>, name: &str) -> Result<()> {
    let invalid = name.is_empty()
        || name.chars().count() > 255
        || name.starts_with('\'')
        || name.ends_with('\'')
        || name
            .chars()
            .any(|c| matches!(c, '[' | ']' | '*' | '?' | ':' | '/' | '\\') || c.is_control());
    if invalid {
        return Err(
            refusal(Code::InvalidValue, "the ODS sheet name is invalid").with_property_wire("name")
        );
    }
    for (position, sheet) in file.worksheets()?.iter().enumerate() {
        if Some(position) != except
            && crate::path::vocabulary::Case::Caseless.matches(&sheet.name, name)
        {
            return Err(
                refusal(Code::DuplicateName, "a sheet name is already in use")
                    .with_property_wire("name"),
            );
        }
    }
    Ok(())
}

fn set_name(
    file: &Ods,
    targets: &[Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let index = single(
        targets,
        |target| match target {
            Target::Name(index) => Some(index),
            _ => None,
        },
        "an ODS named-range set requires exactly one named range",
    )?;
    let definitions = file.definitions()?;
    let current = definitions.get(index).ok_or_else(|| {
        refusal(
            Code::PathNotFound,
            "the named range is outside the workbook",
        )
    })?;
    let mut updated = current.clone();
    for (key, value) in props.iter() {
        let (_, entry) = NAME_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Ods)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        entry
            .prepare(Operation::Set, value, |setter, value| {
                let Some(Scalar::Text(text)) = value else {
                    return Err(refusal(
                        Code::InvalidValue,
                        "a named-range property requires text",
                    ));
                };
                match (setter, &mut updated) {
                    (NameSetter::Name, Definition::Range(range)) => range.name = text.to_owned(),
                    (NameSetter::Name, Definition::Expression(expression)) => {
                        expression.name = text.to_owned();
                    },
                    (NameSetter::Ref, Definition::Range(range)) => {
                        range.cell_range_address = range_address(text);
                    },
                    (NameSetter::Ref, Definition::Expression(expression)) => {
                        expression.expression = text.to_owned();
                    },
                    (NameSetter::Scope, _) => {
                        return Err(refusal(
                            Code::UnsupportedCapability,
                            "a named range's scope is fixed once added",
                        ));
                    },
                }
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Ods))?;
    }
    if updated == *current {
        return no_op(file, limits);
    }
    let mut edit = file.leaf_edit()?;
    edit.definitions(|definitions| {
        definitions
            .replace(Position::new(index), updated)
            .map(|_| ())
    })
    .map_err(|error| odf_leaf(error, Code::InvalidValue))?;
    finish(file, edit, 1, limits)
}

/// An ODF cell range address from an Excel-style one (`Sheet1!$A$1:$B$2`
/// becomes `$Sheet1.$A$1:.$B$2`); an ODF address is kept as written.
fn range_address(text: &str) -> String {
    let Some((sheet, cells)) = text.rsplit_once('!') else {
        return text.to_owned();
    };
    let name = sheet.trim_matches('\'').replace("''", "'");
    let mut out = litchi_sheet::formula::open::sheet_name(&name) + ".";
    match cells.split_once(':') {
        Some((first, last)) => {
            out.push_str(first);
            out.push_str(":.");
            out.push_str(last);
        },
        None => out.push_str(cells),
    }
    out
}

fn set_comment(
    file: &Ods,
    targets: &[Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let index = single(
        targets,
        |target| match target {
            Target::Comment(index) => Some(index),
            _ => None,
        },
        "an ODS annotation set requires exactly one annotation",
    )?;
    let annotations = super::node::annotations(file)?;
    let current = annotations
        .entries()
        .get(index)
        .ok_or_else(|| refusal(Code::PathNotFound, "the annotation is outside the workbook"))?
        .annotation();
    let mut updated = current.clone();
    apply_comment(&mut updated, props, Operation::Set, &mut None)?;
    if updated == *current {
        return no_op(file, limits);
    }
    let mut edit = file.leaf_edit()?;
    edit.annotations(|transaction| transaction.replace(index, updated))
        .map_err(|error| odf_leaf(error, Code::InvalidValue))?;
    finish(file, edit, 1, limits)
}

/// Apply annotation properties; `ref` (add only) lands in `reference`.
fn apply_comment(
    annotation: &mut Annotation,
    props: &Props<'_>,
    operation: Operation,
    reference: &mut Option<String>,
) -> Result<()> {
    for (key, value) in props.iter() {
        let (_, entry) = COMMENT_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Ods)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        entry
            .prepare(operation, value, |setter, value| {
                let text = match value {
                    Some(Scalar::Text(text)) => Some(text),
                    None => None,
                    Some(_) => {
                        return Err(refusal(
                            Code::InvalidValue,
                            "an annotation property requires text",
                        ));
                    },
                };
                match setter {
                    CommentSetter::Ref => *reference = text.map(str::to_owned),
                    CommentSetter::Author => annotation.set_creator(text),
                    CommentSetter::Date => annotation.set_date(text),
                    CommentSetter::Text => {
                        if text == Some(annotation.text().as_str()) {
                            return Ok(());
                        }
                        annotation.clear_body();
                        for line in text.unwrap_or_default().split('\n') {
                            annotation.push_paragraph(line);
                        }
                    },
                }
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Ods))?;
    }
    annotation
        .validate()
        .map_err(|error| leaf(error, Code::InvalidValue))
}

// ---------------------------------------------------------------- remove

fn remove_targets(file: &Ods, targets: &[Target], limits: &SemanticLimits) -> Result<Commit> {
    let Some(first) = targets.first() else {
        return no_op(file, limits);
    };
    match first.element() {
        Kind::Cell | Kind::Range => remove_cells(file, targets, limits),
        Kind::Sheet => {
            let position = single(
                targets,
                |target| match target {
                    Target::Sheet(position) => Some(position),
                    _ => None,
                },
                "an ODS sheet removal takes one sheet per call",
            )?;
            let sheets = file.worksheets()?;
            if sheets.len() <= 1 {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "a spreadsheet keeps at least one sheet",
                ));
            }
            let name = &sheets
                .get(position as usize)
                .ok_or_else(super::node::missing_sheet)?
                .name;
            // The projection of a flat document leaves the charts out.
            let charts = match file.owner() {
                OdsOwner::Flat(flat) => flat.charts_beside(name).map_err(odf_error)?,
                _ => Vec::new(),
            };
            let mut edit = file.leaf_edit()?;
            edit.remove_sheet_beside(name, &charts)
                .map_err(|error| file.structural_error(error, None))?;
            finish(file, edit, 1, limits)
        },
        Kind::Row | Kind::Column => {
            let (sheet, index) = single(
                targets,
                |target| match target {
                    Target::Row { sheet, index } | Target::Column { sheet, index } => {
                        Some((sheet, index))
                    },
                    _ => None,
                },
                "an ODS line removal takes one row or column per call",
            )?;
            let name = sheet_name(file, sheet)?;
            let mut edit = file.leaf_edit()?;
            if first.element() == Kind::Column {
                edit.edit_logical_column(&name, ColumnEdit::Remove(index))
            } else {
                edit.edit_logical_rows(
                    &name,
                    &[LogicalRowOperation::Remove {
                        at: index as usize,
                        count: 1,
                    }],
                )
            }
            .map_err(|error| file.structural_error(error, None))?;
            let commit = finish(file, edit, 1, limits)?;
            if !commit.patch.is_noop() {
                let lost = file.lost_drawings(sheet, &name, first.element() == Kind::Row, index);
                if !lost.is_empty() {
                    let _ = commit
                        .after
                        .cache()
                        .lost_drawings
                        .set(lost.into_boxed_slice());
                }
            }
            Ok(commit)
        },
        Kind::NamedRange => {
            let index = single(
                targets,
                |target| match target {
                    Target::Name(index) => Some(index),
                    _ => None,
                },
                "an ODS named-range removal takes one name per call",
            )?;
            let mut edit = file.leaf_edit()?;
            edit.definitions(|definitions| definitions.remove(Position::new(index)).map(|_| ()))
                .map_err(|error| odf_leaf(error, Code::UnsupportedCapability))?;
            finish(file, edit, 1, limits)
        },
        Kind::Comment => {
            let mut indexes: Vec<usize> = targets
                .iter()
                .filter_map(|target| match target {
                    Target::Comment(index) => Some(*index),
                    _ => None,
                })
                .collect();
            if indexes.len() != targets.len() {
                return Err(refusal(
                    Code::InvalidArgument,
                    "an annotation removal query must select annotations only",
                ));
            }
            indexes.sort_unstable();
            indexes.dedup();
            let mut edit = file.leaf_edit()?;
            edit.annotations(|transaction| {
                // Remove from the end so earlier indexes stay valid.
                for index in indexes.iter().rev() {
                    transaction.remove(*index)?;
                }
                Ok(())
            })
            .map_err(|error| odf_leaf(error, Code::UnsupportedCapability))?;
            finish(file, edit, indexes.len(), limits)
        },
        Kind::MergeCell => {
            let sheets = file.worksheets()?;
            let mut changes: BTreeMap<u32, BTreeMap<(u32, u32), Cell>> = BTreeMap::new();
            for target in targets {
                let Target::Merge { sheet, rect } = *target else {
                    return Err(refusal(
                        Code::InvalidArgument,
                        "a merge removal query must select merge spans only",
                    ));
                };
                let data = sheets
                    .get(sheet as usize)
                    .ok_or_else(super::node::missing_sheet)?;
                merge_range(
                    data,
                    rect,
                    MergeEdit::Range(false),
                    changes.entry(sheet).or_default(),
                )?;
            }
            let mut edit = file.leaf_edit()?;
            stage_cells(&mut edit, changes)?;
            finish(file, edit, 1, limits)
        },
        _ => Err(refusal(
            Code::UnsupportedElement,
            "ODS removes cells, ranges, sheets, rows, named ranges, annotations and merge spans",
        )),
    }
}

fn remove_cells(file: &Ods, targets: &[Target], limits: &SemanticLimits) -> Result<Commit> {
    let sheets = file.worksheets()?;
    let mut changes: BTreeMap<u32, BTreeMap<(u32, u32), Cell>> = BTreeMap::new();
    for (sheet, coordinates) in cell_coordinates(targets, limits)? {
        let data = sheets
            .get(sheet as usize)
            .ok_or_else(super::node::missing_sheet)?;
        for (row, column) in coordinates {
            let Some(existing) = data.cell(row as usize, column as usize) else {
                continue;
            };
            if matches!(targets, [Target::Cell { .. }])
                && file
                    .runs(sheet, (row, column))
                    .is_ok_and(|runs| !runs.is_empty())
            {
                let mut edit = file.leaf_edit()?;
                edit.remove_rich_cell(&data.name, (row, column))
                    .map_err(|e| odf_leaf(e, Code::UnsupportedCapability))?;
                return finish(file, edit, 1, limits);
            }
            let mut cell = existing.clone();
            cell.repeat = NonZeroUsize::MIN;
            clear_content(&mut cell);
            cell.style_name = None;
            let mut same = existing.clone();
            same.repeat = NonZeroUsize::MIN;
            if same != cell {
                changes
                    .entry(sheet)
                    .or_default()
                    .insert((row, column), cell);
            }
        }
    }
    if changes.is_empty() {
        return no_op(file, limits);
    }
    let mut edit = file.leaf_edit()?;
    stage_cells(&mut edit, changes)?;
    finish(file, edit, 1, limits)
}

fn sheet_name(file: &Ods, position: u32) -> Result<String> {
    Ok(file
        .worksheets()?
        .get(position as usize)
        .ok_or_else(super::node::missing_sheet)?
        .name
        .clone())
}

// ---------------------------------------------------------------- add

fn sheet_path(position: usize) -> Path<'static> {
    Path::from_steps([Step::new("sheet").with(Predicate::Index(Position::new(position)))])
}

fn occupied(file: &Ods, sheet: u32, row: usize, column: usize) -> Result<bool> {
    let data = file
        .worksheets()?
        .get(sheet as usize)
        .ok_or_else(super::node::missing_sheet)?;
    let Some(cell) = data.cell(row, column) else {
        return Ok(false);
    };
    if super::index::is_content(cell) {
        return Ok(true);
    }
    if !file.format_xml()?.contains("annotation") {
        return Ok(false);
    }
    let notes = super::node::annotations(file)?;
    Ok(notes.entries().iter().any(|entry| {
        let at = entry.cell();
        at.sheet() == data.name && at.row() == row && at.column() == column
    }))
}

fn add(
    file: &Ods,
    parent: Target,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let kind = node.kind_name();
    if kind.eq_ignore_ascii_case("run") || kind.eq_ignore_ascii_case("r") {
        let Target::Cell { sheet, row, column } = parent else {
            return Err(refusal(Code::UnsupportedType, "add a run under one cell"));
        };
        return super::runs::add(file, sheet, (row, column), node, limits);
    }
    if let Some((feature, implied)) = super::feature_write::feature_kind(kind, node.props()) {
        let parent = parent.feature_parent()?;
        return super::feature_write::add(file, &parent, feature, implied, node, limits);
    }
    if kind.eq_ignore_ascii_case("sheet") || kind.eq_ignore_ascii_case("worksheet") {
        return add_sheet(file, parent, node, limits);
    }
    if kind.eq_ignore_ascii_case("cell") {
        let Target::Sheet(sheet) = parent else {
            return Err(refusal(
                Code::UnsupportedType,
                "add an ODS cell under a worksheet",
            ));
        };
        if node.props().len() > limits.max_operations() {
            return Err(limit(
                LimitKind::Operations,
                node.props().len(),
                limits.max_operations(),
            ));
        }
        let mut reference = None;
        let mut props = Props::new();
        for (key, value) in node.props().iter() {
            if key.eq_ignore_ascii_case("ref") {
                if reference.is_some() {
                    return Err(refusal(Code::InvalidArgument, "a cell takes one ref"));
                }
                reference = Some(
                    value
                        .as_text()
                        .and_then(litchi_core::selector::CellRef::parse)
                        .ok_or_else(|| {
                            refusal(Code::InvalidValue, "expected an A1 cell reference")
                                .with_property_wire("ref")
                        })?,
                );
            } else {
                props.push(key.reborrow(), value.reborrow());
            }
        }
        let cell = reference.ok_or_else(|| {
            refusal(Code::InvalidArgument, "adding a cell requires ref").with_property_wire("ref")
        })?;
        let (row, column) = (cell.row(), cell.column());
        if occupied(file, sheet, row as usize, column as usize)? {
            return Err(refusal(
                Code::InvalidArgument,
                "the cell already holds a value; add never overwrites it",
            )
            .with_suggestion("set the cell's properties instead"));
        }
        let commit = set_cells(
            file,
            &[Target::Cell { sheet, row, column }],
            &props,
            limits,
            Operation::Add,
        )?;
        let path = Path::from_steps([
            Step::new("sheet").with(Predicate::Index(Position::new(sheet as usize))),
            Step::new(
                crate::format::workbook::Label::cell(column, row)
                    .as_str()
                    .to_owned(),
            ),
        ]);
        return Ok((commit, path));
    }
    let col = kind.eq_ignore_ascii_case("col") || kind.eq_ignore_ascii_case("column");
    if col || kind.eq_ignore_ascii_case("row") {
        return add_line(file, parent, node, limits, col);
    }
    if kind.eq_ignore_ascii_case("namedrange") || kind.eq_ignore_ascii_case("definedname") {
        return add_name(file, parent, node, limits);
    }
    if kind.eq_ignore_ascii_case("comment") || kind.eq_ignore_ascii_case("note") {
        return add_comment(file, parent, node, limits);
    }
    Err(refusal(
        Code::UnsupportedElement,
        "ODS adds sheets, rows, cells, named ranges and annotations",
    ))
}

fn add_sheet(
    file: &Ods,
    parent: Target,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    if parent != Target::Workbook {
        return Err(refusal(
            Code::UnsupportedType,
            "ODS sheets live directly under the workbook",
        ));
    }
    let mut changes = Changes::parse(file, LayoutTarget::Sheet, node.props(), Operation::Add, 0)?;
    let name = changes.name.take();
    let count = file.worksheet_count()?;
    let name = match name {
        Some(name) => name,
        None => {
            let mut number = count + 1;
            loop {
                let candidate = format!("Sheet{number}");
                if validate_sheet_name(file, None, &candidate).is_ok() {
                    break candidate;
                }
                number += 1;
            }
        },
    };
    validate_sheet_name(file, None, &name)?;
    let position = match node.placement() {
        None | Some(Placement::End) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => position.get(),
        Some(Placement::Before(path)) => sheet_target(file, path)?,
        Some(Placement::After(path)) => sheet_target(file, path)?.saturating_add(1),
        Some(Placement::Into(_, position)) => position.map_or(count, Position::get),
    };
    if position > count {
        return Err(refusal(
            Code::OutOfRange,
            "the ODS sheet insertion position is outside the workbook",
        ));
    }
    if limits.max_operations() < 1 {
        return Err(limit(LimitKind::Operations, 1, limits.max_operations()));
    }
    let mut edit = file.leaf_edit()?;
    if let Some(path) = node.copy_source() {
        let from = sheet_target(file, &PathArg::parse(path)?)?;
        let sheet = &file.worksheets()?[from].name;
        edit.copy_sheet(sheet, &name, SheetPosition::Index(position))
            .map_err(|e| file.structural_error(e, None))?;
    } else {
        // One empty row with one empty cell, as spreadsheet applications author
        // a new sheet: later cell writes splice rows next to it.
        let mut sheet =
            Sheet::new(name.clone()).map_err(|error| leaf(error, Code::InvalidValue))?;
        let mut row = Row::new();
        row.push_cell(Cell::empty())
            .map_err(|error| leaf(error, Code::InvalidValue))?;
        sheet
            .push_row(row)
            .map_err(|error| leaf(error, Code::InvalidValue))?;
        edit.append_sheet(&sheet)
            .map_err(|error| odf_leaf(error, Code::UnsupportedCapability))?;
        if position != count {
            edit.move_sheet(&name, SheetPosition::Index(position))
                .map_err(|error| file.structural_error(error, None))?;
        }
    }
    changes.apply(&mut edit, &name, LayoutTarget::Sheet)?;
    let commit = finish(file, edit, 1, limits).map_err(|e| changes.refusal(e))?;
    changes.check_filter(&commit.after, &name)?;
    Ok((commit, sheet_path(position)))
}

/// The position of the sheet a placement path names.
fn sheet_target(file: &Ods, path: &PathArg<'_>) -> Result<usize> {
    match Target::of(&crate::path::resolve::get(&Nav::new(file), path)?) {
        Target::Sheet(position) => Ok(position as usize),
        _ => Err(refusal(
            Code::UnsupportedType,
            "an ODS sheet placement names a sheet",
        )),
    }
}

/// The zero-based row a placement path names in `sheet`.
fn line_target(file: &Ods, sheet: u32, col: bool, path: &PathArg<'_>) -> Result<u32> {
    match Target::of(&crate::path::resolve::get(&Nav::new(file), path)?) {
        Target::Row {
            sheet: owner,
            index,
        } if !col && owner == sheet => Ok(index),
        Target::Column {
            sheet: owner,
            index,
        } if col && owner == sheet => Ok(index),
        _ => Err(refusal(
            Code::UnsupportedType,
            "ODS placement needs the same line type and sheet",
        )),
    }
}

/// The row after the last content row: where `End` inserts.
fn line_end(file: &Ods, sheet: u32, col: bool) -> Result<u32> {
    if col {
        return Ok(super::node::sheet_index(file, sheet)?
            .last_column()
            .map_or(0, |c| c + 1));
    }
    Ok(super::node::sheet_index(file, sheet)?
        .row_entries()
        .last()
        .map_or(0, |(row, _)| row + 1))
}

fn add_line(
    file: &Ods,
    parent: Target,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
    col: bool,
) -> Result<(Commit, Path<'static>)> {
    let Target::Sheet(sheet) = parent else {
        return Err(refusal(
            Code::UnsupportedType,
            "ODS rows and columns are added under a sheet",
        ));
    };
    let at = match node.placement() {
        None | Some(Placement::End) => line_end(file, sheet, col)?,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position)) => u32::try_from(position.get()).unwrap_or(u32::MAX),
        Some(Placement::Before(path)) => line_target(file, sheet, col, path)?,
        Some(Placement::After(path)) => line_target(file, sheet, col, path)?.saturating_add(1),
        Some(Placement::Into(_, position)) => match position {
            Some(position) => u32::try_from(position.get()).unwrap_or(u32::MAX),
            None => line_end(file, sheet, col)?,
        },
    };
    let target = if col {
        LayoutTarget::Column(at)
    } else {
        LayoutTarget::Row(at)
    };
    let changes = Changes::parse(file, target, node.props(), Operation::Add, sheet as usize)?;
    let name = sheet_name(file, sheet)?;
    let mut edit = file.leaf_edit()?;
    if col {
        edit.edit_logical_column(&name, ColumnEdit::Insert(at))
    } else {
        edit.edit_logical_rows(
            &name,
            &[LogicalRowOperation::Insert {
                at: at as usize,
                rows: vec![Row::new()],
            }],
        )
    }
    .map_err(|error| file.structural_error(error, None))?;
    changes.apply(&mut edit, &name, target)?;
    let path = Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet as usize))),
        if col {
            crate::node::PathStep::column("col", at).to_step()
        } else {
            Step::new("row").with(Predicate::Index(Position::new(at as usize)))
        },
    ]);
    Ok((finish(file, edit, 1, limits)?, path))
}

fn add_name(
    file: &Ods,
    parent: Target,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    if parent != Target::Workbook {
        return Err(refusal(
            Code::UnsupportedType,
            "ODS named ranges live under the workbook",
        ));
    }
    let (mut name, mut reference, mut scope) = (None, None, Scope::Global);
    for (key, value) in node.props().iter() {
        let (_, entry) = NAME_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Ods)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        entry
            .prepare(Operation::Add, value, |setter, value| {
                let Some(Scalar::Text(text)) = value else {
                    return Err(refusal(
                        Code::InvalidValue,
                        "a named-range property requires text",
                    ));
                };
                match setter {
                    NameSetter::Name => name = Some(text.to_owned()),
                    NameSetter::Ref => reference = Some(range_address(text)),
                    NameSetter::Scope => {
                        if !text.eq_ignore_ascii_case("workbook") {
                            scope = Scope::sheet(text);
                        }
                    },
                }
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Ods))?;
    }
    let (Some(name), Some(reference)) = (name, reference) else {
        return Err(refusal(
            Code::MissingProperty,
            "an ODS named range needs `name` and `ref`",
        ));
    };
    let definition = Definition::Range(
        NamedRange::new(name, reference, scope).map_err(|error| leaf(error, Code::InvalidValue))?,
    );
    let added = definition.clone();
    let mut edit = file.leaf_edit()?;
    edit.definitions(|definitions| definitions.add(definition))
        .map_err(|error| odf_leaf(error, Code::InvalidValue))?;
    let commit = finish(file, edit, 1, limits)?;
    // The names of a sheet stand before those of the workbook.
    let index = commit
        .after
        .definitions()?
        .iter()
        .rposition(|definition| *definition == added)
        .unwrap_or_default();
    let path =
        Path::from_steps([Step::new("namedrange").with(Predicate::Index(Position::new(index)))]);
    Ok((commit, path))
}

fn add_comment(
    file: &Ods,
    parent: Target,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let mut annotation = Annotation::new("");
    annotation.clear_body();
    let mut reference = None;
    apply_comment(
        &mut annotation,
        node.props(),
        Operation::Add,
        &mut reference,
    )?;
    let (sheet, row, column) = match (parent, reference) {
        (Target::Cell { sheet, row, column }, None) => (sheet, row, column),
        (Target::Sheet(sheet), Some(reference)) => {
            let cell = litchi_core::selector::CellRef::parse(&reference).ok_or_else(|| {
                refusal(Code::InvalidValue, "the annotation `ref` is not an A1 cell")
                    .with_property_wire("ref")
            })?;
            (sheet, cell.row(), cell.column())
        },
        (Target::Cell { .. }, Some(_)) => {
            return Err(refusal(
                Code::InvalidArgument,
                "an annotation added under a cell takes no `ref`",
            ));
        },
        _ => {
            return Err(refusal(
                Code::UnsupportedType,
                "ODS annotations are added under a cell, or under a sheet with `ref`",
            ));
        },
    };
    let name = sheet_name(file, sheet)?;
    let mut edit = file.leaf_edit()?;
    edit.annotations(|transaction| {
        transaction.add(&name, row as usize, column as usize, annotation)
    })
    .map_err(|error| odf_leaf(error, Code::UnsupportedCapability))?;
    let commit = finish(file, edit, 1, limits)?;
    // The new annotation's ordinal among its sheet's annotations, in
    // document order of the committed snapshot.
    let ordinal = super::node::annotations(&commit.after)?
        .entries()
        .iter()
        .filter(|entry| entry.cell().sheet() == name)
        .position(|entry| {
            entry.cell().row() == row as usize && entry.cell().column() == column as usize
        })
        .unwrap_or_default();
    let path = Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet as usize))),
        Step::new("comment").with(Predicate::Index(Position::new(ordinal))),
    ]);
    Ok((commit, path))
}

// ---------------------------------------------------------------- move / swap

fn move_target(
    file: &Ods,
    target: Target,
    placement: &Placement<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    match target {
        Target::Sheet(position) => {
            let count = file.worksheet_count()?;
            let from = position as usize;
            // Positional destinations are measured after detaching the sheet.
            let to = match placement {
                Placement::End => count - 1,
                Placement::Start => 0,
                Placement::Position(position) => position.get(),
                Placement::Before(path) => {
                    let before = sheet_target(file, path)?;
                    if before > from { before - 1 } else { before }
                },
                Placement::After(path) => {
                    let after = sheet_target(file, path)?;
                    if after >= from { after } else { after + 1 }
                },
                Placement::Into(_, position) => position.map_or(count - 1, Position::get),
            };
            if to >= count {
                return Err(refusal(
                    Code::OutOfRange,
                    "the ODS sheet destination is outside the workbook",
                ));
            }
            if to == from {
                return no_op(file, limits);
            }
            let name = sheet_name(file, position)?;
            let mut edit = file.leaf_edit()?;
            edit.move_sheet(&name, SheetPosition::Index(to))
                .map_err(|error| file.structural_error(error, None))?;
            finish(file, edit, 1, limits)
        },
        Target::Row { sheet, index } | Target::Column { sheet, index } => {
            let col = matches!(target, Target::Column { .. });
            let end = line_end(file, sheet, col)?;
            let to = match placement {
                // The end of the content rows, measured after detaching.
                Placement::End if index < end => end - 1,
                Placement::End => end,
                Placement::Start => 0,
                Placement::Position(position) => u32::try_from(position.get()).unwrap_or(u32::MAX),
                Placement::Before(path) => {
                    let before = line_target(file, sheet, col, path)?;
                    if before > index { before - 1 } else { before }
                },
                Placement::After(path) => {
                    let after = line_target(file, sheet, col, path)?;
                    if after >= index { after } else { after + 1 }
                },
                Placement::Into(_, _) => {
                    return Err(refusal(
                        Code::UnsupportedType,
                        "ODS rows and columns move within their sheet",
                    ));
                },
            };
            if to == index {
                return no_op(file, limits);
            }
            let name = sheet_name(file, sheet)?;
            let mut edit = file.leaf_edit()?;
            if col {
                edit.edit_logical_column(&name, ColumnEdit::Move { from: index, to })
            } else {
                edit.edit_logical_rows(
                    &name,
                    &[LogicalRowOperation::Move {
                        at: index as usize,
                        count: 1,
                        to: to as usize,
                    }],
                )
            }
            .map_err(|error| file.structural_error(error, None))?;
            finish(file, edit, 1, limits)
        },
        _ => Err(refusal(
            Code::UnsupportedElement,
            "ODS moves sheets, rows and columns",
        )),
    }
}

fn swap_targets(
    file: &Ods,
    left: Target,
    right: Target,
    limits: &SemanticLimits,
) -> Result<Commit> {
    match (left, right) {
        (Target::Sheet(left), Target::Sheet(right)) => {
            if left == right {
                return no_op(file, limits);
            }
            let (first, second) = (left.min(right) as usize, left.max(right) as usize);
            let first_name = sheet_name(file, first as u32)?;
            let second_name = sheet_name(file, second as u32)?;
            let mut edit = file.leaf_edit()?;
            edit.move_sheet(&second_name, SheetPosition::Index(first))
                .map_err(|error| file.structural_error(error, None))?;
            edit.move_sheet(&first_name, SheetPosition::Index(second))
                .map_err(|error| file.structural_error(error, None))?;
            finish(file, edit, 1, limits)
        },
        (
            Target::Row { sheet, index: left },
            Target::Row {
                sheet: other,
                index: right,
            },
        ) if sheet == other => {
            if left == right {
                return no_op(file, limits);
            }
            let (first, second) = (left.min(right) as usize, left.max(right) as usize);
            let name = sheet_name(file, sheet)?;
            let mut edit = file.leaf_edit()?;
            edit.edit_logical_rows(
                &name,
                &[
                    LogicalRowOperation::Move {
                        at: second,
                        count: 1,
                        to: first,
                    },
                    LogicalRowOperation::Move {
                        at: first + 1,
                        count: 1,
                        to: second,
                    },
                ],
            )
            .map_err(|error| file.structural_error(error, None))?;
            finish(file, edit, 1, limits)
        },
        _ => Err(refusal(
            Code::UnsupportedElement,
            "ODS swaps two sheets, or two rows of one sheet",
        )),
    }
}

#[cfg(test)]
mod tests {
    use super::{leaf, odf_leaf, range_address};
    use crate::error::{Code, Source};

    #[test]
    fn typed_odf_errors_keep_their_classification() {
        let refusal = odf_leaf(
            litchi_odf_common::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "set_feature",
                "the target does not accept this feature",
            ),
            Code::InvalidValue,
        );
        assert_eq!(refusal.code(), Code::UnsupportedType);
        assert!(matches!(refusal.leaf(), Source::Odf(_)));

        let conflict = odf_leaf(
            litchi_odf_common::Error::patch_conflict("set_feature", "the package base differs"),
            Code::UnsupportedCapability,
        );
        assert_eq!(conflict.code(), Code::InvalidInput);
        assert!(matches!(conflict.leaf(), Source::Odf(_)));
    }

    #[test]
    fn typed_core_refusals_keep_their_classification() {
        let refusal = leaf(
            litchi_core::Error::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "set_feature",
                "the operation is unavailable",
            )),
            Code::InvalidValue,
        );
        assert_eq!(refusal.code(), Code::UnsupportedCapability);
        assert!(matches!(refusal.leaf(), Source::Core(_)));
    }

    #[test]
    fn excel_range_addresses_become_odf_addresses() {
        assert_eq!(range_address("Sheet1!$A$1:$B$2"), "$Sheet1.$A$1:.$B$2");
        assert_eq!(range_address("'My Sheet'!$C$3"), "$'My Sheet'.$C$3");
        assert_eq!(range_address("$Sheet1.$A$1"), "$Sheet1.$A$1");
    }
}
