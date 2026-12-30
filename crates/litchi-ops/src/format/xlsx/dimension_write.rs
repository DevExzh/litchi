//! Bounded XLSX row and column property writes.
//!
//! This route resolves a row or column selector against the immutable
//! owner and stages every match in one native
//! workbook transaction.  The native leaf remains responsible for worksheet
//! protection, markup-compatibility fences and the exact SpreadsheetML
//! rewrite.

mod normal;

use std::collections::HashSet;
use std::collections::TryReserveError;

use litchi_core::FileFormat;
use litchi_xlsx::{self as xlsx, HeightAt, RowAt, WidthAt};

use super::node::Node;
use super::spec::{COLUMN_WRITE_TABLE, Kind, ROW_WRITE_TABLE};
use super::write::{Commit, edit_with_snapshot_limit};
use super::{Nav, Xlsx};
use crate::error::{Code, Error, Result};
use crate::format::workbook::dimensions::Setter;
use crate::node::spec::PropSpec;
use crate::props::{Key, PropValue, Props};
use crate::registry::{Access, Constraint, Entry, Operation};
use crate::target::TargetArg;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::{Length, LengthContext, Scalar, ValueType};

static AUTOFIT: Entry<()> = Entry {
    spec: super::spec::write_only("autofit", ValueType::Bool),
    access: Access::Set(()),
    clear: false,
    constraint: Constraint::None,
};

pub(crate) static COLUMN_CAPABILITY_PROPS: &[PropSpec] = &{
    let p = crate::format::workbook::dimensions::COLUMN_CAPABILITY_PROPS;
    let mut width = p[0];
    let mut hidden = p[1];
    let mut name = super::spec::write_only("name", ValueType::Text);
    width.access.add = true;
    hidden.access.add = true;
    name.access.add = true;
    [
        width,
        hidden,
        p[2],
        p[3],
        p[4],
        p[5],
        AUTOFIT.readable(),
        name,
        super::spec::COLUMN_PROPS[5],
    ]
};

const WRITE_ENTRY_OVERHEAD: usize = 64;

#[derive(Debug, Default)]
struct RowAssignments {
    height: Option<Option<f64>>,
    hidden: Option<Option<bool>>,
    outline_level: Option<Option<i32>>,
    collapsed: Option<Option<bool>>,
}

#[derive(Debug, Default)]
struct ColumnAssignments {
    width: Option<Option<f64>>,
    autofit: Option<bool>,
    format: Option<(String, Option<Box<str>>)>,
    hidden: Option<Option<bool>>,
    outline_level: Option<Option<i32>>,
    collapsed: Option<Option<bool>>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
enum DimensionKind {
    Row,
    Column,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
struct DimensionTarget {
    kind: DimensionKind,
    sheet: usize,
    index: u32,
}

struct ResolvedDimensions {
    kind: DimensionKind,
    targets: Vec<DimensionTarget>,
}

enum DimensionAssignments {
    Row(RowAssignments),
    Column(ColumnAssignments),
}

/// Try the row/column property route.
///
/// `Ok(None)` means that the target belongs to another mutation family.  A
/// selector whose first match is a cell, sheet or other unrelated element is
/// left for that family's adapter; once a row or column match is observed,
/// later mixed matches are refused so a partial dimension write cannot fall
/// through to a different editor.
pub(crate) fn try_set_dimensions(
    file: &Xlsx,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Commit>> {
    if direct_cell_or_range_path(target) {
        return Ok(None);
    }

    file.check_source_for_replay()?;
    let result = (|| {
        let Some(resolved) = resolve_targets(file, target, limits)? else {
            return Ok(None);
        };
        let (charge, assignments) = match resolved.kind {
            DimensionKind::Row => {
                let assignments = admit_rows(props)?;
                (
                    row_charge(&assignments, limits)?,
                    DimensionAssignments::Row(assignments),
                )
            },
            DimensionKind::Column => {
                let assignments = admit_columns(file, props, Some(limits))?;
                (
                    column_charge(&assignments, limits)?,
                    DimensionAssignments::Column(assignments),
                )
            },
        };
        check_target_count(resolved.targets.len(), charge, limits)?;

        let source = file.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
        let mut edit = edit_with_snapshot_limit(&source, limits.max_snapshot_bytes())?;
        match &assignments {
            DimensionAssignments::Row(assignments) => {
                apply_rows(&mut edit, &resolved.targets, assignments)?;
            },
            DimensionAssignments::Column(assignments) => {
                apply_columns(&source, &mut edit, &resolved.targets, assignments)?;
            },
        }
        let format = match &assignments {
            DimensionAssignments::Column(a) => a.format.as_ref(),
            _ => None,
        };
        let result = if let Some((_, code)) = format {
            let targets = resolved
                .targets
                .iter()
                .map(|t| {
                    let column = litchi_sheet::Column::new(t.index)
                        .map_err(|_| out_of_range("invalid column"))?;
                    Ok((t.sheet, column))
                })
                .collect::<Result<Vec<_>>>()?;
            edit.commit_column_format(&targets, code.as_deref())
        } else {
            edit.commit()
        };
        let native = result.map_err(|err| {
            if let Some((key, _)) = format
                && matches!(
                    err,
                    xlsx::Error::ColumnEditBlocked { .. }
                        | xlsx::Error::Unsupported { .. }
                        | xlsx::Error::EditBlocked { .. }
                )
            {
                return Error::new(Code::UnsupportedProperty, err.to_string())
                    .with_property_wire(key.as_str());
            }
            if matches!(
                err,
                xlsx::Error::RowEditBlocked {
                    reason: xlsx::RowEditBlock::ProtectedSheet,
                    ..
                } | xlsx::Error::ColumnEditBlocked {
                    reason: xlsx::ColumnEditBlock::ProtectedSheet,
                    ..
                }
            ) && let Some((key, _)) = props.iter().next()
            {
                // The refused key lets a batch skip it in warning mode.
                return property_error(Error::from(err), key);
            }
            if matches!(err, xlsx::Error::ColumnEditBlocked { .. })
                && let Some((key, _)) = props
                    .iter()
                    .find(|(k, _)| k.as_str().eq_ignore_ascii_case(AUTOFIT.spec.name))
            {
                return property_error(Error::new(Code::UnsupportedProperty, err.to_string()), key);
            }
            native_error(err)
        })?;
        Commit::from_native_with_limit(file, source, native, limits.max_snapshot_bytes()).map(Some)
    })();
    file.check_source_for_replay()?;
    result
}

impl Xlsx {
    /// Assign row or column properties through one source-fenced native edit.
    pub(crate) fn try_set_dimensions(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<Commit>> {
        try_set_dimensions(self, target, props, limits)
    }
}

fn resolve_targets(
    file: &Xlsx,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Option<ResolvedDimensions>> {
    if direct_cell_or_range_path(target) {
        return Ok(None);
    }

    let nav = Nav::new(file);
    if let Some(path) = target.path() {
        // A whole band need not have any stored rows or columns. Resolve
        // the sheet once, then apply the ordinary per-coordinate editor.
        if let [sheet, band] = path.path().steps()
            && path.is_absolute()
            && band.predicates().is_empty()
            && band.name().contains(':')
        {
            let mut layout = xlsx::workbook::settings::SheetLayout::default();
            let (kind, first, last) = if layout.repeat_columns(band.name())
                && let Some((a, b)) = layout.title_columns
            {
                (DimensionKind::Column, a.get(), b.get())
            } else if layout.repeat_rows(band.name())
                && let Some((a, b)) = layout.title_rows
            {
                (DimensionKind::Row, a.get(), b.get())
            } else {
                return Ok(None);
            };
            let parent = litchi_core::selector::Path::from_steps([sheet.clone()]);
            let node = crate::path::resolve::get(&nav, &parent.into())?;
            if node.element() != Kind::Sheet {
                return Ok(None);
            }
            let count = (last - first + 1) as usize;
            if count > limits.max_expanded_targets() {
                return Err(expanded_limit(count, limits.max_expanded_targets()));
            }
            let sheet = node.sheet_position();
            let targets = (first..=last)
                .map(|index| DimensionTarget { kind, sheet, index })
                .collect();
            return Ok(Some(ResolvedDimensions { kind, targets }));
        }
        let node = crate::path::resolve::get(&nav, path)?;
        let Some((kind, target)) = node_target(node)? else {
            return Ok(None);
        };
        return Ok(Some(ResolvedDimensions {
            kind,
            targets: vec![target],
        }));
    }

    let Some(query) = target.query() else {
        return Err(
            Error::new(Code::InvalidArgument, "the mutation target is empty")
                .with_format(FileFormat::Xlsx),
        );
    };
    let walk = crate::query::run(nav, query)?;
    if !walk.plan().diagnostics().is_empty() {
        return Err(Error::new(
            Code::InvalidSelector,
            "the mutation selector contains an unsupported predicate",
        )
        .with_format(FileFormat::Xlsx));
    }

    let mut kind = None;
    let mut targets = Vec::new();
    let mut seen = HashSet::new();
    let mut matched = false;
    for node in walk {
        let node = node?;
        matched = true;
        let Some((node_kind, target)) = node_target(node)? else {
            // Do not walk an unrelated selector merely to prove that it has
            // no row/column match. Its own adapter is the authority for that
            // family and will apply its own expansion budget.
            if kind.is_none() {
                return Ok(None);
            }
            return Err(mixed_selector());
        };
        if let Some(previous) = kind {
            if previous != node_kind {
                return Err(mixed_selector());
            }
        } else {
            kind = Some(node_kind);
        }
        append_target(&mut targets, &mut seen, target, limits)?;
    }
    file.check_source_for_replay()?;
    if !matched {
        return Err(Error::new(
            Code::ZeroMatches,
            "the mutation selector matched no element",
        )
        .with_format(FileFormat::Xlsx));
    }
    let Some(kind) = kind else {
        return Ok(None);
    };
    targets.sort_unstable();
    Ok(Some(ResolvedDimensions { kind, targets }))
}

fn node_target(node: Node<'_>) -> Result<Option<(DimensionKind, DimensionTarget)>> {
    let kind = match node.element() {
        Kind::Row => DimensionKind::Row,
        Kind::Column => DimensionKind::Column,
        _ => return Ok(None),
    };
    let number = node.number().ok_or_else(|| {
        Error::new(
            Code::InvalidPath,
            "the resolved XLSX dimension has no coordinate",
        )
        .with_format(FileFormat::Xlsx)
    })?;
    let index = number.checked_sub(1).ok_or_else(|| {
        Error::new(
            Code::InvalidPath,
            "the resolved XLSX dimension coordinate is invalid",
        )
        .with_format(FileFormat::Xlsx)
    })?;
    Ok(Some((
        kind,
        DimensionTarget {
            kind,
            sheet: node.sheet_position(),
            index,
        },
    )))
}

fn append_target(
    targets: &mut Vec<DimensionTarget>,
    seen: &mut HashSet<DimensionTarget>,
    target: DimensionTarget,
    limits: &SemanticLimits,
) -> Result<()> {
    if seen.contains(&target) {
        return Ok(());
    }
    let observed = targets
        .len()
        .checked_add(1)
        .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
    if observed > limits.max_expanded_targets() {
        return Err(expanded_limit(observed, limits.max_expanded_targets()));
    }
    targets
        .try_reserve(1)
        .map_err(|source| allocation("XLSX dimension write targets", source))?;
    seen.try_reserve(1)
        .map_err(|source| allocation("XLSX dimension write target identities", source))?;
    seen.insert(target);
    targets.push(target);
    Ok(())
}

fn direct_cell_or_range_path(target: &TargetArg<'_>) -> bool {
    target.path().is_some_and(|path| {
        path.path().steps().len() > 1
            && path
                .path()
                .steps()
                .last()
                .is_some_and(|step| step.cell_range().is_some())
    })
}

fn mixed_selector() -> Error {
    Error::new(
        Code::UnsupportedElement,
        "an XLSX dimension selector cannot mix rows, columns or other elements",
    )
    .with_format(FileFormat::Xlsx)
}

fn check_target_count(
    count: usize,
    per_target_charge: usize,
    limits: &SemanticLimits,
) -> Result<()> {
    if count > limits.max_expanded_targets() {
        return Err(expanded_limit(count, limits.max_expanded_targets()));
    }
    let staged = count.saturating_mul(per_target_charge);
    if staged > limits.max_staged_bytes() {
        return Err(staged_limit(staged, limits.max_staged_bytes()));
    }
    Ok(())
}

fn row_charge(assignments: &RowAssignments, limits: &SemanticLimits) -> Result<usize> {
    // Charge the logical staged representation, rather than a native XML
    // rewrite whose size depends on source spelling and compaction.  Resets
    // still consume their field slot, so null cannot evade the budget.
    let payload = assignments.height.is_some() as usize * size_of::<f64>()
        + assignments.hidden.is_some() as usize * size_of::<bool>()
        + assignments.outline_level.is_some() as usize * size_of::<i32>()
        + assignments.collapsed.is_some() as usize * size_of::<bool>();
    payload
        .checked_add(WRITE_ENTRY_OVERHEAD)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))
}

fn column_charge(assignments: &ColumnAssignments, limits: &SemanticLimits) -> Result<usize> {
    let payload = (assignments.width.is_some() || assignments.autofit == Some(true)) as usize
        * size_of::<f64>()
        + assignments.autofit.is_some() as usize * size_of::<bool>()
        + assignments.hidden.is_some() as usize * size_of::<bool>()
        + assignments.outline_level.is_some() as usize * size_of::<i32>()
        + assignments.collapsed.is_some() as usize * size_of::<bool>();
    payload
        .checked_add(WRITE_ENTRY_OVERHEAD)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))
}

fn admit_rows(props: &Props<'_>) -> Result<RowAssignments> {
    let mut assignments = RowAssignments::default();
    for (key, value) in props.iter() {
        let (_, entry) = ROW_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|error| property_error(error, key))?;
        let entry = *entry;
        entry
            .prepare(Operation::Set, value, |setter, value| {
                match setter {
                    Setter::Size => {
                        assign_once(&mut assignments.height, entry.spec.name)?;
                        assignments.height = Some(match value {
                            None => None,
                            Some(Scalar::Length(value)) => Some(value.points()),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                    Setter::Hidden => {
                        assign_once(&mut assignments.hidden, entry.spec.name)?;
                        assignments.hidden = Some(match value {
                            None => None,
                            Some(Scalar::Bool(value)) => Some(value),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                    Setter::Outline => {
                        assign_once(&mut assignments.outline_level, entry.spec.name)?;
                        assignments.outline_level = Some(match value {
                            None => None,
                            Some(Scalar::Int(value)) => Some(
                                i32::try_from(value)
                                    .map_err(|_| invalid_property(entry.spec.name))?,
                            ),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                    Setter::Collapsed => {
                        assign_once(&mut assignments.collapsed, entry.spec.name)?;
                        assignments.collapsed = Some(match value {
                            None => None,
                            Some(Scalar::Bool(value)) => Some(value),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                }
                Ok(())
            })
            .map_err(|error| property_error(error, key))?;
    }
    Ok(assignments)
}

// The stored width includes the padding on both sides. Excel renders it
// in pixels at 96 dpi using the maximum digit width of the Normal font
// (ECMA-376 Part 1 §18.3.1.13). Bare numbers already include that padding.
fn physical_width(file: &Xlsx, value: &PropValue<'_>) -> Result<Option<PropValue<'static>>> {
    let length = match value {
        PropValue::Length(length) => *length,
        PropValue::Text(text) if text.trim_end().ends_with(|c: char| c.is_ascii_alphabetic()) => {
            Length::parse_in(text, LengthContext::Extent).map_err(|_| invalid_property("width"))?
        },
        _ => return Ok(None),
    };
    if length < Length::ZERO {
        return Err(invalid_property("width"));
    }
    static METRICS: &[(&str, f64, f64)] = &[
        ("Calibri", 11.0, 7.0),
        ("Calibri", 12.0, 8.0),
        ("Arial", 10.0, 7.0),
        ("Verdana", 10.0, 8.0),
        ("Aptos Narrow", 11.0, 7.0),
        ("Aptos Narrow", 12.0, 8.0),
    ];
    let mut normal_font = None;
    file.inspect_styles(&mut |xml| normal_font = normal::font(xml))?;
    use xlsx::style::stylesheet::Scheme;
    if let Some(font) = &normal_font
        && let Some(scheme @ (Scheme::Major | Scheme::Minor)) = font.scheme
    {
        // Fields lists the Latin faces in the major and minor pairs.
        let slot = if scheme == Scheme::Major { 0 } else { 2 };
        if let Some(face) = &file.theme_fields()?.fonts[slot]
            && !font
                .name
                .as_ref()
                .is_some_and(|name| name.eq_ignore_ascii_case(face))
        {
            normal_font = None;
        }
    }
    let digit = normal_font.filter(|font| !font.bold).and_then(|font| {
        match (font.name.as_deref(), font.size) {
            (None, None) => Some(7.0),
            (Some(name), Some(size)) => METRICS
                .iter()
                .find(|(face, pt, _)| name.eq_ignore_ascii_case(face) && size == *pt)
                .map(|&(_, _, digit)| digit),
            _ => None,
        }
    })
    .ok_or_else(|| {
        Error::new(
            Code::UnsupportedProperty,
            "cannot determine the width of digits for the Normal style. Give the width as a plain number of characters",
        )
    })?;
    let pixels = (length.emu() as f64 / 9_525.0).round();
    Ok(Some(PropValue::Number(
        (pixels * 256.0 / digit).trunc() / 256.0,
    )))
}

fn admit_columns(
    file: &Xlsx,
    props: &Props<'_>,
    limits: Option<&SemanticLimits>,
) -> Result<ColumnAssignments> {
    let mut assignments = ColumnAssignments::default();
    for (key, value) in props.iter() {
        let name = key.as_str();
        if let Some(limits) = limits
            && ["numberformat", "format", "numfmt"]
                .iter()
                .any(|k| name.eq_ignore_ascii_case(k))
        {
            assign_once(&mut assignments.format, "numberformat")
                .map_err(|e| property_error(e, key))?;
            let code = if value.is_null() {
                None
            } else {
                let text = value
                    .as_text()
                    .ok_or_else(|| property_error(invalid_property("numberformat"), key))?;
                Some(super::write::admit_number_format(text, name, limits)?)
            };
            assignments.format = Some((name.to_owned(), code));
            continue;
        }
        if key.as_str().eq_ignore_ascii_case(AUTOFIT.spec.name) {
            AUTOFIT
                .prepare(Operation::Set, value, |(), value| {
                    assign_once(&mut assignments.autofit, AUTOFIT.spec.name)?;
                    let Some(Scalar::Bool(fit)) = value else {
                        return Err(invalid_property(AUTOFIT.spec.name));
                    };
                    assignments.autofit = Some(fit);
                    Ok(())
                })
                .map_err(|error| property_error(error, key))?;
            continue;
        }
        let (_, entry) = COLUMN_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|error| property_error(error, key))?;
        let entry = *entry;
        let width = if entry.spec.name == "width" {
            physical_width(file, value).map_err(|e| property_error(e, key))?
        } else {
            None
        };
        let value = width.as_ref().unwrap_or(value);
        entry
            .prepare(Operation::Set, value, |setter, value| {
                match setter {
                    Setter::Size => {
                        assign_once(&mut assignments.width, entry.spec.name)?;
                        assignments.width = Some(match value {
                            None => None,
                            Some(Scalar::Number(value)) => Some(value),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                    Setter::Hidden => {
                        assign_once(&mut assignments.hidden, entry.spec.name)?;
                        assignments.hidden = Some(match value {
                            None => None,
                            Some(Scalar::Bool(value)) => Some(value),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                    Setter::Outline => {
                        assign_once(&mut assignments.outline_level, entry.spec.name)?;
                        assignments.outline_level = Some(match value {
                            None => None,
                            Some(Scalar::Int(value)) => Some(
                                i32::try_from(value)
                                    .map_err(|_| invalid_property(entry.spec.name))?,
                            ),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                    Setter::Collapsed => {
                        assign_once(&mut assignments.collapsed, entry.spec.name)?;
                        assignments.collapsed = Some(match value {
                            None => None,
                            Some(Scalar::Bool(value)) => Some(value),
                            _ => return Err(invalid_property(entry.spec.name)),
                        });
                    },
                }
                Ok(())
            })
            .map_err(|error| property_error(error, key))?;
    }
    if assignments.autofit == Some(true) && assignments.width.is_some() {
        return Err(
            Error::new(Code::UnsupportedProperty, "choose either width or autofit")
                .with_format(FileFormat::Xlsx)
                .with_property_wire(
                    props
                        .iter()
                        .find(|(k, _)| k.as_str().eq_ignore_ascii_case(AUTOFIT.spec.name))
                        .map_or(AUTOFIT.spec.name, |(k, _)| k.as_str()),
                ),
        );
    }
    Ok(assignments)
}

/// Insertions use the same units, constraints and coercions as later sets.
pub(super) fn insert_layout(
    file: &Xlsx,
    props: &Props<'_>,
    rows: bool,
) -> Result<(Option<xlsx::Height>, Option<xlsx::Width>, bool)> {
    if rows {
        let r = admit_rows(props)?;
        let height = r
            .height
            .flatten()
            .map(xlsx::Height::new)
            .transpose()
            .map_err(|_| invalid_property("height"))?;
        Ok((height, None, r.hidden.flatten().unwrap_or_default()))
    } else {
        let c = admit_columns(file, props, None)?;
        let width = c
            .width
            .flatten()
            .map(xlsx::Width::new)
            .transpose()
            .map_err(|_| invalid_property("width"))?;
        Ok((None, width, c.hidden.flatten().unwrap_or_default()))
    }
}

fn assign_once<T>(slot: &mut Option<T>, key: &'static str) -> Result<()> {
    if slot.is_some() {
        Err(Error::new(
            Code::InvalidArgument,
            "the same XLSX dimension property was supplied more than once",
        )
        .with_format(FileFormat::Xlsx)
        .with_property_wire(key))
    } else {
        Ok(())
    }
}

fn apply_rows(
    edit: &mut xlsx::workbook::Edit,
    targets: &[DimensionTarget],
    assignments: &RowAssignments,
) -> Result<()> {
    let mut position = 0;
    while position < targets.len() {
        let sheet_position = targets[position].sheet;
        let mut sheet = edit
            .sheet(sheet_position)
            .map_err(native_error)?
            .ok_or_else(|| out_of_range("the XLSX worksheet position is out of range"))?;
        while let Some(target) = targets
            .get(position)
            .filter(|target| target.sheet == sheet_position)
        {
            let mut row = sheet.row(RowAt::from(target.index)).map_err(native_error)?;
            if let Some(height) = assignments.height {
                match height {
                    Some(height) => {
                        row.height(HeightAt::from(height))
                            .map_err(|error| native_property_error(error, "height"))?;
                    },
                    None => {
                        row.reset_height();
                    },
                }
            }
            if let Some(hidden) = assignments.hidden {
                match hidden {
                    Some(true) => {
                        row.hide();
                    },
                    Some(false) | None => {
                        row.show();
                    },
                }
            }
            if let Some(outline) = assignments.outline_level {
                row.outline(outline.unwrap_or(0))
                    .map_err(|error| native_property_error(error, "outlineLevel"))?;
            }
            if let Some(collapsed) = assignments.collapsed {
                match collapsed {
                    Some(true) => {
                        row.collapse();
                    },
                    Some(false) | None => {
                        row.expand();
                    },
                }
            }
            position += 1;
        }
    }
    Ok(())
}

/// One sparse pass over the original sheet for every selected column together.
/// A zero measurement keeps the width of a column without displayed text.
fn fitted_widths(source: &xlsx::Package, targets: &[DimensionTarget]) -> Result<Vec<u8>> {
    use crate::format::workbook::autofit::line_width;
    let book = source.workbook_ref();
    let sheet = book
        .sheet(targets[0].sheet)?
        .ok_or_else(|| out_of_range("the XLSX worksheet position is out of range"))?;
    let date_1904 = book.date_system() == xlsx::DateSystem::Excel1904;
    let mut widths =
        vec![u8::MAX; targets.last().expect("nonempty sheet group").index as usize + 1];
    for target in targets {
        widths[target.index as usize] = 0;
    }
    for (at, cell) in sheet.cells(xlsx::Rect::ALL)? {
        let Some(width) = widths.get_mut(at.column().get() as usize) else {
            continue;
        };
        if *width >= 253 || matches!(cell, xlsx::Cell::Empty) {
            continue;
        }
        let format = sheet.style(at)?.map(|style| style.format()).transpose()?;
        let code = crate::view::sheet::display::xlsx(format.as_ref());
        let value = super::sheet::cached_value(cell, code, date_1904);
        *width = (*width).max(line_width(&value, code, date_1904) as u8);
    }
    Ok(widths)
}

fn apply_columns(
    source: &xlsx::Package,
    edit: &mut xlsx::workbook::Edit,
    targets: &[DimensionTarget],
    assignments: &ColumnAssignments,
) -> Result<()> {
    for group in targets.chunk_by(|a, b| a.sheet == b.sheet) {
        let widths = (assignments.autofit == Some(true))
            .then(|| fitted_widths(source, group))
            .transpose()?;
        let mut sheet = edit
            .sheet(group[0].sheet)
            .map_err(native_error)?
            .ok_or_else(|| out_of_range("the XLSX worksheet position is out of range"))?;
        for target in group {
            let mut column = sheet
                .column(xlsx::ColumnAt::from(target.index))
                .map_err(native_error)?;
            if let Some(widths) = &widths {
                let measured = widths[target.index as usize];
                if measured != 0 {
                    column
                        .width(f64::from(measured) + 2.0)
                        .map_err(native_error)?;
                    column.best_fit();
                }
            } else if assignments.autofit == Some(false) {
                column.fixed();
            }
            if let Some(width) = assignments.width {
                match width {
                    Some(width) => {
                        column
                            .width(WidthAt::from(width))
                            .map_err(|error| native_property_error(error, "width"))?;
                    },
                    None => {
                        column.reset_width();
                    },
                }
            }
            if let Some(hidden) = assignments.hidden {
                match hidden {
                    Some(true) => {
                        column.hide();
                    },
                    Some(false) | None => {
                        column.show();
                    },
                }
            }
            if let Some(outline) = assignments.outline_level {
                column
                    .outline(outline.unwrap_or(0))
                    .map_err(|error| native_property_error(error, "outlineLevel"))?;
            }
            if let Some(collapsed) = assignments.collapsed {
                match collapsed {
                    Some(true) => {
                        column.collapse();
                    },
                    Some(false) | None => {
                        column.expand();
                    },
                }
            }
        }
    }
    Ok(())
}

fn invalid_property(key: &'static str) -> Error {
    Error::new(
        Code::InvalidValue,
        "the XLSX dimension property has the wrong type",
    )
    .with_format(FileFormat::Xlsx)
    .with_property_wire(key)
}

fn property_error(error: Error, key: &Key<'_>) -> Error {
    error
        .with_format(FileFormat::Xlsx)
        .with_property_wire(key.as_str().to_owned())
}

fn native_property_error(error: xlsx::Error, key: &'static str) -> Error {
    native_error(error)
        .caused_by_argument(Code::InvalidValue)
        .with_property_wire(key)
}

fn native_error(error: xlsx::Error) -> Error {
    Error::from(error).with_format(FileFormat::Xlsx)
}

fn out_of_range(message: &'static str) -> Error {
    Error::new(Code::OutOfRange, message).with_format(FileFormat::Xlsx)
}

fn expanded_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::ExpandedTargets,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xlsx)
}

fn staged_limit(observed: usize, maximum: usize) -> Error {
    Error::from(TransactionError::Limit {
        kind: LimitKind::StagedBytes,
        observed,
        maximum,
    })
    .with_format(FileFormat::Xlsx)
}

fn allocation(resource: &'static str, source: TryReserveError) -> Error {
    Error::from(xlsx::Error::Allocation { resource, source }).with_format(FileFormat::Xlsx)
}

/// Publish distinct row assignments before their cells. The cell writer
/// expands an empty row by moving its coordinate after its attributes.
/// Keeping these two edits separate preserves that spelling on replay.
pub(crate) fn row_batch(
    file: &Xlsx,
    items: &[crate::BatchItem<'_>],
    limits: &SemanticLimits,
    at: &mut usize,
) -> Option<super::BatchWrite> {
    use crate::batch::BatchOp;
    let budget = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(budget).ok()?;
    let mut edit = edit_with_snapshot_limit(&source, budget).ok()?;
    let owner = file.adopt_workbook(source.clone());
    let mut rows = std::collections::HashMap::new();
    let mut cells = Vec::new();
    let mut populated = HashSet::new();
    let mut results = vec![(false, None); items.len()];
    let mut sheet = None;
    let mut staged = 0usize;
    for (i, item) in items.iter().enumerate() {
        *at = i;
        let BatchOp::Set { target, props } = BatchOp::try_from(item).ok()? else {
            return None;
        };
        let path = target.path()?;
        let [_, step] = path.path().steps() else {
            return None;
        };
        if let Some(at) = step.cell_ref() {
            populated.insert(at.row());
            cells.push(i);
            continue;
        }
        let resolved = resolve_targets(&owner, &target, limits).ok()??;
        if resolved.kind != DimensionKind::Row
            || rows.len() + resolved.targets.len() > limits.max_expanded_targets()
        {
            return None;
        }
        for row in &resolved.targets {
            if sheet.replace(row.sheet).is_some_and(|s| s != row.sheet)
                || populated.contains(&row.index)
                || rows.insert(row.index, i).is_some()
            {
                return None;
            }
        }
        let assignments = admit_rows(&props).ok()?;
        staged = staged.checked_add(
            row_charge(&assignments, limits)
                .ok()?
                .checked_mul(resolved.targets.len())?,
        )?;
        check_target_count(1, staged, limits).ok()?;
        apply_rows(&mut edit, &resolved.targets, &assignments).ok()?;
    }
    *at = items.len();
    let native = edit.commit().ok()?;
    for change in native.patch().changes() {
        if let Some((row, ..)) = change.row() {
            results[*rows.get(&row.get())?].0 = true;
        }
    }
    let commit = Commit::from_native_with_limit(file, source, native, budget).ok()?;
    Some((commit, results, cells))
}
