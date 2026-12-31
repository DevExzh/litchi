//! Cell assignment admission and scalar, formula and formatting writes.

use super::super::spec;
use super::cell_format::format_error;
use super::typed;
use super::{
    Access, CELL_WRITE_TABLE, CellAppearance, CellAssignment, CellPlan, CellSetter, CellTarget,
    Code, Error, FileFormat, MAX_FORMULA_UNITS, NativeValue, Operation, Position, PropValue, Props,
    Result, Scalar, Selector, SemanticLimits, TargetArg, WRITE_ENTRY_OVERHEAD, WriteCommit, Xls,
    duplicate_cell_property, exact_font_size, finish_commit, formula_error, invalid_formula,
    invalid_scalar, native_edit_error, native_value_bytes, no_op, operation_limit,
    resolve_cell_targets, stage_format, staged_limit, validate_cell_text,
};
use crate::format::workbook::{cell_type, formula_input};

/// Formatting rewrites only the cell's XF reference, so formula cells and
/// absent coordinates are admitted alike. The patch keeps the cell contents.
pub(super) fn format_cells(
    file: &Xls,
    targets: &[CellTarget],
    absent_only: bool,
    change: &CellAppearance,
    limits: &SemanticLimits,
) -> Result<litchi_xls::Commit> {
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    for target in targets.iter().filter(|t| !(absent_only && t.present)) {
        edit.set_cell_format(
            Selector::Position(Position::new(target.sheet)),
            target.reference,
            &change.format,
        )
        .map_err(|error| format_error(error, change))?;
    }
    edit.commit().map_err(native_edit_error)
}

pub(super) fn set_cells_with_limits(
    file: &Xls,
    target: TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    if super::groups::requested(props) {
        let path = target
            .path()
            .ok_or_else(|| Error::new(Code::InvalidArgument, "select one XLS result rectangle"))?;
        let node = crate::path::resolve::get(&super::Nav::coordinates(file), path)?;
        return super::groups::write(file, &node, props, false, limits).map(|(commit, _)| commit);
    }
    if let Some((link_key, _)) = props
        .iter()
        .find(|(k, _)| spec::LINK_TABLE.lookup(k.as_str()).is_some())
    {
        let targets = resolve_cell_targets(file, &target, limits, None, super::Nav::new(file))?;
        let [cell] = targets.as_slice() else {
            return Err(
                Error::new(Code::UnsupportedProperty, "a hyperlink edit needs one cell")
                    .with_property_wire(link_key.as_str())
                    .with_format(FileFormat::Xls),
            );
        };
        let mut links = Props::new();
        let mut rest = Props::new();
        for (key, value) in props.iter() {
            let group = if spec::LINK_TABLE.lookup(key.as_str()).is_some() {
                &mut links
            } else {
                &mut rest
            };
            group.push(key.reborrow(), value.reborrow());
        }
        let label = if rest.iter().all(|(k, _)| is_format_field(k.as_str())) {
            super::super::feature_write::visible_label(
                file,
                cell.sheet,
                cell.reference,
                &mut links,
            )?
        } else {
            None
        };
        let prior = if rest.is_empty() {
            None
        } else {
            Some(set_cells_with_limits(file, target, &rest, limits)?)
        };
        let commit = file.apply_cell_link(cell.sheet, cell.reference, &links, prior, limits)?;
        let Some(text) = label else { return Ok(commit) };
        let budget = limits.with_snapshot_budget(
            limits
                .max_snapshot_bytes()
                .saturating_sub(commit.snapshot_bytes),
        );
        let mut edit = commit
            .after
            .editable_package_with_snapshot_limit(budget.max_snapshot_bytes())?
            .edit()
            .map_err(native_edit_error)?;
        let value = NativeValue::Text(text);
        if edit
            .source_cell(cell.sheet, cell.reference)
            .map_err(native_edit_error)?
            .is_some()
        {
            edit.set_value(cell.sheet, cell.reference, value)
        } else {
            edit.insert_cell(cell.sheet, cell.reference, value)
        }
        .map_err(native_edit_error)?;
        let mut result = finish_commit(
            &commit.after,
            edit.commit().map_err(native_edit_error)?,
            1,
            &budget,
        )?;
        let key = super::table_cells::key(&links);
        result = result.follow_table_cell(cell.sheet, cell.reference, Some(key), &budget)?;
        result.patch = super::StepPatch::Sequence(Box::new((commit.patch, result.patch)));
        result.before = commit.before;
        result.snapshot_bytes += commit.snapshot_bytes;
        return Ok(result);
    }
    let range_path = target
        .path()
        .and_then(|p| p.path().steps().last())
        .is_some_and(|s| s.name().contains(':'));
    let prepared = typed::prepare(file, props, limits);
    if let Err(e) = &prepared
        && e.code() == Code::InvalidArgument
        && props.len() > 1
    {
        check_group_content(file, &target, props, limits)?;
    }
    let (plan, format) = prepared.map_err(|e| {
        if range_path
            && let Some(name) = e.property_wire()
            && let Some((key, _)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case(name))
        {
            return e.with_property_wire(key.as_str());
        }
        e
    })?;
    let expression = match &plan.assignment {
        CellAssignment::Formula(text) => Some(text.as_str()),
        _ => None,
    };
    // Range formatting needs coordinates only. The native XF writer already
    // locates the target cells, including any packed blanks, in one pass.
    let range_format = range_path
        && matches!(&plan.assignment, CellAssignment::Format(c) if c.format.quote_prefix.is_none());
    let nav = if range_format {
        super::Nav::coordinates(file)
    } else {
        super::Nav::new(file)
    };
    let targets = resolve_cell_targets(file, &target, limits, expression, nav)?;
    let staged = targets
        .len()
        .checked_mul(plan.staged_bytes)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged > limits.max_staged_bytes() {
        return Err(staged_limit(staged, limits.max_staged_bytes()));
    }
    if targets.is_empty() {
        return no_op(file, limits);
    }
    if matches!(&plan.assignment, CellAssignment::Noop) {
        return no_op(file, limits);
    }
    if limits.max_operations() < 1 {
        return Err(operation_limit(1, limits.max_operations()));
    }
    if let CellAssignment::Format(change) = &plan.assignment {
        file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
        let colors = [
            change.font.color,
            change.format.fill_foreground,
            change.format.fill_background,
        ];
        if colors.iter().any(Option::is_some) {
            let palette = super::super::node::styles(file)?.palette;
            if colors
                .into_iter()
                .flatten()
                .any(|c| !palette.palette_colors().contains(&c))
                || (change.font.color.is_some() && targets.iter().any(|t| !t.present))
            {
                return super::cell_format::custom_colors(file, &targets, change, limits).map_err(
                    |e| {
                        if matches!(
                            e.code(),
                            Code::UnsupportedCapability | Code::DocumentProtected
                        ) && let Some((key, _)) = props.iter().find(|(k, _)| {
                            ["font.color", "fill", "fillBg"]
                                .iter()
                                .any(|v| k.eq_ignore_ascii_case(v))
                        }) {
                            Error::new(Code::UnsupportedProperty, e.message().to_owned())
                                .with_format(FileFormat::Xls)
                                .with_property_wire(key.as_str())
                        } else {
                            e
                        }
                    },
                );
            }
        }
        if change.number_format.is_some() || change.font != Default::default() {
            let cells: Vec<_> = targets.iter().map(|t| (t.sheet, t.reference)).collect();
            return file.set_appearance(&cells, change, limits).map_err(|e| {
                if range_format {
                    range_error(e, props)
                } else {
                    e
                }
            });
        }
        if change.format.quote_prefix.is_some() {
            return super::prefix::set(file, &targets, change, limits);
        }
        // Large sets of stored cells can use the same XF remap as a font
        // change. Keep the scalar path for layouts it cannot represent.
        if range_format
            || (targets.len() > 4096
                && change.format.fill_foreground.is_some()
                && targets.iter().all(|cell| cell.present))
        {
            let cells: Vec<_> = targets.iter().map(|t| (t.sheet, t.reference)).collect();
            match file.set_appearance(&cells, change, limits) {
                Ok(commit) => return Ok(commit),
                Err(e) if range_format && e.property_wire() == Some("fill") => {
                    return Err(range_error(e, props));
                },
                Err(_) => {},
            }
        }
        let native = format_cells(file, &targets, false, change, limits)?;
        return finish_commit(file, native, 1, limits);
    }
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    let key = super::table_cells::key(props);
    let commit_error = |error| match error {
        litchi_xls::package::edit::Error::CellValues(litchi_xls::Error::UnsupportedFeature(
            reason,
        )) => Error::new(Code::UnsupportedProperty, reason)
            .with_property_wire(key)
            .with_format(FileFormat::Xls),
        other => native_edit_error(other),
    };
    if let CellAssignment::Runs(runs) = &plan.assignment {
        if runs.format.is_none()
            && let Some(path) = target.path()
        {
            let node = crate::path::resolve::get(&super::Nav::new(file), path)?;
            // Excel can omit the first marker for an inherited font.
            // Compare the admitted spans before rebuilding that encoding.
            if node.has_runs()
                && let Some(current) = super::super::runs::json(file, node.cell_state()?, None)
                && (props.as_slice()[0].1.as_text() == Some(current.as_str())
                    || super::super::runs::Runs::parse("runs", &current, limits)
                        .is_ok_and(|original| original.spans == runs.spans))
            {
                return no_op(file, limits);
            }
        }
        let [target] = targets.as_slice() else {
            return Err(
                Error::new(Code::UnsupportedProperty, "set runs on one XLS cell")
                    .with_property_wire(&runs.key),
            );
        };
        let sheet = target.sheet;
        let cell = target.reference;
        let empty = NativeValue::Text(String::new());
        if !target.present {
            edit.insert_cell(sheet, cell, empty)
                .map_err(native_edit_error)?;
        } else if edit
            .source_cell(sheet, cell)
            .map_err(native_edit_error)?
            .is_none_or(|c| c.storage() != litchi_xls::cell_values::Storage::LabelSst)
        {
            edit.set_value(sheet, cell, empty)
                .map_err(native_edit_error)?;
        }
        let native = edit.commit().map_err(commit_error)?;
        let target = litchi_xls::sheet_features::edit::RichCell {
            sheet,
            cell,
            runs: &runs.spans,
        };
        return super::super::runs::publish(
            file,
            native,
            &[target],
            runs.format.as_deref(),
            &runs.key,
            limits,
        );
    }
    let mut tables = super::table_cells::Changes::default();
    if let CellAssignment::Formula(expression) = &plan.assignment {
        // Each coordinate is written once: an absent cell gains a Formula,
        // and a scalar cell is replaced with one keeping its XF.
        for target in targets {
            tables.track(file, target.sheet, target.reference)?;
            edit.set_formula(
                Selector::Position(Position::new(target.sheet)),
                target.reference,
                expression,
            )
            .map_err(|e| formula_error(e).with_property_wire(props.as_slice()[0].0.as_str()))?;
        }
        let native = edit.commit().map_err(commit_error)?;
        return tables.finish(finish_commit(file, native, 1, limits)?, Some(key), limits);
    }
    let explicit = format.is_some() && props.get(crate::Key::wire("numberformat")).is_some();
    let mut styled = typed::DateGroups::default();
    let inferred = props.cell_number().map(|(number, _)| number);
    for target in &targets {
        let selector = Selector::Position(Position::new(target.sheet));
        if matches!(&plan.assignment, CellAssignment::Clear) {
            tables.track(file, target.sheet, target.reference)?;
            // Keep an explicit BIFF8 blank record so the existing cell's
            // style survives and the read projection retains its `empty`
            // fact. A virtual coordinate is already clear and stays a no-op.
            if target.present {
                edit.set_value(selector, target.reference, NativeValue::Blank)
                    .map_err(native_edit_error)?;
            }
            continue;
        }
        let mut date_format = None;
        let mut value = match &plan.assignment {
            CellAssignment::Value(value) => {
                let mut value = value.clone();
                if let Some(number) = inferred {
                    let code = format
                        .as_ref()
                        .and_then(|change| change.number_format.as_deref());
                    let text = match code {
                        Some(code) => code == "@",
                        None => edit
                            .source_cell(target.sheet, target.reference)
                            .map_err(native_edit_error)?
                            .is_some_and(|cell| typed::text_format(file, cell.style().get())),
                    };
                    if !text {
                        value = NativeValue::Number(number);
                    }
                }
                value
            },
            CellAssignment::Retype(kind) => {
                let Some(cell) = edit
                    .source_cell(target.sheet, target.reference)
                    .map_err(native_edit_error)?
                else {
                    continue;
                };
                if matches!(cell.value(), NativeValue::Blank) {
                    continue;
                }
                typed::retype(file, cell.value().clone(), *kind, &mut date_format)
                    .map_err(|e| cell_type::spelled(props, e))?
            },
            CellAssignment::Clear => unreachable!("clear handled above"),
            CellAssignment::Runs(_) | CellAssignment::Formula(_) => {
                unreachable!("formula handled above")
            },
            CellAssignment::Format(_) => unreachable!("format handled above"),
            CellAssignment::Noop => unreachable!("no-op handled above"),
        };
        let constant = tables.scalar(file, target.sheet, target.reference, &mut value)?;
        if let Some(change) = format.as_ref().or(date_format.as_ref()) {
            let apply = if explicit || !target.present {
                true
            } else {
                let xf = edit
                    .source_cell(target.sheet, target.reference)
                    .map_err(native_edit_error)?
                    .map_or(0, |cell| cell.style().get());
                let styles = super::super::node::styles(file)?;
                crate::view::sheet::display::xls(styles.formatting, xf)
                    .eq_ignore_ascii_case("General")
            };
            if !explicit && !target.present {
                let mut inherited = change.clone();
                typed::inherit(file, target.sheet, target.reference, &mut inherited)?;
                styled.push((target.sheet, target.reference), &inherited);
            } else if apply {
                styled.push((target.sheet, target.reference), change);
            }
        }
        if let Some(formula) = constant {
            edit.set_formula(selector, target.reference, &formula)
                .map_err(formula_error)?;
        } else if target.present {
            edit.set_value(selector, target.reference, value)
                .map_err(native_edit_error)?;
        } else {
            edit.insert_cell(selector, target.reference, value)
                .map_err(native_edit_error)?;
        }
    }
    let native = edit.commit().map_err(commit_error)?;
    tables.finish(styled.publish(file, native, limits)?, Some(key), limits)
}

// If a single cell cannot take the content assignment, name that key in
// either order so warning mode can keep the formatting.
fn check_group_content(
    file: &Xls,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    let mut content = props
        .iter()
        .filter(|(key, _)| !is_format_field(key.as_str()));
    let (Some((key, value)), None, Some(path)) = (content.next(), content.next(), target.path())
    else {
        return Ok(());
    };
    if !key.eq_ignore_ascii_case("value") && !key.eq_ignore_ascii_case("clear") {
        return Ok(());
    }
    let node = crate::path::resolve::get(&super::Nav::new(file), path)?;
    if let Some((col, row)) = node.cell()
        && let Some(sheet) = super::super::owner::SheetHandle::at(file, node.sheet_position())?
        && let Some(cell) = sheet.eager_worksheet()?.get_cell(row, col)
        && (cell.is_array_formula() || matches!(cell.formula_bytes(), Some([2, ..])))
    {
        let single = Props::new().with(key.reborrow(), value.reborrow());
        admit_cell_property(&single, limits).map_err(|e| e.with_property_wire(key.as_str()))?;
        return Err(Error::new(
            Code::UnsupportedProperty,
            "set the entire formula range separately from formatting",
        )
        .with_property_wire(key.as_str())
        .with_format(FileFormat::Xls));
    }
    Ok(())
}

// A color accepted by admission can still be missing from this workbook's
// palette. Name that assignment so warning mode can keep the other formats.
fn range_error(e: Error, props: &Props<'_>) -> Error {
    let wanted = if e.property_wire() == Some("fill") && e.code() == Code::InvalidValue {
        "fill"
    } else if e.code() == Code::UnsupportedCapability {
        if props
            .iter()
            .any(|(k, _)| k.eq_ignore_ascii_case("font.bold"))
        {
            "font.bold"
        } else {
            "numberformat"
        }
    } else {
        return e;
    };
    let Some((key, _)) = props.iter().find(|(k, _)| k.eq_ignore_ascii_case(wanted)) else {
        return e;
    };
    Error::new(Code::UnsupportedProperty, e.message().to_owned())
        .with_format(FileFormat::Xls)
        .with_property_wire(key.as_str())
}

pub(super) fn admit_cell_property(props: &Props<'_>, limits: &SemanticLimits) -> Result<CellPlan> {
    // XLS cannot combine formula and XF changes in a cell set. Name the
    // formula in either order so warning mode can keep the formatting.
    if props.len() > 1
        && let Some((key, value)) = props
            .iter()
            .find(|(key, _)| key.as_str().eq_ignore_ascii_case("formula"))
        && props
            .iter()
            .filter(|(key, _)| is_format_field(key.as_str()))
            .count()
            == props.len() - 1
    {
        let Some(text) = value.as_text() else {
            return Err(invalid_formula().with_property_wire(key.as_str()));
        };
        let text = formula_input::expression(text);
        if text.starts_with('=')
            || text.encode_utf16().count() > MAX_FORMULA_UNITS
            || litchi_sheet::formula::text::parse(text).is_err()
        {
            return Err(invalid_formula().with_property_wire(key.as_str()));
        }
        return Err(Error::new(
            Code::UnsupportedProperty,
            "set the formula separately from XLS cell formatting",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire(key.as_str()));
    }
    let mut assignment = CellAssignment::Noop;
    let mut staged_bytes = WRITE_ENTRY_OVERHEAD;
    if let Some((key, value)) = props
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case("runs"))
    {
        let name = key.as_str();
        let raw = value.as_text().ok_or_else(|| {
            Error::new(Code::InvalidValue, "runs requires JSON text").with_property_wire(name)
        })?;
        let mut runs = super::super::runs::Runs::parse(name, raw, limits)?;
        if props.len() != 1 {
            let rest: Props<'_> = props
                .iter()
                .filter(|(k, _)| !k.eq_ignore_ascii_case("runs"))
                .map(|(k, v)| (k.reborrow(), v.reborrow()))
                .collect();
            for (key, _) in rest.iter() {
                CELL_WRITE_TABLE
                    .resolve(key.as_str())
                    .map_err(|e| e.with_property_wire(key.as_str()))?;
            }
            if rest.len() + 1 != props.len()
                || !rest.iter().all(|(k, _)| is_format_field(k.as_str()))
            {
                return Err(
                    Error::new(Code::UnsupportedProperty, "runs replaces the cell value")
                        .with_property_wire(name),
                );
            }
            let format = admit_cell_property(&rest, limits)?;
            let CellAssignment::Format(change) = format.assignment else {
                return Err(duplicate_cell_property("runs"));
            };
            runs.format = Some(Box::new(change));
            staged_bytes += format.staged_bytes;
        }
        staged_bytes += runs.bytes();
        return Ok(CellPlan {
            assignment: CellAssignment::Runs(runs),
            staged_bytes,
        });
    }
    for (key, value) in props.iter() {
        let (_, entry) = CELL_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Xls)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        if matches!(entry.access, Access::SetAndAdd(CellSetter::FontSize))
            && !exact_font_size(value)
        {
            return Err(Error::new(
                Code::InvalidValue,
                "XLS font size must be 1 through 409.55 points in steps of 0.05",
            )
            .with_property_wire("font.size")
            .with_format(FileFormat::Xls));
        }
        // The shared Scalar registry preserves an exact integer only through
        // i64. BIFF8 also has an exact IEEE number domain, so retain the
        // unsigned values that round-trip through f64 (including 2^63) while
        // refusing values that would be rounded. This exception is scoped to
        // the XLS value setter; other formats keep their scalar policy.
        if matches!(entry.access, Access::SetAndAdd(CellSetter::Value))
            && let PropValue::Unsigned(value) = value
        {
            let number = *value as f64;
            if !number.is_finite() || number as u128 != u128::from(*value) {
                return Err(invalid_scalar());
            }
            stage_cell_value(
                &mut assignment,
                &mut staged_bytes,
                NativeValue::Number(number),
                limits,
            )?;
            continue;
        }
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                CellSetter::Merge => unreachable!("merge is staged separately"),
                CellSetter::Runs => unreachable!("runs are parsed separately"),
                CellSetter::Reference | CellSetter::Shift => unreachable!("placement is add-only"),
                CellSetter::Type => Err(duplicate_cell_property("type")),
                CellSetter::Value => {
                    let native = match value {
                        Some(value) => native_scalar(value)?,
                        None => NativeValue::Blank,
                    };
                    stage_cell_value(&mut assignment, &mut staged_bytes, native, limits)
                },
                CellSetter::Clear => {
                    if !matches!(assignment, CellAssignment::Noop) {
                        return Err(Error::new(
                            Code::InvalidArgument,
                            "cell properties value and clear cannot be supplied together",
                        )
                        .with_format(FileFormat::Xls)
                        .with_property_wire("clear"));
                    }
                    let Some(Scalar::Bool(true)) = value else {
                        return Err(Error::new(Code::InvalidValue, "clear must be true")
                            .with_format(FileFormat::Xls)
                            .with_property_wire("clear"));
                    };
                    staged_bytes = staged_bytes
                        .checked_add(1)
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    assignment = CellAssignment::Clear;
                    Ok(())
                },
                CellSetter::Bold
                | CellSetter::Italic
                | CellSetter::Strike
                | CellSetter::Subscript
                | CellSetter::Superscript
                | CellSetter::Underline
                | CellSetter::FontName
                | CellSetter::FontSize
                | CellSetter::FontColor
                | CellSetter::QuotePrefix
                | CellSetter::NumberFormat
                | CellSetter::Horizontal
                | CellSetter::Vertical
                | CellSetter::WrapText
                | CellSetter::Indent
                | CellSetter::Locked
                | CellSetter::FormulaHidden
                | CellSetter::ShrinkToFit
                | CellSetter::BorderLeft
                | CellSetter::BorderRight
                | CellSetter::BorderTop
                | CellSetter::BorderBottom
                | CellSetter::BorderAll
                | CellSetter::BorderAllColor
                | CellSetter::BorderColor(_)
                | CellSetter::BorderDiagonal
                | CellSetter::DiagonalUp
                | CellSetter::DiagonalDown
                | CellSetter::TextRotation
                | CellSetter::ReadingOrder
                | CellSetter::FillPattern
                | CellSetter::Fill
                | CellSetter::FillBg => {
                    let change = match &mut assignment {
                        CellAssignment::Noop => {
                            assignment = CellAssignment::Format(Default::default());
                            let CellAssignment::Format(change) = &mut assignment else {
                                unreachable!("the format assignment was just installed")
                            };
                            change
                        },
                        CellAssignment::Format(change) => change,
                        CellAssignment::Value(_)
                        | CellAssignment::Retype(_)
                        | CellAssignment::Runs(_)
                        | CellAssignment::Clear
                        | CellAssignment::Formula(_) => {
                            return Err(mixed_format());
                        },
                    };
                    if let Some(Scalar::Text(text)) = &value {
                        staged_bytes = staged_bytes
                            .checked_add(text.len())
                            .filter(|&n| n <= limits.max_staged_bytes())
                            .ok_or_else(|| {
                                staged_limit(
                                    staged_bytes.saturating_add(text.len()),
                                    limits.max_staged_bytes(),
                                )
                            })?;
                    }
                    if matches!(
                        setter,
                        CellSetter::FontColor | CellSetter::Fill | CellSetter::FillBg
                    ) && let Some(Scalar::Color(c)) = &value
                        && super::super::style::rgb(Some(Scalar::Color(*c))).is_none()
                    {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "the XLS palette needs an opaque RGB color",
                        )
                        .with_property_wire(key.as_str()));
                    }
                    stage_format(change, setter, value)?;
                    staged_bytes = staged_bytes
                        .checked_add(8)
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    Ok(())
                },
                CellSetter::Formula => {
                    if !matches!(assignment, CellAssignment::Noop) {
                        return Err(Error::new(
                            Code::InvalidArgument,
                            "cell properties value, clear and formula are mutually exclusive",
                        )
                        .with_format(FileFormat::Xls)
                        .with_property_wire("formula"));
                    }
                    let Some(Scalar::Text(expression)) = value else {
                        return Err(invalid_formula());
                    };
                    let expression = formula_input::expression(expression);
                    if expression.is_empty()
                        || expression.starts_with('=')
                        || expression.encode_utf16().count() > MAX_FORMULA_UNITS
                    {
                        return Err(invalid_formula());
                    }
                    staged_bytes = staged_bytes
                        .checked_add(expression.len())
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    assignment = CellAssignment::Formula(expression.to_owned());
                    Ok(())
                },
            })
            .map_err(|error| {
                let error = error.with_format(FileFormat::Xls);
                if matches!(
                    error.property_wire(),
                    Some("font.color" | "fill" | "fillBg")
                ) {
                    error.with_property_wire(key.as_str())
                } else {
                    error
                }
            })?;
    }
    Ok(CellPlan {
        assignment,
        staged_bytes,
    })
}

fn native_scalar(value: Scalar<'_>) -> Result<NativeValue> {
    match value {
        Scalar::Bool(value) => Ok(NativeValue::Boolean(value)),
        Scalar::Text(value) => {
            validate_cell_text(value)?;
            Ok(NativeValue::Text(value.to_string()))
        },
        Scalar::Int(value) => {
            let number = value as f64;
            if number.is_finite() && number as i128 == i128::from(value) {
                Ok(NativeValue::Number(number))
            } else {
                Err(invalid_scalar())
            }
        },
        Scalar::Number(value) if valid_number(value) => Ok(NativeValue::Number(value)),
        Scalar::Number(_) => Err(invalid_scalar()),
        Scalar::Token(_) | Scalar::Length(_) | Scalar::Color(_) | Scalar::List(_) => {
            Err(invalid_scalar())
        },
    }
}

fn is_format_field(key: &str) -> bool {
    matches!(
        CELL_WRITE_TABLE.lookup(key).map(|(_, entry)| entry.access),
        Some(Access::SetAndAdd(setter)) if !matches!(setter,
            CellSetter::Runs | CellSetter::Formula | CellSetter::Merge | CellSetter::Value | CellSetter::Type | CellSetter::Clear
        )
    )
}

fn mixed_format() -> Error {
    Error::new(
        Code::InvalidArgument,
        "XLS cell formatting is set separately from value, clear and formula",
    )
    .with_format(FileFormat::Xls)
    .with_suggestion("apply the formatting in its own set call")
}

fn stage_cell_value(
    assignment: &mut CellAssignment,
    staged_bytes: &mut usize,
    value: NativeValue,
    limits: &SemanticLimits,
) -> Result<()> {
    if !matches!(assignment, CellAssignment::Noop) {
        if matches!(assignment, CellAssignment::Format(_)) {
            return Err(mixed_format());
        }
        return Err(duplicate_cell_property("value"));
    }
    *staged_bytes = staged_bytes
        .checked_add(native_value_bytes(&value))
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    *assignment = CellAssignment::Value(value);
    Ok(())
}

fn valid_number(value: f64) -> bool {
    value.is_normal() || value.to_bits() == 0
}
