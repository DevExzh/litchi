//! Worksheet targets, view settings, print settings and tab changes.
use super::super::feature_write::filter::SheetFilter;
use super::super::page_text;
use super::super::spec::{self, SHEET_WRITE_TABLE, SheetSetter};
use super::{
    Code, Error, Kind, Nav, Node, Operation, PropValue, Props, Result, SemanticLimits, SheetEdit,
    StepPatch, TargetArg, WRITE_ENTRY_OVERHEAD, WriteCommit, Xls, allocation, empty_target,
    expanded_limit, finish_commit, invalid_query, native_edit_error, native_value_error, no_op,
    operation_limit, snapshot_limit, staged_limit,
};
use crate::value::Scalar;
use litchi_core::{FileFormat, Position};
use litchi_xls::cell_values::Selector;
use litchi_xls::sheet_features::edit::PageChange;
use litchi_xls::writer::FrozenPanes;
use std::collections::HashSet;

#[derive(Debug, Clone)]
enum SheetAssignment {
    Name(String),
    Visibility(litchi_xls::SheetVisibility),
    Settings(SheetSettings),
}

#[derive(Debug, Clone, Default)]
struct SheetSettings {
    zoom: Option<u16>,
    rtl: Option<bool>,
    freeze: Option<FrozenPanes>,
    page: Option<PageChange>,
    text: Vec<(usize, String)>,
    filter: Option<(String, SheetFilter)>,
}

impl SheetSettings {
    fn stage(&self, edit: &mut SheetEdit, sheet: usize) -> Result<()> {
        use super::super::feature_write::native;
        if self.zoom.is_some() || self.rtl.is_some() {
            edit.set_sheet_view(sheet, self.zoom, self.rtl)
                .map_err(native)?;
        }
        if let Some(panes) = self.freeze {
            edit.set_frozen_panes(sheet, panes).map_err(native)?;
        }
        // A filter needs an unprotected sheet, in either order of the keys.
        let unprotect = (self.page.as_ref()).is_some_and(|page| page.protect == Some(false));
        for page in [unprotect, !unprotect] {
            if page {
                if let Some(page) = &self.page {
                    let mut adjusted;
                    let page = if self.text.is_empty() {
                        page
                    } else {
                        adjusted = page.clone();
                        page_text::apply(edit, sheet, &mut adjusted, &self.text)?;
                        &adjusted
                    };
                    edit.set_sheet_page(sheet, page).map_err(|e| {
                        if let litchi_xls::sheet_features::edit::Error::Refused(r) = &e
                            && r.kind() == litchi_core::edit::RefusalKind::UnsupportedProperty
                        {
                            return Error::new(Code::UnsupportedProperty, r.reason())
                                .with_format(FileFormat::Xls)
                                .with_property_wire(r.operation());
                        }
                        native(e)
                    })?;
                }
            } else if let Some((key, value)) = &self.filter {
                value.stage(edit, sheet, key)?;
            }
        }
        Ok(())
    }
}

fn settings(assignment: &mut Option<SheetAssignment>) -> Result<&mut SheetSettings> {
    match assignment.get_or_insert_with(|| SheetAssignment::Settings(SheetSettings::default())) {
        SheetAssignment::Settings(settings) => Ok(settings),
        _ => Err(mixed_view_properties()),
    }
}

/// Probe the values on a fresh worksheet, never on the potentially protected
/// input sheet. Keep valid neighbors when the reader accepted a non-writable value.
pub(crate) fn dump_sheet_settings(
    template: &mut Option<litchi_xls::Package>,
    props: Props<'static>,
    path: &str,
    warnings: &mut Vec<Error>,
) -> Result<Props<'static>> {
    if props.is_empty() {
        return Ok(props);
    }
    let blank = match template {
        Some(blank) => blank,
        None => template.insert(litchi_xls::Package::new()?),
    };
    let mut edit = blank
        .edit_sheet_features()
        .map_err(super::super::feature_write::native)?;
    let mut kept = Props::with_capacity(props.len());
    let limits = SemanticLimits::default();
    for pair in props {
        let single = std::slice::from_ref(&pair);
        if matches!(admit_sheet_property(single, &limits),
            Ok((SheetAssignment::Settings(settings), _)) if settings.stage(&mut edit, 0).is_ok())
        {
            kept.push(pair.0, pair.1);
        } else {
            let key = pair.0;
            warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump skipped {} at {path} because the XLS writer cannot store its value",
                        key.as_str()
                    ),
                )
                .with_property_wire(key.as_str())
                .with_format(FileFormat::Xls),
            );
        }
    }
    Ok(kept)
}

fn size_or_text(index: usize) -> bool {
    (spec::ROW_HEIGHT..spec::SHEET_PROPS.len()).contains(&index)
}

pub(super) fn is_sheet_property(props: &Props<'_>) -> bool {
    props
        .iter()
        .any(|(key, _)| SHEET_WRITE_TABLE.lookup(key.as_str()).is_some())
}

pub(super) fn set_sheet_with_limits(
    file: &Xls,
    target: TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    if let Some(pair) = props
        .as_slice()
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("tabColor"))
    {
        admit_sheet_property(std::slice::from_ref(pair), limits)?;
        for index in resolve_sheet_targets(file, &target, limits)? {
            super::super::structure::tab_color_target(file, index, pair.0.as_str())?;
        }
    }
    // Keep the resolved position across a rename, including for a query
    // whose spelling or visibility would no longer match the changed tab.
    if let [a, b] = props.as_slice() {
        let (name, visibility) = if a.0.eq_ignore_ascii_case("name") {
            (a, b)
        } else {
            (b, a)
        };
        if name.0.eq_ignore_ascii_case("name")
            && (visibility.0.eq_ignore_ascii_case("hidden")
                || visibility.0.eq_ignore_ascii_case("visibility"))
        {
            let positions = resolve_sheet_targets(file, &target, limits)?;
            if let [position] = positions.as_slice() {
                let (_, n) = admit_sheet_property(std::slice::from_ref(name), limits)?;
                let (_, v) = admit_sheet_property(std::slice::from_ref(visibility), limits)?;
                super::super::structure::admit(1, n.saturating_add(v), limits)?;
                let path = super::super::structure::sheet_path(*position);
                let renamed = set_sheet_with_limits(
                    file,
                    target,
                    &Props::new().with(name.0.reborrow(), name.1.reborrow()),
                    limits,
                )?;
                return renamed.with_visibility(
                    &path,
                    Props::new().with(visibility.0.reborrow(), visibility.1.reborrow()),
                    limits,
                );
            }
        }
    }
    if let Some((key, value)) = props
        .iter()
        .find(|(key, _)| SHEET_WRITE_TABLE.lookup(key.as_str()).is_some_and(|(_,entry)|
           matches!(entry.access, crate::registry::Access::Set(SheetSetter::Page(i)) if size_or_text(i)) ||
            key.eq_ignore_ascii_case("autoFilter")))
        && props.iter().any(|(k, _)| {
            ["name", "hidden", "visibility"]
                .iter()
                .any(|n| k.eq_ignore_ascii_case(n))
        })
    {
        admit_sheet_property(&[(key.reborrow(), value.reborrow())], limits)?;
        return Err(Error::new(
            Code::UnsupportedProperty,
            "set the XLS worksheet property separately from a tab rename or visibility change",
        )
        .with_property_wire(key.as_str())
        .with_format(FileFormat::Xls));
    }
    let (assignment, staged_bytes) = match admit_sheet_property(props.as_slice(), limits) {
        Err(error) if error.code() == Code::InvalidArgument && props.len() > 1 => {
            // A rename normally runs separately. Preserve a specific link
            // refusal so warning mode can still apply the other settings.
            let mut names = props.iter().filter(|(k, _)| k.eq_ignore_ascii_case("name"));
            if let Some((key, value)) = names.next()
                && names.next().is_none()
                && let Err(reason) = set_sheet_with_limits(
                    file,
                    target,
                    &Props::new().with(key.reborrow(), value.reborrow()),
                    limits,
                )
                && reason.code() == Code::UnsupportedProperty
            {
                return Err(reason);
            }
            return Err(error);
        },
        result => result?,
    };
    let positions = resolve_sheet_targets(file, &target, limits)?;
    let staged = positions
        .len()
        .checked_mul(staged_bytes)
        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
    if staged > limits.max_staged_bytes() {
        return Err(staged_limit(staged, limits.max_staged_bytes()));
    }
    if positions.len() > 1 && matches!(assignment, SheetAssignment::Name(_)) {
        return Err(Error::new(
            Code::InvalidArgument,
            "an XLS worksheet rename requires exactly one sheet target",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire("name"));
    }
    if positions.is_empty() {
        return no_op(file, limits);
    }
    if limits.max_operations() < 1 {
        return Err(operation_limit(1, limits.max_operations()));
    }
    let name = match assignment {
        SheetAssignment::Name(name) => name,
        SheetAssignment::Settings(settings) => {
            use super::super::feature_write::native;
            file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
            let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
            for sheet in positions {
                settings.stage(&mut edit, sheet).map_err(|err| {
                    if let Some(name) = err.property_wire()
                        && let Some((key, _)) = props.iter().find(|(key, _)| {
                            SHEET_WRITE_TABLE
                                .lookup(key.as_str())
                                .is_some_and(|(_, e)| e.spec.name == name)
                        })
                    {
                        return err.with_property_wire(key.as_str());
                    }
                    err
                })?;
            }
            return file.publish_features(edit.commit().map_err(native)?, limits);
        },
        SheetAssignment::Visibility(state) => {
            file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
            // The native selector and publisher also check workbook structure protection,
            // signed sources and the last visible worksheet.
            let package =
                file.editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
            let mut edit = package
                .edit_sheet_visibility()
                .map_err(native_value_error)?;
            let keep_very_hidden = state == litchi_xls::SheetVisibility::Hidden
                && props.as_slice()[0].0.eq_ignore_ascii_case("hidden");
            for index in positions {
                if keep_very_hidden
                    && file.owner().workbook().sheet(index)?.is_some_and(|tab| {
                        tab.visibility() == litchi_xls::SheetVisibility::VeryHidden
                    })
                {
                    continue;
                }
                edit.set_visibility(
                    litchi_xls::sheet_visibility::Selector::Position(Position::new(index)),
                    state,
                )
                .map_err(native_value_error)?;
            }
            // The visibility value has already parsed. At commit the
            // workbook must still have at least one visible tab.
            let native = edit.commit().map_err(|error| {
                if let litchi_xls::Error::Refused(refusal) = &error
                    && refusal.kind() == litchi_core::edit::RefusalKind::InvalidValue
                {
                    return Error::new(
                        Code::UnsupportedProperty,
                        "show another tab before hiding the last visible XLS tab",
                    )
                    .with_format(FileFormat::Xls)
                    .with_property_wire(props.as_slice()[0].0.as_str());
                }
                native_value_error(error)
            })?;
            let (package, patch) = native.into_parts();
            if patch.is_noop() {
                return no_op(file, limits);
            }
            if file.signature() == super::super::Signature::Signed {
                return Err(super::super::signature::refusal(FileFormat::Xls));
            }
            let snapshot_bytes = patch.before().len().saturating_add(patch.after().len());
            if snapshot_bytes > limits.max_snapshot_bytes() {
                return Err(snapshot_limit(snapshot_bytes, limits.max_snapshot_bytes()));
            }
            let after = file.with_package(package)?;
            file.check_source_for_write()?;
            return Ok(WriteCommit {
                before: file.clone(),
                after,
                patch: StepPatch::Visibility(patch),
                operations: 1,
                snapshot_bytes,
            });
        },
    };
    let position = positions[0];
    super::super::structure::validate_sheet_name(file, Some(position), &name)?;
    if file
        .owner()
        .workbook()
        .sheet(position)?
        .is_some_and(|current| current.name() == name)
    {
        return no_op(file, limits);
    }
    file.preflight_snapshot_bytes(limits.max_snapshot_bytes(), staged)?;
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    edit.rename_sheet(Selector::Position(Position::new(position)), &name)
        .map_err(native_edit_error)?;
    let native = edit.commit().map_err(|error| {
        if let litchi_xls::package::edit::Error::CellValues(
            litchi_xls::Error::UnsupportedFeature(message),
        ) = error
        {
            return Error::new(Code::UnsupportedProperty, message)
                .with_format(FileFormat::Xls)
                .with_property_wire(props.as_slice()[0].0.as_str());
        }
        let error = native_edit_error(error);
        if error.code() == Code::UnsupportedProperty {
            return error.with_property_wire(props.as_slice()[0].0.as_str());
        }
        error
    })?;
    finish_commit(file, native, 1, limits)
}

fn title_band(text: &str, rows: bool) -> Option<(u16, u16)> {
    let index = |s: &str| {
        if rows {
            let s = s.strip_prefix('$').unwrap_or(s);
            if !s.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            u16::try_from(s.parse::<u32>().ok()?.checked_sub(1)?).ok()
        } else {
            let col = litchi_sheet::Column::from_a1(s).ok()?.get();
            u8::try_from(col).ok().map(u16::from)
        }
    };
    let (a, b) = text.split_once(':')?;
    let (a, b) = (index(a)?, index(b)?);
    (a <= b).then_some((a, b))
}

fn freeze_anchor(value: Option<Scalar<'_>>) -> Result<FrozenPanes> {
    use litchi_xls::writer::{Column, Row};
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "expected an XLS cell in A1:IV65536 or none",
        )
    };
    let text = match value {
        None => "",
        Some(Scalar::Text(text)) => text.trim(),
        _ => return Err(invalid()),
    };
    let (row, column) = if text.is_empty()
        || text.eq_ignore_ascii_case("none")
        || text.eq_ignore_ascii_case("false")
    {
        (0, 0)
    } else {
        let cell = litchi_core::selector::CellRef::parse(text).ok_or_else(invalid)?;
        (
            cell.row(),
            u16::try_from(cell.column()).map_err(|_| invalid())?,
        )
    };
    Ok(FrozenPanes::new(
        Row::new(row).map_err(|_| invalid())?,
        Column::new(column).map_err(|_| invalid())?,
    ))
}

fn admit_sheet_property(
    props: &[(crate::Key<'_>, PropValue<'_>)],
    limits: &SemanticLimits,
) -> Result<(SheetAssignment, usize)> {
    let mut assignment = None;
    let mut seen = [false; spec::SHEET_PROPS.len() + 1];
    let mut staged_bytes = WRITE_ENTRY_OVERHEAD;
    for (key, value) in props {
        let (_, entry) = SHEET_WRITE_TABLE.resolve(key.as_str()).map_err(|error| {
            error
                .with_format(FileFormat::Xls)
                .with_property_wire(key.as_str().to_owned())
        })?;
        let entry = *entry;
        entry
            .prepare(Operation::Set, value, |setter, value| match setter {
                SheetSetter::Page(i) => {
                    if std::mem::replace(&mut seen[i], true) {
                        return Err(duplicate_sheet_property().with_property_wire(entry.spec.name));
                    }
                    if i == spec::AUTO_FILTER {
                        let raw = value.map_or_else(String::new, |v| v.to_string());
                        settings(&mut assignment)?.filter = Some((
                            key.as_str().to_owned(),
                            SheetFilter::parse(key.as_str(), &raw)?,
                        ));
                        return Ok(());
                    }
                    let page = settings(&mut assignment)?.page.get_or_insert_default();
                    let invalid = || {
                        Error::new(Code::InvalidValue, "invalid XLS page setting")
                            .with_property_wire(entry.spec.name)
                    };
                    if i == spec::TAB_COLOR {
                        page.tab_color = Some(
                            value
                                .map(|v| super::super::style::rgb(Some(v)).ok_or_else(invalid))
                                .transpose()?,
                        );
                        return Ok(());
                    }
                    let s = match value {
                        Some(Scalar::Length(length)) if i == spec::ROW_HEIGHT => {
                            page.default_row_height = Some((length.points()*20.0).round() as u16);
                            return Ok(());
                        },
                        Some(Scalar::Number(width)) if i == spec::COL_WIDTH => {
                            page.default_column_width = Some((width*256.0).round() as u16);
                            return Ok(());
                        },
                        Some(Scalar::Int(width)) if i == spec::COL_WIDTH => {
                            page.default_column_width = Some((width*256) as u16);
                            return Ok(());
                        },
                        Some(Scalar::Bool(flag)) if i == 4 => {
                            page.protect = Some(flag);
                            return Ok(());
                        },
                        Some(Scalar::Text(s)) => s,
                        None => "",
                        _ => return Err(invalid()),
                    };
                    staged_bytes = staged_bytes.saturating_add(s.len());
                    if staged_bytes > limits.max_staged_bytes() {
                        return Err(staged_limit(staged_bytes, limits.max_staged_bytes()));
                    }
                    match i {
                        4 => page.protect = Some(false),
                        9 => {
                            let s = s.trim();
                            let mut areas = Vec::new();
                            if !s.is_empty()
                                && !s.eq_ignore_ascii_case("none")
                                && !s.eq_ignore_ascii_case("false")
                            {
                                for range in s.split(',') {
                                    areas.push(
                                        super::super::feature_write::parse_area(range)
                                            .ok_or_else(invalid)?,
                                    );
                                }
                            }
                            page.areas = Some(areas);
                        },
                        10 | 11 => {
                            let band = if s.is_empty() {
                                None
                            } else {
                                Some(title_band(s, i == 10).ok_or_else(invalid)?)
                            };
                            if i == 10 {
                                page.rows = Some(band);
                            } else {
                                page.columns = Some(band);
                            }
                        },
                        spec::ALTERNATE.. if i < spec::SHEET_PROPS.len() => {
                            page_text::validate(i,s)?;
                            settings(&mut assignment)?.text.push((i,s.to_owned()));
                        },
                        12 => page.header = Some(s.into()),
                        13 => page.footer = Some(s.into()),
                        _ => page
                            .set_password(s)
                            .map_err(super::super::feature_write::native)?,
                    }
                    Ok(())
                },
                SheetSetter::Zoom | SheetSetter::Direction | SheetSetter::Freeze => {
                    let SheetSettings {
                        zoom, rtl, freeze, ..
                    } = settings(&mut assignment)?;
                    match (setter, value) {
                        (SheetSetter::Zoom, Some(Scalar::Int(n))) if zoom.is_none() => {
                            *zoom = Some(n as u16)
                        },
                        (SheetSetter::Direction, Some(Scalar::Token(t))) if rtl.is_none() => {
                            *rtl = Some(t == "rtl")
                        },
                        (SheetSetter::Freeze, value) if freeze.is_none() => {
                            *freeze = Some(freeze_anchor(value)?)
                        },
                        _ => {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "invalid or duplicate worksheet view property",
                            )
                            .with_property_wire(entry.spec.name));
                        },
                    }
                    Ok(())
                },
                SheetSetter::Hidden | SheetSetter::Visibility => {
                    if matches!(assignment, Some(SheetAssignment::Settings(_))) {
                        return Err(mixed_view_properties());
                    }
                    if assignment.is_some() {
                        return Err(duplicate_sheet_property());
                    }
                    use litchi_xls::SheetVisibility::{Hidden, VeryHidden, Visible};
                    let state = match (setter, value) {
                        (SheetSetter::Hidden, Some(Scalar::Bool(true))) => Hidden,
                        (SheetSetter::Hidden, Some(Scalar::Bool(false))) => Visible,
                        (SheetSetter::Visibility, Some(Scalar::Token(v) | Scalar::Text(v)))
                            if v.eq_ignore_ascii_case("veryHidden") =>
                        {
                            VeryHidden
                        },
                        (SheetSetter::Visibility, Some(Scalar::Token(v) | Scalar::Text(v)))
                            if v.eq_ignore_ascii_case("visible") =>
                        {
                            Visible
                        },
                        (SheetSetter::Visibility, Some(Scalar::Token(v) | Scalar::Text(v)))
                            if v.eq_ignore_ascii_case("hidden") =>
                        {
                            Hidden
                        },
                        _ => {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "invalid worksheet tab visibility",
                            )
                            .with_property_wire(entry.spec.name));
                        },
                    };
                    assignment = Some(SheetAssignment::Visibility(state));
                    Ok(())
                },
                SheetSetter::Name => {
                    if matches!(assignment, Some(SheetAssignment::Settings(_))) {
                        return Err(mixed_view_properties());
                    }
                    if assignment.is_some() {
                        return Err(duplicate_sheet_property());
                    }
                    let Some(Scalar::Text(value)) = value else {
                        return Err(Error::new(
                            Code::InvalidValue,
                            "an XLS worksheet name requires text",
                        )
                        .with_format(FileFormat::Xls)
                        .with_property_wire("name"));
                    };
                    staged_bytes = staged_bytes
                        .checked_add(value.len())
                        .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    assignment = Some(SheetAssignment::Name(value.to_owned()));
                    Ok(())
                },
            })
            .map_err(|error| {
                let error = error.with_format(FileFormat::Xls);
                if matches!(entry.access, crate::registry::Access::Set(SheetSetter::Page(i)) if size_or_text(i)) || key.eq_ignore_ascii_case("autoFilter") {
                    error.with_property_wire(key.as_str())
                } else {
                    error
                }
            })?;
    }
    let Some(assignment) = assignment else {
        return Err(Error::new(
            Code::InvalidArgument,
            "an XLS worksheet write requires a name, tab visibility or sheet settings",
        )
        .with_format(FileFormat::Xls));
    };
    Ok((assignment, staged_bytes))
}

fn resolve_sheet_targets(
    file: &Xls,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Vec<usize>> {
    let mut positions = Vec::new();
    let mut seen = HashSet::new();
    if let Some(path) = target.path() {
        let node = crate::path::resolve::get(&Nav::new(file), path)?;
        append_sheet(&mut positions, &mut seen, node, limits)?;
    } else if let Some(query) = target.query() {
        let walk = crate::query::run(Nav::new(file), query)?;
        if !walk.plan().diagnostics().is_empty() {
            return Err(invalid_query());
        }
        for node in walk.write_targets(Code::UnsupportedElement) {
            append_sheet(&mut positions, &mut seen, node?, limits)?;
        }
    } else {
        return Err(empty_target());
    }
    file.check_source()?;
    Ok(positions)
}

fn append_sheet(
    positions: &mut Vec<usize>,
    seen: &mut HashSet<usize>,
    node: Node<'_>,
    limits: &SemanticLimits,
) -> Result<()> {
    if node.element() != Kind::Sheet {
        return Err(Error::new(
            Code::UnsupportedElement,
            "an XLS worksheet write target must be a sheet",
        )
        .with_format(FileFormat::Xls));
    }
    let position = node.sheet_position();
    if seen.contains(&position) {
        return Ok(());
    }
    let count = positions
        .len()
        .checked_add(1)
        .ok_or_else(|| expanded_limit(usize::MAX, limits.max_expanded_targets()))?;
    if count > limits.max_expanded_targets() {
        return Err(expanded_limit(count, limits.max_expanded_targets()));
    }
    positions
        .try_reserve(1)
        .map_err(|_| allocation("XLS worksheet targets"))?;
    seen.try_reserve(1)
        .map_err(|_| allocation("XLS worksheet target identities"))?;
    seen.insert(position);
    positions.push(position);
    Ok(())
}

fn mixed_view_properties() -> Error {
    Error::new(
        Code::InvalidArgument,
        "set worksheet settings separately from the name or tab visibility",
    )
    .with_format(FileFormat::Xls)
}

fn duplicate_sheet_property() -> Error {
    Error::new(
        Code::InvalidArgument,
        "the same XLS sheet property was supplied more than once",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("name")
}
