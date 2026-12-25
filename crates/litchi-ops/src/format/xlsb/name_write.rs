//! Immutable XLSB defined-name writes.
//!
//! `add("/", namedrange, {name, ref, scope?})` sets a defined name that
//! refers to a worksheet range (`Sheet1!$A$1:$B$5`), `set("/namedrange[N]",
//! {ref})` replaces its reference, and `remove("/namedrange[N]")` removes
//! it. Each stages one native structural edit
//! ([`litchi_xlsb::cell_values::structure::Edit::set_defined_name`]), which
//! splices only the workbook stream's `BrtName` and extern-sheet records.
//! Names are appended, and removal preserves parser-proven name references.

use litchi_core::selector::{CellRange, Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_sheet::names::{BuiltinName, NameBinding, NameScope, NameTable};
use litchi_xlsb::formula::Range;
use litchi_xlsb::named_ranges::Entry as NameEntry;
use litchi_xlsb::sheet::Selector as NativeSelector;

use super::Nav;
use super::Xlsb;
use super::node::Item;
use super::spec::{Kind, NAMED_RANGE_WRITE_TABLE, NamedRangeSetter};
use super::write::{Commit, NativeStructureOptions, native_error, package_from_editor};
use crate::error::{Code, Error, Result};
use crate::new_node::NewNode;
use crate::props::Props;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;
use crate::value::Scalar;

#[derive(Debug, Default)]
struct NameAssignments {
    name: Option<String>,
    reference: Option<String>,
    scope: Option<String>,
    comment: Option<Option<String>>,
}

fn admit(operation: Operation, props: &Props<'_>) -> Result<NameAssignments> {
    let mut assignments = NameAssignments::default();
    for (key, value) in props.iter() {
        let (_, entry) = NAMED_RANGE_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|error| error.with_property_wire(key.as_str().to_owned()))?;
        let entry = *entry;
        entry
            .prepare(operation, value, |setter, value| {
                if setter == NamedRangeSetter::Comment {
                    let text = match value {
                        Some(Scalar::Text(text)) => Some(text.to_owned()),
                        None => None,
                        _ => return Err(invalid_comment()),
                    };
                    return match assignments.comment.replace(text) {
                        Some(_) => Err(repeated(entry.spec.name)),
                        None => Ok(()),
                    };
                }
                let Some(Scalar::Text(text)) = value else {
                    return Err(Error::new(Code::InvalidValue, "the property must be text")
                        .with_property_wire(entry.spec.name));
                };
                let slot = match setter {
                    NamedRangeSetter::Name => &mut assignments.name,
                    NamedRangeSetter::Ref => &mut assignments.reference,
                    _ => &mut assignments.scope,
                };
                if slot.is_some() {
                    return Err(repeated(entry.spec.name));
                }
                *slot = Some(text.to_owned());
                Ok(())
            })
            .map_err(|error| error.with_format(FileFormat::Xlsb))?;
    }
    Ok(assignments)
}

#[cold]
fn repeated(property: &'static str) -> Error {
    Error::new(
        Code::InvalidArgument,
        "the same XLSB defined-name property was supplied more than once",
    )
    .with_property_wire(property)
}

#[cold]
fn invalid_comment() -> Error {
    Error::new(
        Code::InvalidValue,
        "a defined-name comment is text of at most 255 characters",
    )
    .with_format(FileFormat::Xlsb)
    .with_property_wire("comment")
}

/// Set or remove the comment of the name at the visible `index`.
fn set_comment(
    file: &Xlsb,
    index: usize,
    comment: Option<&str>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    if comment.is_some_and(|text| text.encode_utf16().count() > 255) {
        return Err(invalid_comment());
    }
    let ordinal = file
        .named_ranges()?
        .physical(index)
        .ok_or_else(ambiguous_name)?;
    let base = file.editor_for_write()?;
    file.edit_settings(&base, limits.max_snapshot_bytes(), &mut |edit| {
        edit.set_name_comment(ordinal, comment)
            .map_err(super::feature_write::authored)
    })
}

/// Resolve `Sheet!$A$1:$B$2` to a worksheet's catalog position and range.
fn parse_reference(file: &Xlsb, text: &str) -> Result<(usize, Range)> {
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "a defined-name reference is a sheet-qualified range such as Sheet1!$A$1:$B$2",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("ref")
    };
    let text = text.trim();
    litchi_sheet::formula::text::parse(text).map_err(|_| invalid())?;
    let text = text.strip_prefix('=').unwrap_or(text).trim();
    let (sheet, area) = text.rsplit_once('!').ok_or_else(invalid)?;
    let sheet = match sheet
        .strip_prefix('\'')
        .and_then(|rest| rest.strip_suffix('\''))
    {
        Some(quoted) => quoted.replace("''", "'"),
        None => sheet.to_owned(),
    };
    let position = sheet_position(file, &sheet, "ref")?;
    let area: String = area.chars().filter(|character| *character != '$').collect();
    let range = CellRange::parse(&area).ok_or_else(invalid)?;
    let (first, last) = (range.start(), range.end());
    let range = Range::new(
        first.row().min(last.row()),
        first.row().max(last.row()),
        first.column().min(last.column()),
        first.column().max(last.column()),
    )
    .map_err(|_| invalid())?;
    Ok((position, range))
}

fn sheet_position(file: &Xlsb, name: &str, property: &'static str) -> Result<usize> {
    let catalog = file.catalog()?;
    let tab = catalog.select(name)?.ok_or_else(|| {
        Error::new(Code::InvalidValue, "the defined name names a missing sheet")
            .with_format(FileFormat::Xlsb)
            .with_property_wire(property)
    })?;
    if !tab.kind().is_worksheet() {
        return Err(
            Error::new(Code::InvalidValue, "a defined name refers to a worksheet")
                .with_format(FileFormat::Xlsb)
                .with_property_wire(property),
        );
    }
    Ok(tab.position().get())
}

fn edit(file: &Xlsb, limits: &SemanticLimits) -> Result<litchi_xlsb::cell_values::structure::Edit> {
    let package = package_from_editor(file.editor_for_write()?);
    let native_limits = litchi_xlsb::cell_values::TransferLimits::new(
        limits.max_snapshot_bytes(),
        limits.max_expanded_targets(),
        1,
        limits.max_snapshot_bytes(),
    );
    package
        .edit_with_options(NativeStructureOptions::new().transfer_limits(native_limits))
        .map_err(native_error)
}

fn name_error(error: litchi_xlsb::package::PackageError) -> Error {
    match error {
        litchi_xlsb::package::PackageError::InvalidFormula(_) => Error::new(
            Code::InvalidValue,
            "the XLSB defined name is not a valid name",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("name"),
        error => native_error(error),
    }
}

fn commit(
    file: &Xlsb,
    edit: litchi_xlsb::cell_values::structure::Edit,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let native = edit.commit().map_err(name_error)?;
    let commit = Commit::from_native(file, native, limits.max_snapshot_bytes())?;
    Ok(commit)
}

fn named_range_path(index: usize) -> Path<'static> {
    Path::from_steps([Step::new("namedrange").with(Predicate::Index(Position::new(index)))])
}

fn binding(entry: &NameEntry, ordinal: usize) -> Result<NameBinding> {
    let scope = NameScope::from_sheet(entry.scope);
    let builtin = entry
        .built_in
        .then(|| BuiltinName::from_name(&entry.name))
        .flatten();
    let identity = NameBinding::new(ordinal, scope, builtin, entry.name.clone());
    if (entry.built_in && builtin.is_none())
        || (!entry.built_in
            && NameBinding::from_xml(ordinal, scope, &entry.name)
                .builtin
                .is_some())
    {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "this defined name has no unambiguous editable spelling",
        )
        .with_format(FileFormat::Xlsb));
    }
    Ok(identity)
}

/// `add` of a `namedrange` under the workbook.
pub(super) fn add_named_range(
    file: &Xlsb,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let assignments = admit(Operation::Add, node.props())?;
    let missing = |property: &'static str| {
        Error::new(
            Code::InvalidArgument,
            "a defined name needs `name` and `ref`",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire(property)
    };
    let name = assignments.name.ok_or_else(|| missing("name"))?;
    let reference = assignments.reference.ok_or_else(|| missing("ref"))?;
    let (sheet, range) = parse_reference(file, &reference)?;
    let scope = assignments
        .scope
        .filter(|scope| !scope.eq_ignore_ascii_case("workbook"))
        .map(|scope| sheet_position(file, &scope, "scope"))
        .transpose()?;
    let entries = file.defined_name_entries()?;
    let mut table = NameTable::default();
    for (i, entry) in entries.iter().enumerate() {
        table.push_binding(binding(entry, i)?);
    }
    let identity = NameBinding::from_xml(0, NameScope::from_sheet(scope), &name);
    let ranges = file.named_ranges()?;
    let index = match table.declaration(&identity) {
        Some(entry) => ranges.position(entry.ordinal).ok_or_else(ambiguous_name)?,
        None if table
            .entries()
            .iter()
            .any(|entry| entry.same_identity(&identity)) =>
        {
            return Err(ambiguous_name());
        },
        None => ranges.names.len(),
    };
    let mut edit = edit(file, limits)?;
    edit.set_defined_name(
        &name,
        scope.map(NativeSelector::from),
        NativeSelector::from(sheet),
        range,
    )
    .map_err(name_error)?
    .ok_or_else(internal_missing_tab)?;
    let added = commit(file, edit, limits)?;
    let commit = match assignments.comment {
        None => added,
        Some(comment) => {
            let prior = added.snapshot_bytes();
            let last = set_comment(added.file(), index, comment.as_deref(), limits)?;
            if last.is_noop() {
                added
            } else {
                file.combine(prior, last, limits)?
            }
        },
    };
    Ok((commit, named_range_path(index)))
}

fn internal_missing_tab() -> Error {
    Error::new(Code::PathNotFound, "the selected XLSB tab is absent").with_format(FileFormat::Xlsb)
}

/// The defined name a target path selects, if it selects one.
fn selected_name(file: &Xlsb, target: &TargetArg<'_>) -> Result<Option<(NameBinding, usize)>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    if path
        .path()
        .steps()
        .last()
        .is_none_or(|step| step.name() != "namedrange")
    {
        return Ok(None);
    }
    let node = crate::path::resolve::get(&Nav::new(file), path)?;
    if node.element() != Kind::NamedRange {
        return Ok(None);
    }
    let Item::NamedRange(index) = node.item() else {
        return Ok(None);
    };
    let ordinal = file
        .named_ranges()?
        .physical(*index)
        .ok_or_else(ambiguous_name)?;
    let entries = file.defined_name_entries()?;
    let identity = binding(entries.get(ordinal).ok_or_else(ambiguous_name)?, ordinal)?;
    // Native writes select by scoped spelling. Refuse a duplicate before
    // passing that spelling to the editor.
    for (i, other) in entries.iter().enumerate() {
        if i != ordinal
            && other.scope == entries[ordinal].scope
            && binding(other, i)?.same_identity(&identity)
        {
            return Err(ambiguous_name());
        }
    }
    Ok(Some((identity, *index)))
}

fn ambiguous_name() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "the XLSB name does not identify one editable declaration",
    )
    .with_format(FileFormat::Xlsb)
}

fn selector(scope: NameScope) -> Option<NativeSelector<'static>> {
    match scope {
        NameScope::Workbook => None,
        NameScope::Sheet(i) => Some(i.into()),
    }
}

/// `set` of a defined name's `ref` and `comment`; `None` for targets that are not names.
pub(super) fn try_set_named_range(
    file: &Xlsb,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Commit>> {
    let Some((entry, index)) = selected_name(file, target)? else {
        return Ok(None);
    };
    let assignments = admit(Operation::Set, props)?;
    let Some(reference) = assignments.reference else {
        if let Some(comment) = assignments.comment {
            return set_comment(file, index, comment.as_deref(), limits).map(Some);
        }
        return Err(Error::new(
            Code::InvalidArgument,
            "a defined-name set needs `ref` or `comment`",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("ref"));
    };
    let (sheet, range) = parse_reference(file, &reference)?;
    let mut edit = edit(file, limits)?;
    edit.set_defined_name(
        &entry.formula_spelling(),
        selector(entry.scope),
        NativeSelector::from(sheet),
        range,
    )
    .map_err(name_error)?
    .ok_or_else(internal_missing_tab)?;
    let changed = commit(file, edit, limits)?;
    let Some(comment) = assignments.comment else {
        return Ok(Some(changed));
    };
    let prior = if changed.is_noop() {
        0
    } else {
        changed.snapshot_bytes()
    };
    let last = set_comment(changed.file(), index, comment.as_deref(), limits)?;
    if last.is_noop() {
        return Ok(Some(changed));
    }
    file.combine(prior, last, limits).map(Some)
}

/// `remove` of a defined name; `None` for targets that are not names.
pub(super) fn try_remove_named_range(
    file: &Xlsb,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Commit>> {
    let Some((entry, _)) = selected_name(file, target)? else {
        return Ok(None);
    };
    let mut edit = edit(file, limits)?;
    edit.remove_defined_name(&entry.formula_spelling(), selector(entry.scope))
        .map_err(name_error)?
        .ok_or_else(internal_missing_tab)?;
    commit(file, edit, limits).map(Some)
}
