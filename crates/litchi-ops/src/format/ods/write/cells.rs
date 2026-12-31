//! Admission and staging of ODS cell and range assignments.

use std::collections::BTreeMap;
use std::num::NonZeroUsize;

use litchi_core::FileFormat;
use litchi_ods::{Cell, CellValue, Merge, Sheet};

use super::super::spec::{CELL_WRITE_TABLE, CellSetter, FormatKey, MERGE_WRITE_TABLE, MergeSetter};
use super::super::{Ods, feature_write, index, node};
use super::{
    Commit, Target, finish, formatting, leaf, limit, no_op, odf_leaf, refusal, stage_cells,
};
use crate::error::{Code, Error, Result};
use crate::format::workbook::cell_type::{self, CellType};
mod typed;
use crate::format::workbook::merge::{MergeWord, merge_word};
use crate::node::Value;
use crate::props::{PropValue, Props};
use crate::registry::Operation;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;

/// The bytes one staged cell change charges beyond its text.
const CELL_CHARGE: usize = 64;

/// The cell assignments of one `set` call, in key order.
#[derive(Debug, Default)]
pub(super) struct CellAssignments {
    value: Option<Option<(CellValue, String)>>,
    kind: Option<CellType>,
    number: Option<(CellValue, String)>,
    clear: bool,
    formula: Option<Option<String>>,
    style: Option<Option<String>>,
    format: Vec<(FormatKey, &'static str, Value<'static>)>,
    merge: Option<bool>,
    extras: Option<Box<CellExtras>>,
    bytes: usize,
}

/// The cell-only fields of one assignment. A missing field leaves it alone,
/// while an explicit null removes it.
#[derive(Debug, Clone, Default)]
struct CellExtras {
    link: Option<Option<String>>,
    tooltip: Option<Option<String>>,
    display: Option<Option<String>>,
    merge: Option<Option<String>>,
}

impl CellExtras {
    fn edits_link(&self) -> bool {
        self.link.is_some() || self.tooltip.is_some() || self.display.is_some()
    }

    fn edit_link(&self, cell: &mut Cell, sheet: &str, value_set: bool) -> Result<()> {
        if !self.edits_link() {
            return Ok(());
        }
        if cell.hyperlinks.len() > 1 {
            return Err(refusal(
                Code::UnsupportedCapability,
                "an ODS cell link edit requires at most one hyperlink",
            ));
        }
        let current = cell.hyperlinks.pop();
        let mut link = match &self.link {
            Some(target) => {
                let Some(target) = target
                    .as_deref()
                    .filter(|s| !s.is_empty() && !s.eq_ignore_ascii_case("none"))
                else {
                    if self.tooltip.is_some() || self.display.is_some() {
                        return Err(refusal(
                            Code::InvalidArgument,
                            "cannot set a tooltip or display text while removing a link",
                        ));
                    }
                    return Ok(());
                };
                let href =
                    if target.starts_with('#') || (!target.contains(':') && target.contains('!')) {
                        feature_write::location_href(sheet, target)
                    } else {
                        target.to_owned()
                    };
                match current {
                    Some(mut link) => {
                        if link.href != href {
                            link.href = href;
                            link.title = None;
                        }
                        link
                    },
                    None => litchi_ods::Link::new(href),
                }
            },
            None => current.ok_or_else(|| {
                refusal(
                    Code::UnsupportedProperty,
                    "a tooltip or display text needs a link on the cell",
                )
            })?,
        };
        if let Some(title) = &self.tooltip {
            link.title.clone_from(title);
        }
        // OpenDocument 1.3 Part 3 §6.1.8. The display is the actual text:a
        // content. It cannot independently override a value or cached formula.
        let fallback = link.href.trim_start_matches('#');
        let display: &str = match &self.display {
            Some(Some(s)) => s,
            // Without a display of its own, the link shows the text the cell has.
            _ if !cell.text.is_empty() => &cell.text,
            _ => fallback,
        };
        if display != cell.text {
            if value_set
                || cell.formula.is_some()
                || !matches!(cell.value, CellValue::Empty | CellValue::Text(_))
            {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "the ODS link display would replace the cell value",
                )
                .with_property_wire("display"));
            }
            let text = display.to_owned();
            cell.value = CellValue::Text(text.clone());
            cell.text = text;
        }
        if cell.text.is_empty()
            || cell.text.contains(['\n', '\r'])
            || link
                .title
                .as_deref()
                .is_some_and(|s| s.contains(['\n', '\r', '\t']))
        {
            return Err(refusal(
                Code::InvalidValue,
                "an ODS cell link requires one nonempty paragraph and a single-line tooltip",
            ));
        }
        link.text.clone_from(&cell.text);
        cell.add_hyperlink(0..cell.text.len(), link)
            .map_err(|e| leaf(e, Code::InvalidValue).with_property_wire("link"))
    }
}

impl CellAssignments {
    /// Admit `props` through the cell registry (and the merge registry for
    /// ranges). A formula is for the sheet at position `on` of `file`.
    pub(super) fn admit(
        props: &Props<'_>,
        ranges: bool,
        file: &Ods,
        on: Option<u32>,
    ) -> Result<Self> {
        let mut out = Self::default();
        if props.is_empty() {
            return Err(refusal(
                Code::InvalidArgument,
                "a cell set needs at least one property",
            ));
        }
        for (key, value) in props.iter() {
            let name = key.as_str();
            if ranges && name.eq_ignore_ascii_case("merge") {
                let (_, entry) = MERGE_WRITE_TABLE.resolve(name)?;
                let entry = *entry;
                entry
                    .prepare(Operation::Set, value, |MergeSetter::Merge, value| {
                        out.merge = Some(matches!(value, Some(Scalar::Bool(true))));
                        Ok(())
                    })
                    .map_err(|error| error.with_format(FileFormat::Ods))?;
                continue;
            }
            let (_, entry) = CELL_WRITE_TABLE.resolve(name).map_err(|error| {
                error
                    .with_format(FileFormat::Ods)
                    .with_property_wire(name.to_owned())
            })?;
            let entry = *entry;
            entry
                .prepare(Operation::Set, value, |setter, scalar| {
                    out.bytes = out.bytes.saturating_add(value_bytes(value));
                    match setter {
                        CellSetter::Link
                        | CellSetter::Tooltip
                        | CellSetter::Display
                        | CellSetter::Merge => {
                            if ranges {
                                return Err(refusal(
                                    Code::UnsupportedProperty,
                                    "this property requires a cell target",
                                ));
                            }
                            let extras = out.extras.get_or_insert_default();
                            let field = match setter {
                                CellSetter::Link => &mut extras.link,
                                CellSetter::Tooltip => &mut extras.tooltip,
                                CellSetter::Display => &mut extras.display,
                                _ => &mut extras.merge,
                            };
                            let text = match scalar {
                                Some(Scalar::Text(s)) => Some(s.to_owned()),
                                None => None,
                                _ => {
                                    return Err(refusal(
                                        Code::InvalidValue,
                                        "expected a text property",
                                    ));
                                },
                            };
                            if field.replace(text).is_some() {
                                return Err(refusal(
                                    Code::InvalidArgument,
                                    "a property was assigned more than once",
                                ));
                            }
                        },
                        CellSetter::Value => {
                            if out.value.is_some() && props.types_cell_value() {
                                return Err(refusal(Code::InvalidArgument, "duplicate cell value"));
                            }
                            out.value = Some(scalar.map(cell_value).transpose()?);
                        },
                        CellSetter::Type => {
                            let kind = CellType::of(scalar)
                                .ok_or_else(|| refusal(Code::InvalidValue, cell_type::UNKNOWN))?;
                            if matches!(kind, CellType::Error | CellType::RichText) {
                                return Err(refusal(
                                    Code::UnsupportedProperty,
                                    "ODS cell types are string, number, boolean or date",
                                ));
                            }
                            if out.kind.replace(kind).is_some() {
                                return Err(refusal(Code::InvalidArgument, "duplicate cell type"));
                            }
                        },
                        CellSetter::Clear => {
                            if !matches!(scalar, Some(Scalar::Bool(true))) {
                                return Err(refusal(
                                    Code::InvalidValue,
                                    "`clear` accepts only true",
                                )
                                .with_property_wire("clear"));
                            }
                            out.clear = true;
                        },
                        CellSetter::Formula => {
                            out.formula = Some(match scalar {
                                Some(Scalar::Text(text)) => {
                                    Some(super::formula::token(text, &|word| {
                                        super::formula::owner(file, on, word)
                                    })?)
                                },
                                None => None,
                                Some(_) => {
                                    return Err(refusal(
                                        Code::InvalidValue,
                                        "an ODS formula requires text",
                                    )
                                    .with_property_wire("formula"));
                                },
                            });
                        },
                        CellSetter::Format(key) => {
                            let scalar = scalar.ok_or_else(|| {
                                refusal(Code::InvalidValue, "missing ODS format value")
                            })?;
                            if key == FormatKey::NumberFormat
                                && let Scalar::Text(code) = scalar
                            {
                                typed::check_format(code)?;
                            }
                            let value = Value::from(scalar).into_owned();
                            if out.format.iter().any(|p| p.0 == key) {
                                return Err(refusal(
                                    Code::InvalidArgument,
                                    "duplicate ODS cell formatting property",
                                ));
                            }
                            out.format.push((key, entry.spec.name, value));
                        },
                        CellSetter::Style => {
                            out.style = Some(match scalar {
                                Some(Scalar::Text(text)) => Some(text.to_owned()),
                                None => None,
                                Some(_) => {
                                    return Err(refusal(
                                        Code::InvalidValue,
                                        "an ODS cell style requires a style name",
                                    )
                                    .with_property_wire("style"));
                                },
                            });
                        },
                    }
                    Ok(())
                })
                .map_err(|error| {
                    error
                        .with_format(FileFormat::Ods)
                        .with_property_wire(name.to_owned())
                })?;
        }
        if let Some(kind) = out.kind {
            if out.clear || matches!(out.value, Some(None)) {
                return Err(
                    refusal(Code::InvalidArgument, cell_type::NOT_CLEAR).with_property_wire("type")
                );
            }
            if out.formula.is_some() {
                return Err(refusal(Code::InvalidArgument, cell_type::NOT_FORMULA)
                    .with_property_wire("type"));
            }
            if let Some(Some((value, _))) = &out.value {
                out.value = Some(Some(
                    typed::convert(value, kind)
                        .map_err(|error| cell_type::spelled(props, error))?,
                ));
            }
        }
        if let Some((number, token)) = props.cell_number() {
            let text = if crate::import::canonical_number(token) {
                token.to_owned()
            } else {
                number.to_string()
            };
            out.number = Some((CellValue::Number(number), text));
        }
        if out.clear && out.extras.as_ref().is_some_and(|e| e.edits_link()) {
            return Err(refusal(
                Code::InvalidArgument,
                "clear cannot be combined with hyperlink properties",
            ));
        }
        if out.clear && (out.value.is_some() || out.formula.is_some()) {
            return Err(refusal(
                Code::InvalidArgument,
                "`clear` cannot be combined with `value` or `formula`",
            ));
        }
        Ok(out)
    }

    /// Whether only content keys (no merge, no style) are assigned.
    pub(super) fn is_content_only(&self) -> bool {
        self.extras.is_none()
            && self.number.is_none()
            && (self.kind.is_none() || self.value.is_some())
            && self.merge.is_none()
            && self.style.is_none()
            && self.format.is_empty()
    }

    // An explicit cache describes the inputs at this command. Removing
    // a formula likewise retains only the result still present here.
    pub(super) fn uses_cache(&self) -> bool {
        matches!(self.formula, Some(None)) || self.formula.is_some() && self.value.is_some()
    }

    /// The staged bytes of one target.
    pub(super) fn charge(&self) -> usize {
        CELL_CHARGE.saturating_add(self.bytes)
    }

    /// The cell `existing` becomes; `None` when nothing changes.
    pub(super) fn apply(
        &self,
        existing: Option<&Cell>,
        sheet: &str,
        inferred: Option<&(CellValue, String)>,
        derived: Option<&String>,
        file: &Ods,
        (tab, row, column): (u32, u32, u32),
    ) -> Result<Option<Cell>> {
        let mut cell = existing.cloned().unwrap_or_else(Cell::empty);
        cell.repeat = NonZeroUsize::MIN;
        if let Some(extras) = &self.extras {
            if cell.merge == Merge::Covered {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "edit the anchor of a merged ODS cell",
                ));
            }
            if extras.edits_link()
                && cell
                    .hyperlinks
                    .iter()
                    .any(|link| link.range() != (0..cell.text.len()))
            {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "the hyperlink covers only part of the cell",
                ));
            }
        }
        if self.clear {
            clear_content(&mut cell);
        }
        let replacement = if let Some(number) = inferred {
            Some(number.clone())
        } else if let Some(kind) = self.kind
            && self.value.is_none()
        {
            if cell.formula.is_some() {
                return Err(
                    refusal(Code::UnsupportedProperty, cell_type::STORED_FORMULA)
                        .with_property_wire("type"),
                );
            }
            if matches!(cell.value, CellValue::Empty)
                || kind == CellType::Date
                    && matches!(cell.value, CellValue::Time(_) | CellValue::Date(_))
            {
                None
            } else {
                Some(typed::convert(&cell.value, kind)?)
            }
        } else {
            self.value
                .as_ref()
                .map(|value| value.clone().unwrap_or((CellValue::Empty, String::new())))
        };
        if let Some((mut new_value, mut new_text)) = replacement {
            // Preserve the stored currency code or percentage and its display
            // when a plain value assignment repeats the underlying amount.
            if self.kind.is_none()
                && let CellValue::Number(n) = &new_value
                && let CellValue::Percentage(old) | CellValue::Currency { value: old, .. } =
                    &cell.value
                && old == n
            {
                new_value.clone_from(&cell.value);
                new_text.clone_from(&cell.text);
            } else if cell.value == new_value
                && matches!(new_value, CellValue::Number(_))
                && crate::import::same_decimal(&cell.text, &new_text)
            {
                new_text.clone_from(&cell.text);
            }
            // A value change would detach a text:a anchor unless the
            // assignment explicitly replaces or removes the link.
            let same = cell.value == new_value && cell.text == new_text;
            if !cell.hyperlinks.is_empty()
                && !same
                && self.extras.as_ref().is_none_or(|e| e.link.is_none())
            {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "the ODS cell holds a hyperlink, which a value set would drop",
                )
                .with_suggestion("clear the cell first (`clear=true`), then set its value"));
            }
            cell.value = new_value;
            cell.text = new_text;
            cell.formula = None;
        }
        if let Some(formula) = &self.formula {
            match formula {
                Some(formula) => {
                    // An explicit value is the caller's cache. A previous
                    // expression's result cannot describe its replacement.
                    if self.value.is_none() && cell.formula.as_ref() != Some(formula) {
                        cell.value = CellValue::Empty;
                        cell.text.clear();
                    }
                    cell.set_formula(formula.clone()).map_err(|error| {
                        leaf(error, Code::InvalidValue).with_property_wire("formula")
                    })?;
                },
                None => cell.clear_formula(),
            }
        }
        if let Some(style) = derived
            .map(Some)
            .or_else(|| self.style.as_ref().map(Option::as_ref))
        {
            match style {
                Some(style) => cell
                    .set_style_name(style.clone())
                    .map_err(|error| leaf(error, Code::InvalidValue).with_property_wire("style"))?,
                None => cell.clear_style_name(),
            }
        }
        if let Some(extras) = &self.extras {
            extras.edit_link(
                &mut cell,
                sheet,
                self.value.is_some() || self.kind.is_some(),
            )?;
        }
        let unchanged = existing.is_some_and(|existing| {
            let mut same = existing.clone();
            same.repeat = NonZeroUsize::MIN;
            same == cell
        }) || (existing.is_none() && cell == Cell::empty());
        // Older ODS cells can carry a date and its display text but no
        // data style. Excel shows the serial until the style is present.
        let needs_style = unchanged
            && self.kind == Some(CellType::Date)
            && matches!(cell.value, CellValue::Date(_) | CellValue::Time(_))
            && cell.style_name.is_none()
            && file.default_cell_style(tab, row, column)?.is_none();
        Ok((!unchanged || needs_style).then_some(cell))
    }
}

/// Remove a cell's value, text, formula, links and external range source,
/// keeping its style and merge role.
pub(super) fn clear_content(cell: &mut Cell) {
    cell.value = CellValue::Empty;
    cell.text.clear();
    cell.formula = None;
    cell.hyperlinks.clear();
    cell.range_source = None;
}

fn value_bytes(value: &PropValue<'_>) -> usize {
    value.as_text().map_or(16, str::len)
}

/// The ODF value and displayed text of a scalar.
fn cell_value(scalar: Scalar<'_>) -> Result<(CellValue, String)> {
    Ok(match scalar {
        Scalar::Bool(value) => (
            CellValue::Boolean(value),
            if value { "TRUE" } else { "FALSE" }.to_owned(),
        ),
        Scalar::Int(value) => {
            let number = value as f64;
            (CellValue::Number(number), value.to_string())
        },
        Scalar::Number(value) => (CellValue::Number(value), value.to_string()),
        Scalar::Text(text) | Scalar::Token(text) => {
            (CellValue::Text(text.to_owned()), text.to_owned())
        },
        Scalar::Length(_) | Scalar::Color(_) | Scalar::List(_) => {
            return Err(refusal(
                Code::InvalidValue,
                "an ODS cell value is text, a number or a boolean",
            )
            .with_property_wire("value"));
        },
    })
}

/// Every logical coordinate of the cell and range targets, per sheet.
pub(super) fn cell_coordinates(
    targets: &[Target],
    limits: &SemanticLimits,
) -> Result<BTreeMap<u32, Vec<(u32, u32)>>> {
    let mut sheets: BTreeMap<u32, Vec<(u32, u32)>> = BTreeMap::new();
    let mut total = 0_usize;
    for target in targets {
        match *target {
            Target::Cell { sheet, row, column } => {
                total = total.saturating_add(1);
                sheets.entry(sheet).or_default().push((row, column));
            },
            Target::Range {
                sheet,
                rect: (first_row, first_column, last_row, last_column),
            } => {
                let rows = (last_row - first_row) as usize + 1;
                let columns = (last_column - first_column) as usize + 1;
                let area = rows.saturating_mul(columns);
                total = total.saturating_add(area);
                if total > limits.max_expanded_targets() {
                    return Err(limit(
                        LimitKind::ExpandedTargets,
                        total,
                        limits.max_expanded_targets(),
                    ));
                }
                let coordinates = sheets.entry(sheet).or_default();
                coordinates.try_reserve(area).map_err(|_| {
                    refusal(
                        Code::InternalError,
                        "could not reserve the ODS range targets",
                    )
                })?;
                for row in first_row..=last_row {
                    for column in first_column..=last_column {
                        coordinates.push((row, column));
                    }
                }
            },
            _ => {
                return Err(refusal(
                    Code::UnsupportedElement,
                    "an ODS cell write target must be cells and ranges",
                ));
            },
        }
        if total > limits.max_expanded_targets() {
            return Err(limit(
                LimitKind::ExpandedTargets,
                total,
                limits.max_expanded_targets(),
            ));
        }
    }
    for coordinates in sheets.values_mut() {
        coordinates.sort_unstable();
        coordinates.dedup();
    }
    Ok(sheets)
}

/// The per-sheet cell replacements `assignments` make on `targets`.
fn cell_changes(
    file: &Ods,
    targets: &[Target],
    assignments: &CellAssignments,
    styles: &[(Option<&str>, Option<String>)],
    limits: &SemanticLimits,
) -> Result<BTreeMap<u32, BTreeMap<(u32, u32), Cell>>> {
    let sheets = file.worksheets()?;
    let mut changes: BTreeMap<u32, BTreeMap<(u32, u32), Cell>> = BTreeMap::new();
    let mut staged = 0_usize;
    let mut expanded = 0_usize;
    for (sheet, coordinates) in cell_coordinates(targets, limits)? {
        let data = sheets.get(sheet as usize).ok_or_else(node::missing_sheet)?;
        let entry = changes.entry(sheet).or_default();
        for &(row, column) in &coordinates {
            staged = staged.saturating_add(assignments.charge());
            if staged > limits.max_staged_bytes() {
                return Err(limit(
                    LimitKind::StagedBytes,
                    staged,
                    limits.max_staged_bytes(),
                ));
            }
            let existing = data.cell(row as usize, column as usize);
            let derived = if styles.is_empty() {
                None
            } else {
                let base = typed::base(file, assignments, existing, sheet, row, column)?;
                styles
                    .binary_search_by_key(&base, |pair| pair.0)
                    .ok()
                    .and_then(|i| styles[i].1.as_ref())
            };
            let number = if assignments.number.is_some()
                && !match typed::requested_text(assignments) {
                    Some(text) => text,
                    None => typed::is_text(file, assignments, existing, sheet, row, column)?,
                } {
                assignments.number.as_ref()
            } else {
                None
            };
            if let Some(cell) = assignments.apply(
                existing,
                &data.name,
                number,
                derived,
                file,
                (sheet, row, column),
            )? {
                entry.insert((row, column), cell);
            }
        }
        // An explicit list is common to all selected cells of this sheet.
        // Unmerge instead addresses the current span of each selected anchor.
        if let Some(value) = assignments.extras.as_ref().and_then(|e| e.merge.as_ref()) {
            let value = value.as_deref().unwrap_or_default().trim();
            let word = merge_word(value);
            let unmerge = word == Some(MergeWord::Unmerge);
            if word.is_some() && !unmerge {
                return Err(refusal(
                    Code::UnsupportedElement,
                    "specify an A1 range to merge from a cell",
                )
                .with_property_wire("merge"));
            }
            let mut stage = |rect: (u32, u32, u32, u32)| -> Result<()> {
                let (r, c, end_row, end_col) = rect;
                let rows = (end_row - r) as usize + 1;
                let cols = (end_col - c) as usize + 1;
                let area = rows.saturating_mul(cols);
                expanded = expanded.saturating_add(area);
                if expanded > limits.max_expanded_targets() {
                    return Err(limit(
                        LimitKind::ExpandedTargets,
                        expanded,
                        limits.max_expanded_targets(),
                    ));
                }
                staged = staged.saturating_add(area.saturating_mul(CELL_CHARGE));
                if staged > limits.max_staged_bytes() {
                    return Err(limit(
                        LimitKind::StagedBytes,
                        staged,
                        limits.max_staged_bytes(),
                    ));
                }
                merge_range(data, rect, MergeEdit::Cell(!unmerge), entry)
            };
            if unmerge {
                for (r, c) in coordinates {
                    if let Some(Cell {
                        merge: Merge::Span { rows, columns },
                        ..
                    }) = data.cell(r as usize, c as usize)
                    {
                        stage((
                            r,
                            c,
                            r + (rows.get() - 1) as u32,
                            c + (columns.get() - 1) as u32,
                        ))?;
                    }
                }
            } else {
                for item in value.split(',') {
                    let rect = feature_write::parse_rect(item).ok_or_else(|| {
                        refusal(
                            Code::InvalidValue,
                            "a cell merge requires an A1 range or unmerge",
                        )
                        .with_property_wire("merge")
                    })?;
                    stage(rect)?;
                }
            }
        }
    }
    if let Some(merge) = assignments.merge {
        for target in targets {
            if let Target::Range { sheet, rect } = *target {
                let data = sheets.get(sheet as usize).ok_or_else(node::missing_sheet)?;
                merge_range(
                    data,
                    rect,
                    MergeEdit::Range(merge),
                    changes.entry(sheet).or_default(),
                )?;
            }
        }
    }
    Ok(changes)
}

pub(super) fn set_cells(
    file: &Ods,
    targets: &[Target],
    props: &Props<'_>,
    limits: &SemanticLimits,
    operation: Operation,
) -> Result<Commit> {
    let ranges = targets
        .iter()
        .any(|target| matches!(target, Target::Range { .. }));
    let on = targets.first().and_then(|target| match *target {
        Target::Cell { sheet, .. } | Target::Range { sheet, .. } => Some(sheet),
        _ => None,
    });
    let assignments = CellAssignments::admit(props, ranges, file, on)?;
    if let Some(style) = assignments.style.as_ref().and_then(Option::as_deref) {
        validate_style(file, style)?;
    }
    let mut staged = None;
    let mut splice = false;
    let mut styles: Vec<(Option<&str>, Option<String>)> = Vec::new();
    if !assignments.format.is_empty() {
        // Resolve each distinct original base once, including inherited row
        // and column styles. None means this base already has the requested values.
        let mut formats = Vec::new();
        let sheets = file.worksheets()?;
        for (sheet, coords) in cell_coordinates(targets, limits)? {
            let data = sheets.get(sheet as usize).ok_or_else(node::missing_sheet)?;
            let rows = file.cache().rows(sheets, sheet as usize)?;
            for (r, c) in coords {
                let cell = rows.cell(data, r as usize, c as usize);
                let base = typed::base(file, &assignments, cell, sheet, r, c)?;
                let Err(slot) = styles.binary_search_by_key(&base, |pair| pair.0) else {
                    continue;
                };
                let current = base.and_then(|name| file.cell_formats(name)?.resolve(name));
                let Some(format) = formatting::Format::prepare(&assignments.format, current)?
                else {
                    styles.insert(slot, (base, None));
                    continue;
                };
                splice = format.extended;
                styles.insert(slot, (base, Some(String::new())));
                formats.push((base, format));
            }
        }
        if !formats.is_empty() {
            let requests: Vec<_> = formats
                .iter()
                .map(|(base, f)| (*base, &f.cell, &f.text, &f.attrs[..], f.number.as_deref()))
                .collect();
            let edit = staged.insert(file.leaf_edit()?);
            let names = edit.ensure_cell_formats(&requests).map_err(|e| {
                let key = assignments.format[0].1;
                let wire = props
                    .iter()
                    .find(|(k, _)| k.as_str().eq_ignore_ascii_case(key))
                    .map_or(key, |(k, _)| k.as_str());
                odf_leaf(e, Code::UnsupportedProperty).with_property_wire(wire)
            })?;
            for ((base, _), name) in formats.iter().zip(names) {
                if let Ok(i) = styles.binary_search_by_key(base, |pair| pair.0) {
                    styles[i].1 = Some(name);
                }
            }
        }
    }
    let mut changes = cell_changes(file, targets, &assignments, &styles, limits)
        .map_err(|error| cell_type::spelled(props, error))?;
    // An explicit merge list may name rectangles away from the added cell.
    // Only publish the add if its own address also acquired content.
    if matches!(operation, Operation::Add)
        && assignments.extras.is_some()
        && let [Target::Cell { sheet, row, column }] = targets
        && !changes
            .get(sheet)
            .and_then(|cells| cells.get(&(*row, *column)))
            .is_some_and(index::is_content)
    {
        return Err(refusal(
            Code::InvalidArgument,
            "add a value, a hyperlink or a merge anchored at the new cell",
        )
        .with_property_wire("ref"));
    }
    if changes.values().all(BTreeMap::is_empty) {
        return no_op(file, limits);
    }
    let mut edit = match staged {
        Some(edit) => edit,
        None => file.leaf_edit()?,
    };
    if splice
        && assignments.extras.is_none()
        && assignments.kind.is_none()
        && assignments.value.is_none()
        && assignments.formula.is_none()
        && !assignments.clear
        && assignments.merge.is_none()
        && let [(_, Some(name))] = styles.as_slice()
        && let [target] = targets
    {
        let (sheet, rect) = match *target {
            Target::Cell { sheet, row, column } => (sheet, (row, column, row, column)),
            Target::Range { sheet, rect } => (sheet, rect),
            _ => return Err(node::missing_sheet()),
        };
        let data = &file.worksheets()?[sheet as usize];
        if data.cell(rect.2 as usize, rect.3 as usize).is_some()
            && edit
                .try_style_cells(&data.name, rect, name)
                .map_err(|e| odf_leaf(e, Code::InvalidValue))?
        {
            return finish(file, edit, 1, limits);
        }
    }
    if assignments.kind == Some(CellType::Date) && typed::requested_text(&assignments).is_none() {
        super::date::format(file, &mut edit, &mut changes)
            .map_err(|e| cell_type::spelled(props, e))?;
    }
    stage_cells(&mut edit, changes)?;
    finish(file, edit, 1, limits)
}

/// A range assignment owns the whole rectangle. A cell assignment may
/// extend into empty positions but must preserve other cells' contents.
pub(super) enum MergeEdit {
    Range(bool),
    Cell(bool),
}

pub(super) fn merge_range(
    sheet: &Sheet,
    rect: (u32, u32, u32, u32),
    edit: MergeEdit,
    cells: &mut BTreeMap<(u32, u32), Cell>,
) -> Result<()> {
    let (first_row, first_column, last_row, last_column) = rect;
    let current = |cells: &BTreeMap<(u32, u32), Cell>, at: (u32, u32)| {
        cells.get(&at).cloned().unwrap_or_else(|| {
            let mut cell = sheet
                .cell(at.0 as usize, at.1 as usize)
                .cloned()
                .unwrap_or_else(Cell::empty);
            cell.repeat = NonZeroUsize::MIN;
            cell
        })
    };
    let merge = match edit {
        MergeEdit::Range(flag) | MergeEdit::Cell(flag) => flag,
    };
    let anchor = current(cells, (first_row, first_column));
    let spans = matches!(anchor.merge, Merge::Span { rows, columns }
            if rows.get() as u64 == u64::from(last_row - first_row) + 1
                && columns.get() as u64 == u64::from(last_column - first_column) + 1);
    if (!merge && !spans) || (matches!(edit, MergeEdit::Cell(true)) && spans) {
        return Ok(());
    }
    if merge && (first_row, first_column) == (last_row, last_column) {
        return Err(refusal(
            Code::InvalidArgument,
            "a merged ODS range spans at least two cells",
        )
        .with_property_wire("merge"));
    }
    for row in first_row..=last_row {
        for column in first_column..=last_column {
            let mut cell = current(cells, (row, column));
            let first = (row, column) == (first_row, first_column);
            let conflict = match edit {
                MergeEdit::Cell(true) => {
                    cell.merge != Merge::None
                        || (!first
                            && (index::is_content(&cell)
                                || cell.range_source.is_some()
                                || cells.contains_key(&(row, column))))
                },
                MergeEdit::Cell(false) => !first && cell.merge != Merge::Covered,
                MergeEdit::Range(_) => false,
            };
            if conflict {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "the ODS merge overlaps another span or would cover occupied cells",
                )
                .with_property_wire("merge"));
            }
            if first {
                if merge {
                    cell.set_span(
                        (last_row - first_row) as usize + 1,
                        (last_column - first_column) as usize + 1,
                    )
                    .map_err(|error| leaf(error, Code::InvalidValue).with_property_wire("merge"))?;
                } else {
                    cell.merge = Merge::None;
                }
            } else {
                // A covered cell carries no content (ODF 1.3 §9.1.5); merging
                // keeps the anchor's value, as spreadsheet applications do.
                if merge {
                    clear_content(&mut cell);
                }
                cell.set_covered(merge);
            }
            cells.insert((row, column), cell);
        }
    }
    Ok(())
}

/// Refuse a style name the package does not define.
fn validate_style(file: &Ods, name: &str) -> Result<()> {
    file.materialized()?
        .validate_cell_style(name)
        .map_err(|error| odf_leaf(error, Code::InvalidValue).with_property_wire("style"))
}
