//! Range-scoped classic formulas. Only the anchor stores the expression.

use super::{
    CellOperation, CellTarget, Commit, FileFormat, Nav, PreparedCells, Props, Rect, SemanticLimits,
    TargetArg, Xlsx, edit_with_snapshot_limit, invalid_property, native_error, range_cells, xlsx,
};
use crate::{Code, Error, IntoTarget, Result};

pub(in crate::format::xlsx) fn key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("arrayformula"))
        .map(|(k, _)| k.as_str())
}

pub(in crate::format::xlsx) fn split<'a>(
    props: &'a Props<'_>,
) -> Result<(Option<Rect>, Props<'a>)> {
    let mut area = None;
    let mut rest = Props::new();
    for (k, value) in props.iter() {
        if k.eq_ignore_ascii_case("ref") || k.eq_ignore_ascii_case("address") {
            if area.is_some() {
                return Err(super::duplicate_property(k.as_str()));
            }
            area = Some(
                value
                    .as_text()
                    .and_then(|v| Rect::from_a1(v.trim()).ok())
                    .ok_or_else(|| invalid_property(k.as_str(), "expected an A1 cell or range"))?,
            );
        } else {
            rest.push(k.reborrow(), value.reborrow());
        }
    }
    Ok((area, rest))
}

pub(in crate::format::xlsx) fn fits_dump(area: Rect, text: &str) -> bool {
    super::check_range_area(
        range_cells(area),
        super::WRITE_ENTRY_OVERHEAD.saturating_add(text.len()),
        &SemanticLimits::default(),
    )
    .is_ok()
}

pub(in crate::format::xlsx) fn path(sheet: usize, area: Rect) -> String {
    format!("/sheet[{}]/{area}", sheet + 1)
}

fn unsupported(key: &str, message: impl Into<String>) -> Error {
    Error::new(Code::UnsupportedProperty, message.into())
        .with_property_wire(key)
        .with_format(FileFormat::Xlsx)
}

pub(super) fn set(
    file: &Xlsx,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    key: &str,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let source = file.editor_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?;
    let (reference, props) = split(props)?;
    let path_arg = target
        .path()
        .ok_or_else(|| unsupported(key, "an array needs one cell or range path"))?;
    let node = crate::path::resolve::get(&Nav::new(file), path_arg)?;
    let (sheet, selected) = node
        .write_range_target()
        .or_else(|| {
            node.write_cell_target()
                .map(|(s, at)| (s, Rect::single(at)))
        })
        .ok_or_else(|| unsupported(key, "an array needs one cell or range path"))?;
    let area = reference.unwrap_or(selected);
    if selected != area && selected != Rect::single(area.start()) {
        return Err(invalid_property(
            "ref",
            "the array reference disagrees with the target",
        ));
    }
    let route = path(sheet, area);
    let mut cells = PreparedCells::new(
        file,
        &route.as_str().into_target()?,
        &props,
        limits,
        Some(&source),
    )?;
    existing(&source, &cells.targets).map_err(|e| e.with_property_wire(key))?;
    let formula = match cells.operation.payload.take() {
        Some(CellOperation::Set(xlsx::Content::Formula(f))) => Some(f),
        Some(CellOperation::Clear) => None,
        _ => return Err(invalid_property(key, "an array requires a formula or null")),
    };
    let mut edit = edit_with_snapshot_limit(&source, limits.max_snapshot_bytes())?;
    let expression = formula.as_ref().map(xlsx::Formula::text);
    let mut worksheet = edit
        .sheet(sheet)?
        .ok_or_else(|| unsupported(key, "missing worksheet"))?;
    #[cfg(feature = "eval")]
    let results = results(file, sheet, area, expression, limits);
    #[cfg(not(feature = "eval"))]
    let results = [];
    worksheet
        .edit_array(area, expression, &results, false)
        .map_err(|e| array_error(e, area, key))?;
    cells.apply(&mut edit)?;
    let native = edit.commit().map_err(|e| array_error(e, area, key))?;
    Commit::from_native_with_limit(file, source, native, limits.max_snapshot_bytes())
}

fn array_error(error: xlsx::Error, area: Rect, key: &str) -> Error {
    let error = native_error(error);
    match error.code() {
        Code::UnsupportedCapability | Code::UnsupportedProperty | Code::DocumentProtected => {
            unsupported(key, format!("cannot edit array {area}: {error}"))
        },
        _ => error,
    }
}

pub(in crate::format::xlsx) fn existing(
    source: &xlsx::Package,
    cells: &[CellTarget],
) -> Result<Option<Rect>> {
    // Admission deduplicates targets. Check the original rectangle before
    // an equal value or an empty follower can disappear from the edit.
    for run in cells.chunk_by(|a, b| a.sheet == b.sheet) {
        let Some(sheet) = source.workbook_ref().sheet(run[0].sheet)? else {
            continue;
        };
        for cell in run {
            let Some(area) = sheet.array_at(cell.address)? else {
                continue;
            };
            if run.len() == cells.len()
                && range_cells(area) == run.len()
                && run.iter().all(|c| area.contains(c.address))
            {
                return Ok(Some(area));
            }
            return Err(Error::new(
                Code::UnsupportedProperty,
                format!("edit the entire array {area}"),
            )
            .with_format(FileFormat::Xlsx));
        }
    }
    Ok(None)
}

#[cfg(feature = "eval")]
fn results(
    file: &Xlsx,
    sheet: usize,
    area: Rect,
    text: Option<&str>,
    limits: &SemanticLimits,
) -> Vec<xlsx::Value> {
    text.and_then(|f| {
        crate::calc::array::results(
            &crate::File::Xlsx(file.clone()),
            sheet,
            area,
            f,
            limits.max_staged_bytes(),
        )
    })
    .unwrap_or_default()
}
