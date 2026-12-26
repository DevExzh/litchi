//! Detach a report and release only those cache parts with no remaining owner.
use super::{Commit, EditOptions, Error, Package, Result, Staged, Workbook, parts, unsupported};
use crate::{
    part_edit::{is_referenced, splice},
    raw::{Records, kind},
    workbook::pivots,
};
use litchi_opc::{PackURI, constants::relationship_type as rt};
use litchi_sheet::Rect;

impl Package {
    /// Remove the report at the zero-based worksheet and pivot positions.
    ///
    /// # Errors
    ///
    /// Refuses protected sheets and dependent or ambiguous reports.
    pub fn remove_pivot(&self, sheet: usize, index: usize, options: EditOptions) -> Result<Commit> {
        let mut stage = Staged::of_package(self)?;
        let book = stage.workbook()?;
        let owner = stage.worksheet(sheet)?;
        let part = stage.opc().get_part(&owner)?;
        let uri = pivots::tables(part.rels())?
            .into_iter()
            .nth(index)
            .ok_or(Error::InvalidFormat("missing pivot table"))?;
        let link = part
            .rels()
            .iter()
            .find(|r| {
                !r.is_external()
                    && matches!(r.reltype(), rt::PIVOT_TABLE | rt::STRICT_PIVOT_TABLE)
                    && r.target_partname().is_ok_and(|t| t.is_equivalent_to(&uri))
            })
            .ok_or(Error::InvalidFormat("missing pivot relationship"))?;
        let rid = link.r_id().to_owned();
        let view = stage.opc().get_part(&uri)?;
        let cache = pivots::cache(view.rels())
            .ok_or_else(|| unsupported("expected one worksheet pivot cache"))?;
        if view.content_type() != parts::TABLE || stage.opc().inbound(&uri).try_count()? != 1 {
            return Err(unsupported("a shared pivot view cannot be removed"));
        }
        let report = book
            .pivot_reports(sheet)?
            .into_iter()
            .nth(index)
            .ok_or(Error::InvalidFormat("missing pivot report"))?;
        let table = report.table;
        if report.settings.layout.is_none() {
            return Err(unsupported("incomplete pivot report"));
        }
        let keep_cache = dependencies(&stage, &book, &table.name, table.cache_id)?;
        let mut areas = vec![Rect::from_a1(&table.location_ref)?];
        let filters = table.filter_fields.len() as u32;
        if filters != 0 {
            let mut location = None;
            for record in Records::new(view.blob(), stage.raw_limits()) {
                let record = record?;
                if record.kind() == kind::BEGIN_SX_LOCATION {
                    location = Some(record.payload());
                }
            }
            if !location.is_some_and(|data| {
                data.get(28..32) == Some(&filters.to_le_bytes())
                    && data.get(32..36) == Some(&1u32.to_le_bytes())
            }) {
                return Err(unsupported("unexpected pivot filter placement"));
            }
            let top = areas[0].start().row().get();
            let left = areas[0].start().column().get();
            let row = top
                .checked_sub(filters + 1)
                .ok_or_else(|| unsupported("unexpected pivot filter placement"))?;
            areas.push(Rect::at(row, left, top - 1, left + 2)?);
        }
        let target = book
            .grid(sheet)?
            .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
        if target
            .worksheet()
            .sheet_protection()
            .is_some_and(|p| p.locked)
        {
            return Err(unsupported(
                "a pivot on a protected worksheet cannot be written",
            ));
        }
        let ordinal = book
            .worksheet_for_catalog_position(sheet)
            .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
        let before = book.cell_values(ordinal)?;
        let mut draft = before.draft();
        for cell in before.cells() {
            let r = cell.reference();
            let at = litchi_sheet::Cell::at(r.row(), r.column())?;
            if areas.iter().any(|area| area.contains(at)) {
                draft.scalar_assignment_guard(r)?;
                draft.remove(r)?;
            }
        }
        let (_, patch) = draft.finish()?;
        stage.replace_worksheet(&owner, patch.after().to_vec())?;
        stage
            .opc_mut()?
            .get_part_mut(&owner)?
            .rels_mut()
            .remove(&rid);
        stage.touch(&owner);
        stage.remove_part(&uri)?;
        if !keep_cache
            && !book.pivot_views().iter().any(|v| {
                v.cache_id() == table.cache_id
                    && (v.sheet_index() != sheet || v.name() != table.name)
            })
        {
            drop_cache(&mut stage, &cache, table.cache_id)?;
        }
        Ok(Commit::new(stage.commit_with_snapshot_limit(
            options.max_snapshot_bytes_value(),
        )?))
    }
}

fn drop_cache(stage: &mut Staged, cache: &PackURI, id: u32) -> Result<()> {
    let limits = stage.raw_limits();
    let book = stage.opc().main_document_part()?;
    let owner = book.partname().clone();
    let data = book.blob();
    let bindings = Workbook::parse_pivot_cache_ids(data, limits)?;
    let Some((_, rid)) = bindings.iter().find(|(num, _)| *num == id) else {
        return Ok(());
    };
    let Some(link) = book.rels().get(rid) else {
        return Ok(());
    };
    if link.is_external()
        || !link.target_partname()?.is_equivalent_to(cache)
        || stage.opc().inbound(cache).try_count()? != 1
    {
        return Ok(());
    }
    let part = stage.opc().get_part(cache)?;
    if part.content_type() != pivots::CACHE_TYPE {
        return Ok(());
    }
    let mut rows = Vec::new();
    for r in part
        .rels()
        .iter()
        .filter(|r| !r.is_external() && r.reltype() == rt::PIVOT_CACHE_RECORDS)
    {
        rows.push(r.target_partname()?);
    }
    let mut records = Records::new(data, limits);
    let mut collection = None;
    let mut start = None;
    let mut span = None;
    while let Some(record) = records.next() {
        let r = record?;
        match r.kind() {
            kind::BEGIN_PIVOT_CACHE_IDS => collection = Some((r.offset(), records.offset())),
            kind::BEGIN_PIVOT_CACHE_ID if r.payload().starts_with(&id.to_le_bytes()) => {
                start = Some(r.offset())
            },
            kind::END_PIVOT_CACHE_ID => {
                if let Some(first) = start.take() {
                    span = Some(first..records.offset());
                }
            },
            kind::END_PIVOT_CACHE_IDS => {
                if let (Some((first, inner)), Some(range)) = (collection, span.as_mut())
                    && bindings.len() == 1
                    && range.start == inner
                    && range.end == r.offset()
                {
                    *range = first..records.offset();
                }
            },
            _ => {},
        }
    }
    let span = span.ok_or(Error::InvalidFormat("missing pivot cache id"))?;
    stage.replace_blob(&owner, splice(data, span, &[]))?;
    stage
        .opc_mut()?
        .get_part_mut(&owner)?
        .rels_mut()
        .remove(rid);
    stage.remove_part(cache)?;
    for row in rows {
        if !is_referenced(stage.opc(), &row)
            && stage.opc().get_part(&row)?.content_type() == parts::ROWS
        {
            stage.remove_part(&row)?;
        }
    }
    Ok(())
}

// A slicer, timeline or pivot chart can bind by name without a relationship
// to the view. An unattached control can still own the cache by number.
fn dependencies(stage: &Staged, book: &Workbook, name: &str, id: u32) -> Result<bool> {
    let mut keep = false;
    let wanted = super::excel_key(name);
    let limits = stage.raw_limits();
    for part in stage.opc().iter_parts() {
        let ty = part.content_type();
        if ty == crate::slicer::package::CACHE_CONTENT_TYPE {
            for record in Records::new(stage.blob(part.partname())?, limits) {
                let r = record?;
                if r.kind() == kind::SLICER_CACHE_PIVOT_TABLES
                    && crate::slicer::pivot_tables(r.payload(), limits)?
                        .iter()
                        .any(|p| super::excel_key(&p.name) == wanted)
                {
                    return Err(unsupported("a slicer filters this pivot table"));
                }
                if r.kind() == kind::BEGIN_SLICER_CACHE_NATIVE {
                    keep |= r.payload().get(4..8) == Some(&id.to_le_bytes());
                }
            }
        } else if ty.ends_with("chart+xml")
            || ty.eq_ignore_ascii_case("application/vnd.ms-excel.timelineCache+xml")
        {
            let xml = stage.blob(part.partname())?;
            if ty.ends_with("chart+xml") && memchr::memmem::find(xml, b"pivotSource").is_none() {
                continue;
            }
            let text = std::str::from_utf8(xml)
                .ok()
                .and_then(|s| quick_xml::escape::unescape(s).ok());
            if text
                .as_deref()
                .is_none_or(|s| super::excel_key(s).contains(&*wanted))
            {
                return Err(unsupported("a timeline or chart may depend on this report"));
            }
            keep |= ty.ends_with("Cache+xml")
                && memchr::memmem::find(xml, id.to_string().as_bytes()).is_some();
        }
    }
    // GETPIVOTDATA has a reference argument which may itself be a formula.
    // Avoid materializing worksheets that cannot contain its PtgFuncVar.
    let used = || unsupported("a GETPIVOTDATA formula may read this pivot table");
    for sheet in book.sheets() {
        let Some(n) = sheet.worksheet_position() else {
            continue;
        };
        let data = stage.blob(&book.worksheet_uri(n.get())?)?;
        if memchr::memmem::find(data, &358u16.to_le_bytes()).is_none() {
            continue;
        }
        if let Some(grid) = book.grid(sheet.position().get())?
            && grid.worksheet().ordered_cells().any(|cell| {
                [cell.formula_bytes(), cell.formula_definition_bytes()]
                    .into_iter()
                    .flatten()
                    .any(|p| {
                        p.windows(4).any(|w| {
                            matches!(w[0], 0x22 | 0x42 | 0x62) && w[2..] == 358u16.to_le_bytes()
                        })
                    })
            })
        {
            return Err(used());
        }
    }
    if book.defined_name_entries()?.iter().any(|n| {
        n.formula
            .as_deref()
            .is_some_and(|f| f.contains("GETPIVOTDATA("))
    }) {
        return Err(used());
    }
    Ok(keep)
}
