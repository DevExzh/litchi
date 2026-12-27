//! Detach a report and release only those cache parts with no remaining owner.
use super::{Commit, EditOptions, Error, Package, Result, Staged, Workbook, parts, unsupported};
use crate::{
    part_edit::{is_referenced, splice},
    raw::{Records, kind},
    workbook::pivots,
};
use litchi_opc::{PackURI, constants::relationship_type as rt};
use litchi_sheet::{Rect, pivot::Report};

pub(super) struct Existing {
    pub(super) owner: PackURI,
    pub(super) uri: PackURI,
    pub(super) cache: PackURI,
    pub(super) report: Report,
    rid: String,
}

impl Existing {
    pub(super) fn load(
        stage: &Staged,
        book: &Workbook,
        sheet: usize,
        index: usize,
    ) -> Result<Self> {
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
            return Err(unsupported("another part also references this pivot table"));
        }
        let report = book
            .iter_pivot_reports(sheet, Default::default())?
            .nth(index)
            .transpose()?
            .ok_or(Error::InvalidFormat("missing pivot report"))?;

        Ok(Self {
            owner,
            uri,
            cache,
            report,
            rid,
        })
    }

    pub(super) fn dependencies(
        &self,
        stage: &Staged,
        book: &Workbook,
    ) -> Result<Option<&'static str>> {
        let t = &self.report.table;
        dependencies(stage, book, &t.name, t.cache_id)
    }

    pub(super) fn areas(&self, book: &Workbook, sheet: usize) -> Result<Vec<Rect>> {
        let table = &self.report.table;
        if self.report.settings.layout.is_none() {
            return Err(unsupported("incomplete pivot report"));
        }

        let mut areas = vec![Rect::from_a1(&table.location_ref)?];
        let filters = table.filter_fields.len() as u32;
        let pages = book
            .pivot_views()
            .iter()
            .find(|v| {
                v.sheet_index() == sheet && v.cache_id() == table.cache_id && v.name() == table.name
            })
            .map(|v| v.pages);
        if pages != Some((filters, u32::from(filters != 0))) {
            return Err(unsupported("unexpected pivot filter placement"));
        }
        if filters != 0 {
            let top = areas[0].start().row().get();
            let left = areas[0].start().column().get();
            let row = top
                .checked_sub(filters + 1)
                .ok_or_else(|| unsupported("unexpected pivot filter placement"))?;
            areas.push(Rect::at(row, left, top - 1, left + 2)?);
        }
        let (target, ordinal) = super::target(book, sheet)?;
        if target
            .worksheet()
            .conditional_formattings()
            .iter()
            .any(|f| f.pivot_only)
        {
            return Err(unsupported(
                "remove pivot conditional formatting on this worksheet first",
            ));
        }
        let source = if table
            .source_sheet
            .as_deref()
            .is_some_and(|name| super::excel_key(name) == super::excel_key(target.name()))
        {
            table.source_ref.as_deref().map(Rect::from_a1).transpose()?
        } else {
            None
        };
        super::ensure_apart(
            &areas,
            source,
            book,
            ordinal,
            sheet,
            target.worksheet(),
            Some((table, &areas)),
        )?;

        Ok(areas)
    }

    fn shared(&self, book: &Workbook) -> bool {
        book.pivot_views()
            .iter()
            .filter(|v| v.cache_id() == self.report.table.cache_id)
            .nth(1)
            .is_some()
    }

    pub(super) fn release_cache(&self, stage: &mut Staged, book: &Workbook) -> Result<()> {
        if self.shared(book) || stage.opc().inbound(&self.cache).try_count()? != 1 {
            return Ok(());
        }
        drop_cache(stage, &self.cache, self.report.table.cache_id)
    }
}

impl Package {
    /// Remove the report at the zero-based worksheet and pivot positions.
    ///
    /// # Errors
    ///
    /// Refuses protected sheets and dependent or ambiguous reports.
    pub fn remove_pivot(&self, sheet: usize, index: usize, options: EditOptions) -> Result<Commit> {
        let mut stage = Staged::of_package(self)?;
        let book = stage.workbook()?;
        let old = Existing::load(&stage, &book, sheet, index)?;
        if let Some(reason) = old.dependencies(&stage, &book)?
            && !old.shared(&book)
        {
            return Err(unsupported(reason));
        }
        if stage.opc().get_part(&old.uri)?.rels().len() != 1 {
            return Err(unsupported("this pivot has additional relationships"));
        }
        let areas = old.areas(&book, sheet)?;
        let ordinal = book
            .worksheet_for_catalog_position(sheet)
            .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
        let data = super::cells(&book, ordinal, &[], &areas, Vec::new())?;
        stage.replace_worksheet(&old.owner, data)?;
        stage
            .opc_mut()?
            .get_part_mut(&old.owner)?
            .rels_mut()
            .remove(&old.rid);
        stage.touch(&old.owner);
        stage.remove_part(&old.uri)?;
        old.release_cache(&mut stage, &book)?;
        Ok(Commit::new(stage.commit_with_snapshot_limit(
            options.max_snapshot_bytes_value(),
        )?))
    }
}

#[inline(never)]
fn drop_cache(stage: &mut Staged, cache: &PackURI, id: u32) -> Result<()> {
    let limits = stage.raw_limits();
    let book = stage.opc().main_document_part()?;
    let owner = book.partname().clone();
    let data = book.blob();
    let bindings = Workbook::parse_pivot_cache_ids(data, limits)?;
    let Some((_, rid)) = bindings.iter().find(|(num, _)| *num == id) else {
        return Ok(());
    };
    if bindings
        .iter()
        .any(|(num, other)| *num != id && other == rid)
    {
        return Ok(());
    }
    let Some(link) = book.rels().get(rid) else {
        return Ok(());
    };
    if link.is_external() || !link.target_partname()?.is_equivalent_to(cache) {
        return Ok(());
    }
    let part = stage.opc().get_part(cache)?;
    if part.content_type() != pivots::CACHE_TYPE {
        return Ok(());
    }
    let mut rows = Vec::new();
    for r in part.rels().iter() {
        if r.is_external()
            || !matches!(
                r.reltype(),
                rt::PIVOT_CACHE_RECORDS | rt::STRICT_PIVOT_CACHE_RECORDS
            )
        {
            return Err(unsupported("this pivot cache has additional relationships"));
        }
        let row = r.target_partname()?;
        let part = stage.opc().get_part(&row)?;
        if part.content_type() != parts::ROWS || !part.rels().is_empty() {
            return Err(unsupported(
                "pivot cache records have unrecognized content or attachments",
            ));
        }
        rows.push(row);
    }
    let mut records = Records::new(data, limits);
    let mut collection = None;
    let mut start = None;
    let mut span = None;
    while let Some(record) = records.step() {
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
        if !is_referenced(stage.opc(), &row) {
            stage.remove_part(&row)?;
        }
    }
    Ok(())
}

// A slicer, timeline or pivot chart can bind by name without a relationship
// to the view. An unattached control can still own the cache by number.
#[inline(never)]
fn dependencies(
    stage: &Staged,
    book: &Workbook,
    name: &str,
    id: u32,
) -> Result<Option<&'static str>> {
    let mut control = None;
    let wanted = super::excel_key(name);
    let limits = stage.raw_limits();
    for part in stage.opc().iter_parts() {
        let ty = part.content_type();
        if ty == crate::slicer::package::CACHE_CONTENT_TYPE {
            let mut records = Records::new(stage.blob(part.partname())?, limits);
            while let Some(record) = records.step() {
                let r = record?;
                if r.kind() == kind::SLICER_CACHE_PIVOT_TABLES
                    && crate::slicer::pivot_tables(r.payload(), limits)?
                        .iter()
                        .any(|p| super::excel_key(&p.name) == wanted)
                {
                    return Err(unsupported("a slicer filters this pivot table"));
                }
                if r.kind() == kind::BEGIN_SLICER_CACHE_NATIVE
                    && r.payload().get(4..8) == Some(&id.to_le_bytes())
                {
                    control = Some("a slicer uses this pivot cache");
                }
            }
        } else if ty.eq_ignore_ascii_case("application/vnd.ms-excel.timelineCache+xml") {
            // Only the report names and cache binding are needed. A timeline
            // with extra filter settings is still a dependency.
            use litchi_ooxml_common::xml::unqualified_attribute_value;
            use quick_xml::events::Event;
            let mut xml = quick_xml::Reader::from_reader(stage.blob(part.partname())?);
            let unknown = || unsupported("cannot determine which reports the timeline filters");
            loop {
                match xml.read_event().map_err(|_xml| unknown())? {
                    Event::Start(e) | Event::Empty(e) => {
                        let attr = |key| {
                            unqualified_attribute_value(&e, key, e.decoder())
                                .ok()
                                .flatten()
                                .ok_or_else(unknown)
                        };
                        match e.local_name().as_ref() {
                            b"pivotTable" if super::excel_key(&attr(b"name")?) == wanted => {
                                return Err(unsupported("a timeline filters this pivot table"));
                            },
                            b"state" if attr(b"pivotCacheId")?.parse::<u32>().ok() == Some(id) => {
                                control = Some("a timeline uses this pivot cache");
                            },
                            _ => {},
                        }
                    },
                    Event::Eof => break,
                    Event::End(_)
                    | Event::Text(_)
                    | Event::CData(_)
                    | Event::Comment(_)
                    | Event::Decl(_)
                    | Event::PI(_)
                    | Event::DocType(_)
                    | Event::GeneralRef(_) => {},
                }
            }
        } else if ty.ends_with("chart+xml") {
            let xml = stage.blob(part.partname())?;
            if memchr::memmem::find(xml, b"pivotSource").is_none() {
                continue;
            }
            let text = std::str::from_utf8(xml)
                .ok()
                .and_then(|s| quick_xml::escape::unescape(s).ok());
            if text
                .as_deref()
                .is_none_or(|s| super::excel_key(s).contains(&*wanted))
            {
                return Err(unsupported("a pivot chart may depend on this report"));
            }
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
    Ok(control)
}
