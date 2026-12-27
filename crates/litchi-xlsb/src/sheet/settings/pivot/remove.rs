//! Detach a report and release only those cache parts with no remaining owner.
mod uses;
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
        if view.content_type() != parts::TABLE
            || stage
                .opc()
                .inbound(&uri)
                .excluding(litchi_opc::Exclude::Relationship(&owner, &rid))
                .try_any()?
        {
            return Err(unsupported("another part also references this pivot table"));
        }
        let definition = stage.opc().get_part(&cache)?;
        if definition.content_type() != pivots::CACHE_TYPE {
            return Err(unsupported("unexpected pivot cache type"));
        }
        let tab = book
            .sheets()
            .nth(sheet)
            .ok_or(Error::WorksheetNotFound(Some(sheet)))?;
        let report = pivots::read(
            view.blob(),
            Some(definition.blob()),
            tab.name(),
            stage.raw_limits(),
            &Default::default(),
        )?;

        Ok(Self {
            owner,
            uri,
            cache,
            report,
            rid,
        })
    }

    pub(super) fn controls(&self, stage: &Staged, book: &Workbook) -> Result<Option<&'static str>> {
        let t = &self.report.table;
        let id = control_number(stage, &self.cache)?.unwrap_or(t.cache_id);
        controls(stage, book, &t.sheet_name, &t.name, id)
    }

    pub(super) fn areas(&self, book: &Workbook, sheet: usize) -> Result<Vec<Rect>> {
        let table = &self.report.table;
        if self.report.settings.layout.is_none() {
            return Err(unsupported(
                "cannot locate the pivot filter cells without the field records and cache headings",
            ));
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

        uses::formulas(book, &table.sheet_name, &areas)?;
        Ok(areas)
    }

    fn shared(&self, book: &Workbook) -> bool {
        book.pivot_views()
            .iter()
            .filter(|v| v.cache_id() == self.report.table.cache_id)
            .nth(1)
            .is_some()
    }

    #[inline(never)]
    pub(super) fn release_cache(&self, stage: &mut Staged, book: &Workbook) -> Result<()> {
        if self.shared(book) {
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
        if let Some(reason) = old.controls(&stage, &book)?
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
        super::cells(
            &mut stage,
            &old.owner,
            &book,
            ordinal,
            &[],
            &areas,
            Vec::new(),
        )?;
        stage
            .opc_mut()?
            .get_part_mut(&old.owner)?
            .rels_mut()
            .remove(&old.rid);
        stage.touch(&old.owner);
        stage.remove_part(&old.uri)?;
        old.release_cache(&mut stage, &book)?;
        recalculate(stage, &book, options)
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
    if stage
        .opc()
        .inbound(cache)
        .excluding(litchi_opc::Exclude::Relationship(&owner, rid))
        .try_any()?
    {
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

/// The number by which slicers and timelines name a cache, if it is not that
/// of the workbook.
#[inline(never)]
fn control_number(stage: &Staged, cache: &PackURI) -> Result<Option<u32>> {
    let mut records = Records::new(stage.blob(cache)?, stage.raw_limits());
    while let Some(record) = records.step() {
        let r = record?;
        if r.kind() == kind::BEGIN_PCD14 {
            let id = litchi_core::binary::read_u32_le_at(r.payload(), 5)?;
            return Ok((id != 0).then_some(id));
        }
    }
    Ok(None)
}

// A slicer, timeline or pivot chart can bind by name without a relationship
// to the view. An unattached control can still own the cache by number.
#[inline(never)]
fn controls(
    stage: &Staged,
    book: &Workbook,
    sheet: &str,
    name: &str,
    id: u32,
) -> Result<Option<&'static str>> {
    let mut control = None;
    let wanted = super::excel_key(name);
    let tab = uses::tab(stage, book, sheet)?;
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
                        .any(|p| p.sheet_id == tab && super::excel_key(&p.name) == wanted)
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
                            b"pivotTable"
                                if super::excel_key(&attr(b"name")?) == wanted
                                    && attr(b"tabId")?.parse::<u32>().ok() == Some(tab) =>
                            {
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
            if memchr::memmem::find(xml, b"pivotSource").is_some()
                && uses::chart(xml, sheet, name).unwrap_or(true)
            {
                return Err(Error::PivotContent(
                    "name",
                    format!("pivot chart {} may use this report", part.partname()),
                ));
            }
        }
    }
    Ok(control)
}

// Formula results elsewhere in the workbook may refer to the old report.
#[inline(never)]
pub(super) fn recalculate(staged: Staged, book: &Workbook, options: EditOptions) -> Result<Commit> {
    let calc = book
        .calc()
        .clone()
        .with_opt(crate::calc::Opts::FULL_ON_LOAD, true)?;
    let mut edit = super::super::Edit::over(staged, options);
    edit.set_workbook_settings(None, Some(&calc))?;
    edit.commit()
}
