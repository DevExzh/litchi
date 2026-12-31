//! Recalculate a worksheet report only when its stored form can be reproduced.
mod stored;
use super::{
    Commit, Create, EditOptions, Grid, Package, Result, Staged, cells, ensure_apart, parts,
    remove::Existing, settings, source, target, unsupported, view,
};

use litchi_ooxml_common::excel_key;
use litchi_opc::constants::relationship_type as rt;
use litchi_sheet::pivot::Settings;

impl Package {
    /// Change a worksheet report at the zero-based sheet and pivot indexes.
    /// Supply complete field lists. An absent position, empty source and
    /// unspecified presentation settings keep their existing values.
    ///
    /// # Errors
    ///
    /// Refuses dependent reports, occupied cells and rebuilds that would
    /// discard unsupported field, view or cache content.
    pub fn change_pivot(
        &self,
        sheet: usize,
        index: usize,
        mut request: Create,
        options: EditOptions,
    ) -> Result<Commit> {
        self.edit_pivot(sheet, index, &mut request, true, options)
    }

    /// Update the presentation of a report without replacing its field lists.
    ///
    /// # Errors
    ///
    /// Refuses dependent renames and changes requiring an unavailable refresh.
    pub fn set_pivot_settings(
        &self,
        sheet: usize,
        index: usize,
        settings: Settings,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut request = Create::default();
        request.settings = settings;
        self.edit_pivot(sheet, index, &mut request, false, options)
    }

    #[inline(never)]
    fn edit_pivot(
        &self,
        sheet: usize,
        index: usize,
        request: &mut Create,
        fields: bool,
        options: EditOptions,
    ) -> Result<Commit> {
        super::encodable(request, false)?;
        let mut stage = Staged::of_package(self)?;
        let book = stage.workbook()?;
        let mut old = Existing::load(&stage, &book, sheet, index)?;
        let rebuild = fields && old.changed(request);
        if !rebuild {
            settings::omit_equal(&mut request.settings, &old.report);
        }
        settings::validate(&book, &old, &request.settings)?;
        if old.report.settings.layout.is_none()
            && (fields || !settings::style_only(&request.settings))
        {
            return Err(unsupported(
                "pivot field records or cache headings are missing, invalid or too large to read",
            ));
        }
        if rebuild {
            let (grid, ordinal) = target(&book, sheet)?;
            let control = old.controls(&stage, &book)?;
            let areas = old.areas(&book, sheet)?;
            let anchor = areas
                .last()
                .ok_or_else(|| unsupported("missing pivot location"))?
                .start();
            let table = &old.report.table;
            let limits = stage.raw_limits();
            let mut change = std::mem::replace(&mut request.settings, old.report.settings.clone());
            let (kept, mut frame) = stored::read(&stage, &book, &grid, &old, request, &change)?;
            let mut source = source::read(&book, sheet, request)?;
            let versions = book.pivot_cache_definition(table.cache_id).map(|cache| {
                [
                    cache.version_created,
                    cache.version_last_refresh,
                    cache.version_refreshable_min,
                ]
            });
            source.set_refresh(
                old.report.refresh_on_load.unwrap_or(false),
                versions.unwrap_or(super::NEW),
            );
            if old.changed_axes(request) && change.default_subtotal.is_none() {
                change.default_subtotal = change.subtotals.take();
            }
            let s = &mut request.settings;
            // Blank rows and repetitions are applied by the binary
            // presentation patch, including an explicit clear.
            s.blank_rows = None;
            s.repeat_labels = None;
            if let Some(layout) = change.layout {
                s.layout = Some(layout);
                frame.set_layout(layout);
            }
            s.subtotals = change.subtotals;
            s.default_subtotal = change.default_subtotal;
            s.row_grand_totals = change.row_grand_totals.or(s.row_grand_totals);
            s.col_grand_totals = change.col_grand_totals.or(s.col_grand_totals);
            if change.grand_total_caption.is_some() {
                s.grand_total_caption = change.grand_total_caption.take();
                frame.shown_total = false;
            }
            let new = Grid::build(&source, request, &kept, request.position.unwrap_or(anchor))?;
            let source_area = (source.sheet == sheet).then_some(source.area);
            ensure_apart(
                &new.areas,
                source_area,
                &book,
                ordinal,
                sheet,
                grid.worksheet(),
                Some((table, &areas)),
            )?;
            if let Some(src) = source_area {
                for area in &areas {
                    let [a, b, c, d] = super::bounds(*area);
                    let [e, f, g, h] = super::bounds(src);
                    if a <= f && e <= b && c <= h && g <= d {
                        return Err(settings::refused(
                            "source",
                            "a pivot cannot read its own result",
                        ));
                    }
                }
            }
            let readers = cells(
                &mut stage, &old.owner, &book, ordinal, &new.areas, &areas, new.cells,
            )?;
            let (id, cache) = parts::cache(&mut stage, &source)?;
            if cache != old.cache {
                if let Some(reason) = control {
                    return Err(unsupported(reason));
                }
                let rels = stage.opc_mut()?.get_part_mut(&old.uri)?.rels_mut();
                let rid = rels
                    .iter()
                    .find(|r| {
                        matches!(
                            r.reltype(),
                            rt::PIVOT_CACHE_DEFINITION | rt::STRICT_PIVOT_CACHE_DEFINITION
                        )
                    })
                    .ok_or_else(|| unsupported("missing pivot cache"))?
                    .r_id()
                    .to_owned();
                rels.retarget(&rid, cache.relative_ref(old.uri.base_uri()))?;
                stage.touch(&old.uri);
                old.release_cache(&mut stage, &book)?;
            }
            let encoded = view::encode(
                &table.name,
                id,
                &new.view,
                &frame,
                request,
                new.areas[0],
                limits,
            )?;
            stage.replace_blob(&old.uri, encoded)?;
            let presentation = Settings {
                name: change.name,
                style: change.style,
                repeat_labels: change.repeat_labels,
                blank_rows: change.blank_rows,
                ..Default::default()
            };
            if presentation.repeat_labels.is_some() || presentation.blank_rows.is_some() {
                old.report = crate::workbook::pivots::read(
                    stage.blob(&old.uri)?,
                    Some(stage.blob(&cache)?),
                    grid.name(),
                    limits,
                    &Default::default(),
                )?;
                old.cache = cache;
            }
            old.settings(&mut stage, &book, &presentation)?;
            return super::remove::recalculate(stage, &book, options, readers);
        }
        old.settings(&mut stage, &book, &request.settings)?;
        Ok(Commit::new(stage.commit_with_snapshot_limit(
            options.max_snapshot_bytes_value(),
        )?))
    }
}

/// Whether two names are those of one field.
fn same(a: &str, b: &str) -> bool {
    a == b || excel_key(a) == excel_key(b)
}

impl Existing {
    #[inline(never)]
    fn changed_axes(&self, r: &Create) -> bool {
        !r.same_axes(&self.report.table, same)
    }

    fn changed(&self, r: &Create) -> bool {
        !r.source.is_empty()
            || r.position
                .is_some_and(|p| !self.report.occupied_area().is_ok_and(|a| a.start() == p))
            || !r.same_fields(&self.report.table, same)
    }
}
