//! Recalculate a worksheet report only when its stored form can be reproduced.
use super::{
    Commit, Create, EditOptions, Grid, Package, Result, Staged, cells, ensure_apart, parts,
    remove::Existing, settings, source, target, unsupported, view,
};
use crate::raw::{Records, kind};
use litchi_opc::constants::relationship_type as rt;
use litchi_sheet::pivot::{PivotFieldRole, Settings, fields::Subtotal};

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
        request: Create,
        options: EditOptions,
    ) -> Result<Commit> {
        self.edit_pivot(sheet, index, request, true, options)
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
        self.edit_pivot(sheet, index, request, false, options)
    }

    fn edit_pivot(
        &self,
        sheet: usize,
        index: usize,
        mut request: Create,
        fields: bool,
        options: EditOptions,
    ) -> Result<Commit> {
        let mut stage = Staged::of_package(self)?;
        let book = stage.workbook()?;
        let mut old = Existing::load(&stage, &book, sheet, index)?;
        settings::validate(&book, &old, &request.settings)?;
        if old.report.settings.layout.is_none() {
            return Err(unsupported("incomplete pivot report"));
        }
        if fields && old.changed(&request) {
            let (grid, ordinal) = target(&book, sheet)?;
            let keep = old.dependencies(&stage, &book)?;
            let areas = old.areas(&stage, &book, sheet)?;
            let anchor = areas
                .last()
                .ok_or_else(|| unsupported("missing pivot location"))?
                .start();
            let mut saved = old.saved(&stage)?;
            let source = source::read(&book, sheet, &saved)?;
            let original = Grid::new(&source, &saved, anchor)?;
            let table = &old.report.table;
            let limits = stage.raw_limits();
            let encoded = view::encode(
                &table.name,
                table.cache_id,
                &original.view,
                &saved,
                original.areas[0],
                limits,
            )?;
            if encoded != stage.blob(&old.uri)? {
                return Err(unsupported(
                    "rebuilding this pivot would replace custom fields, formatting or view records",
                ));
            }
            drop(original);
            let (definition, rows) =
                crate::package::pivot::write::worksheet_cache(&source, limits)?;
            let cache = stage.opc().get_part(&old.cache)?;
            if cache.blob() != definition
                || cache.rels().len() != 1
                || !cache.rels().get("rId1").is_some_and(|r| {
                    !r.is_external()
                        && r.reltype() == rt::PIVOT_CACHE_RECORDS
                        && r.target_partname()
                            .is_ok_and(|uri| stage.blob(&uri).is_ok_and(|data| data == rows))
                })
            {
                return Err(unsupported(
                    "pivot cache has custom content or stale data, refresh it first",
                ));
            }
            drop((definition, rows));
            if request.source.is_empty() {
                request.source.clone_from(&saved.source);
            }
            let source = if request.source == saved.source && request.values == saved.values {
                source
            } else {
                source::read(&book, sheet, &request)?
            };
            let change = std::mem::take(&mut request.settings);
            let s = &mut saved.settings;
            s.layout = change.layout.or(s.layout);
            s.subtotals = change.default_subtotal.or(change.subtotals).or(s.subtotals);
            s.row_grand_totals = change.row_grand_totals.or(s.row_grand_totals);
            s.col_grand_totals = change.col_grand_totals.or(s.col_grand_totals);
            if let Some(text) = &change.grand_total_caption {
                s.grand_total_caption = Some(text.clone());
            }
            request.settings = saved.settings;
            request.show_drill = saved.show_drill;
            let new = Grid::new(&source, &request, request.position.unwrap_or(anchor))?;
            let source_area = (source.sheet == sheet).then_some(source.area);
            ensure_apart(
                &new.areas,
                source_area,
                &book,
                ordinal,
                sheet,
                grid.worksheet(),
                Some(table),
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
            let data = cells(&book, ordinal, &new.areas, &areas, new.cells)?;
            stage.replace_worksheet(&old.owner, data)?;
            let (id, cache) = parts::cache(&mut stage, &source)?;
            if cache != old.cache {
                if let Some(reason) = keep {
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
            let encoded = view::encode(&table.name, id, &new.view, &request, new.areas[0], limits)?;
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
        } else {
            old.settings(&mut stage, &book, &request.settings)?;
            if stage.blob(&old.uri)? != self.opc_package().get_part(&old.uri)?.blob() {
                target(&book, sheet)?;
            }
        }
        Ok(Commit::new(stage.commit_with_snapshot_limit(
            options.max_snapshot_bytes_value(),
        )?))
    }
}

impl Existing {
    fn changed(&self, r: &Create) -> bool {
        let t = &self.report.table;
        let different = |names: &[String], fields: &[PivotFieldRole]| {
            names.len() != fields.len() || names.iter().zip(fields).any(|(n, f)| *n != f.field_name)
        };

        !r.source.is_empty()
            || r.position
                .is_some_and(|p| !self.report.occupied_area().is_ok_and(|a| a.start() == p))
            || different(&r.rows, &t.row_fields)
            || different(&r.cols, &t.column_fields)
            || different(&r.filters, &t.filter_fields)
            || r.values.len() != t.data_fields.len()
            || r.values
                .iter()
                .zip(&t.data_fields)
                .any(|((name, sub), old)| {
                    *name != old.field_name || sub.to_pivot_value_function() != old.function
                })
    }

    fn saved(&self, stage: &Staged) -> Result<Create> {
        use Subtotal::*;
        static FUNCTIONS: &[Subtotal] = &[
            Sum, Count, Average, Max, Min, Product, CountNums, StdDev, StdDevP, Var, VarP,
        ];
        let mut request = Create::default();
        let t = &self.report.table;
        request.source = if let Some(name) = &t.source_name {
            name.clone()
        } else if let (Some(sheet), Some(area)) = (&t.source_sheet, &t.source_ref) {
            format!("'{}'!{area}", sheet.replace('\'', "''"))
        } else {
            return Err(unsupported("pivot requires a local worksheet source"));
        };
        let names =
            |fields: &[PivotFieldRole]| fields.iter().map(|f| f.field_name.clone()).collect();
        request.rows = names(&t.row_fields);
        request.cols = names(&t.column_fields);
        request.filters = names(&t.filter_fields);
        for f in &t.data_fields {
            let subtotal = FUNCTIONS
                .iter()
                .find(|s| s.to_pivot_value_function() == f.function)
                .ok_or_else(|| unsupported("custom aggregate"))?;
            request.values.push((f.field_name.clone(), *subtotal));
        }
        request.settings = self.report.settings.clone();
        let first = Records::new(stage.blob(&self.uri)?, stage.raw_limits())
            .step()
            .transpose()?;
        request.show_drill = first
            .filter(|r| r.kind() == kind::BEGIN_SX_VIEW)
            .and_then(|r| r.payload().get(2).map(|b| b & 16 == 0));
        Ok(request)
    }
}
