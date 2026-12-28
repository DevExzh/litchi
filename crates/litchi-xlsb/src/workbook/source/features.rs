//! Worksheet feature reads of a source-backed workbook: only the selected
//! worksheet stream and the parts its features live in are read, and the
//! worksheet's cells are not decoded.

use super::{
    SourceBackedWorkbook, SourceBackedWorksheet, XLSB_COMMENTS_CONTENT_TYPE, postflight_package,
    preflight_package, require_content_type,
};
use crate::comments::Record;
use crate::conditional_formatting::edit::DifferentialStyle;
use crate::drawing::edit::Element;
use crate::package::error::{Error, Result};
use crate::sheet::{FeatureSet, Features, Kind};
use litchi_sheet::pivot::read::{LabelBudget, Reports};

impl SourceBackedWorksheet {
    /// Extended properties of a rich-text run's font.
    ///
    /// # Errors
    ///
    /// Returns source or stylesheet errors while resolving the font.
    pub fn run_font_details(&self, id: u16) -> Result<Option<crate::styles::FontDetails>> {
        Ok(self.inner.styles_with_details()?.1.font(usize::from(id)))
    }

    /// Render a sparkline's data reference against the source workbook's name and sheet tables.
    pub fn sparkline_source(&self, formula: &crate::sparkline::Formula) -> Result<String> {
        self.fenced(|| {
            let mut context = self
                .inner
                .formula_context
                .for_sheet(self.metadata().workbook_position);
            if let Some(link) = formula
                .ixti()
                .and_then(|i| context.external_sheets.get(usize::from(i)))
                .and_then(|xti| usize::try_from(xti.external_link).ok())
                .and_then(|i| context.supporting_links.get(i))
                && matches!(
                    link,
                    crate::package::formula::SupportingLink::ExternalWorkbook(_)
                )
            {
                context.external_books = self.inner.external_books()?;
            }
            super::super::features::sparkline_source(&context, formula, self.inner.raw_limits)
        })
    }

    pub(super) fn read_table(&self, name: &litchi_opc::PackURI) -> Result<super::Table> {
        let _ = preflight_package(&self.inner.package)?;
        let part = self.inner.package.part(name)?;
        require_content_type(&part, super::XLSB_TABLE_CONTENT_TYPE)?;
        let data = part.data()?;
        let table =
            crate::package::table::parse_table_part(data.as_bytes(), self.inner.raw_limits)?;
        postflight_package(&self.inner.package)?;
        Ok(table)
    }

    // Relationship iteration is unordered. Only a sheet with multiple
    // tables needs its BrtListPart sequence to resolve positional paths.
    pub(super) fn read_ordered_tables(
        &self,
        tables: &mut Vec<super::Table>,
        count: usize,
    ) -> Result<()> {
        let part = self.inner.package.part(self.physical_partname()?)?;
        let ids = crate::package::table::parse_table_part_rel_ids(
            part.data()?.as_bytes(),
            self.inner.raw_limits,
        )?;
        if ids.len() != count {
            return Err(Error::InvalidRelationship(
                "worksheet table count differs from its relationships",
            ));
        }
        let mut seen = std::collections::HashSet::new();
        for id in &ids {
            if !seen.insert(id.as_str()) {
                return Err(Error::InvalidRelationship(
                    "duplicate worksheet table reference",
                ));
            }
            let rel = part.rels().get(id).ok_or(Error::InvalidRelationship(
                "BrtListPart relationship on sheet is missing",
            ))?;
            tables.push(self.read_table(&rel.target_partname()?)?);
        }
        Ok(())
    }

    /// Whether the worksheet has any table relationships. Uses only the
    /// catalog collected at open, without inflating a table or worksheet.
    #[must_use]
    pub fn has_tables(&self) -> bool {
        !self.inner.table_parts.is_empty()
            && self
                .inner
                .worksheet_positions
                .binary_search(&self.catalog_position)
                .is_ok_and(|ordinal| {
                    self.inner
                        .table_parts
                        .binary_search_by_key(&ordinal, |p| p.worksheet_position)
                        .is_ok()
                })
    }

    /// Whether the worksheet stream contains a sparkline collection.
    pub fn has_sparklines(&self) -> Result<bool> {
        self.fenced(|| {
            let part = self.inner.package.part(self.physical_partname()?)?;
            Ok(crate::sparkline::worksheet::has_groups(
                part.data()?.as_bytes(),
            ))
        })
    }

    /// The sparkline groups of this worksheet in record order.
    pub fn worksheet_sparklines(&self) -> Result<Option<crate::sparkline::Groups>> {
        self.fenced(|| {
            let part = self.inner.package.part(self.physical_partname()?)?;
            crate::sparkline::worksheet::groups(
                part.data()?.as_bytes(),
                self.inner.semantic_limits.sparklines_value(),
            )
            .map_err(Error::Sparkline)
        })
    }

    /// Merged ranges of this worksheet without materializing its cells.
    pub fn merged_cell_ranges(&self) -> Result<Vec<crate::merged_cells::MergedCell>> {
        self.fenced(|| {
            let part = self.inner.package.part(self.physical_partname()?)?;
            Ok(crate::Workbook::inspect_merge_block(
                part.data()?.as_bytes(),
                self.inner.raw_limits,
            )?
            .ranges)
        })
    }

    /// The PivotTable names and cache identifiers on one worksheet.
    pub fn pivot_bindings(&self) -> Result<Vec<(String, u32)>> {
        Ok(self
            .pivot_views()?
            .into_iter()
            .map(|v| (v.name().to_owned(), v.cache_id()))
            .collect())
    }

    /// PivotTable names, cache IDs and displayed ranges on this worksheet.
    pub fn pivot_views(&self) -> Result<Vec<crate::package::formula::View>> {
        use litchi_opc::constants::relationship_type as rt;
        self.related(
            &[rt::PIVOT_TABLE, rt::STRICT_PIVOT_TABLE],
            "application/vnd.ms-excel.pivotTable",
            |bytes, limits| {
                crate::Workbook::parse_pivot_view(
                    bytes,
                    self.metadata().workbook_position,
                    limits,
                    None,
                )
            },
        )
    }

    /// Whether this sheet links to any pivot table, without opening the view.
    pub fn has_pivot_tables(&self) -> bool {
        self.metadata().has_pivots
    }

    /// Reports on this worksheet, with cache headings but without saved data rows.
    pub fn pivot_reports(&self) -> Result<Vec<litchi_sheet::pivot::Report>> {
        self.iter_pivot_reports(LabelBudget::new())?.collect()
    }

    /// Iterate in worksheet relationship order, loading each view on demand.
    #[doc(hidden)]
    pub fn iter_pivot_reports(&self, labels: LabelBudget) -> Result<Reports<'static, Error>> {
        use super::super::pivots;
        let names = self.fenced(|| {
            if !self.has_pivot_tables() {
                return Ok(Vec::new());
            }
            let sheet = self.inner.package.part(self.physical_partname()?)?;
            pivots::tables(sheet.rels())
        })?;
        let owner = self.clone();
        Ok(Reports::new(names.len(), move |index| {
            owner.fenced(|| {
                let package = &owner.inner.package;
                let part = package.part(&names[index])?;
                require_content_type(&part, "application/vnd.ms-excel.pivotTable")?;
                let data = part.data()?;
                let cache = pivots::cache(part.rels())
                    .and_then(|uri| package.part(&uri).ok())
                    .filter(|p| p.content_type() == pivots::CACHE_TYPE)
                    .map(|p| p.data())
                    .transpose();
                let cache = match cache {
                    Ok(cache) => cache,
                    Err(litchi_opc::OpcError::ZipError(_)) => {
                        let view = crate::Workbook::parse_pivot_view(
                            data.as_bytes(),
                            owner.metadata().workbook_position,
                            owner.inner.raw_limits,
                            None,
                        )?;
                        return Ok(pivots::binding(&view, &owner.metadata().name));
                    },
                    Err(error) => return Err(error.into()),
                };
                pivots::read(
                    data.as_bytes(),
                    cache.as_ref().map(|d| d.as_bytes()),
                    &owner.metadata().name,
                    owner.inner.raw_limits,
                    &labels,
                )
            })
        }))
    }

    /// Slicers owned by one worksheet, in relationship and record order.
    pub fn slicer_views(&self) -> Result<Vec<crate::slicer::View>> {
        use crate::slicer::package::{VIEWS_CONTENT_TYPE, VIEWS_RELATIONSHIP_TYPE};
        let parts = self.related(
            &[VIEWS_RELATIONSHIP_TYPE],
            VIEWS_CONTENT_TYPE,
            crate::slicer::parse_views,
        )?;
        Ok(parts.into_iter().flat_map(|part| part.items).collect())
    }

    fn related<T>(
        &self,
        types: &[&str],
        expected: &'static str,
        parse: impl Fn(&[u8], crate::raw::Limits) -> Result<T>,
    ) -> Result<Vec<T>> {
        self.fenced(|| {
            let sheet = self.inner.package.part(self.physical_partname()?)?;
            super::super::features::related_names(sheet.rels(), types)?
                .into_iter()
                .map(|uri| {
                    let part = self.inner.package.part(&uri)?;
                    require_content_type(&part, expected)?;
                    parse(part.data()?.as_bytes(), self.inner.raw_limits)
                })
                .collect()
        })
    }

    fn fenced<T>(&self, read: impl FnOnce() -> Result<T>) -> Result<T> {
        let _ = preflight_package(&self.inner.package)?;
        if !matches!(self.metadata().kind, Kind::Worksheet) {
            return Err(Error::UnsupportedFeature(
                "worksheet features belong to worksheets",
            ));
        }
        let result = read();
        postflight_package(&self.inner.package)?;
        result
    }

    /// The `select`ed hyperlinks, auto-filter, classic validations and
    /// conditional formats, page setup, and page breaks of this worksheet, read without
    /// decoding its cells.
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab, a changed source, or a
    /// malformed stream.
    pub fn features(&self, select: FeatureSet) -> Result<Features> {
        let features = self.fenced(|| {
            let partname = self.physical_partname()?.clone();
            let mut context = std::borrow::Cow::Borrowed(&self.inner.formula_context);
            if select.intersects(FeatureSet::VALIDATIONS | FeatureSet::FORMATS) {
                let context = context.to_mut();
                context.external_books = self.inner.external_books()?;
                context.tables = self.inner.tables()?;
            }
            let part = self.inner.package.part(&partname)?;
            let data = part.data()?;
            crate::sheet::features::read(
                data.as_bytes(),
                part.rels(),
                &context,
                self.metadata().workbook_position,
                self.inner.leniency,
                select,
                self.inner.raw_limits,
            )
        })?;
        if !features.tolerance.is_clean() {
            self.metadata()
                .pane_tolerance
                .get_or_init(|| Box::new(features.tolerance.clone()));
        }
        Ok(features)
    }

    /// Printed page orientation and odd-page text without decoding cells.
    pub fn print_settings(&self) -> Result<litchi_sheet::print::Settings> {
        self.fenced(|| {
            let part = self.inner.package.part(self.physical_partname()?)?;
            crate::sheet::settings::print::read(part.data()?.as_bytes(), self.inner.raw_limits)
        })
    }

    /// Read all header and footer sections and flags without decoding cells.
    ///
    /// # Errors
    ///
    /// Returns an error for a changed source, a non-worksheet tab or a malformed collection.
    pub fn header_footer(&self) -> Result<Option<crate::sheet::settings::HeaderFooter>> {
        self.fenced(|| {
            let part = self.inner.package.part(self.physical_partname()?)?;
            let data = part.data()?;
            let limits = self.inner.raw_limits;
            let layout = crate::part_edit::SheetLayout::scan_with_limits(data.as_bytes(), limits)?;
            crate::sheet::settings::print::sections(data.as_bytes(), &layout, limits)
        })
    }

    /// The notes of this worksheet, in stream order.
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab, a changed source, or a
    /// malformed comments part.
    pub fn comments(&self) -> Result<Vec<Record>> {
        self.fenced(|| {
            let partname = self.physical_partname()?.clone();
            let part = self.inner.package.part(&partname)?;
            let Some((_, name)) = crate::comments::edit::comments_part(part.rels())? else {
                return Ok(Vec::new());
            };
            let comments = self.inner.package.part(&name)?;
            require_content_type(&comments, XLSB_COMMENTS_CONTENT_TYPE)?;
            crate::comments::edit::read(comments.data()?.as_bytes(), self.inner.raw_limits)
        })
    }

    /// The top-level objects of this worksheet's drawing, in drawing order.
    /// Only the worksheet's relationships, its drawing part and the image
    /// parts' entries are read.
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab, a changed source, or a
    /// malformed drawing graph.
    pub fn drawing_elements(&self) -> Result<Vec<Element>> {
        self.fenced(|| {
            let partname = self.physical_partname()?.clone();
            crate::drawing::edit::source_elements(&self.inner.package, &partname)
        })
    }

    /// Inspect unresolved drawing links, probing only small parts for an empty root.
    ///
    /// # Errors
    /// Returns an error on a source failure or an unresolved drawing.
    pub fn drawing_links(&self) -> Result<crate::drawing::DrawingLinks> {
        use crate::drawing::DrawingLinks;
        self.fenced(|| {
            let sheet = self.inner.package.part(self.physical_partname()?)?;
            let Some(uri) = litchi_spreadsheet_drawing::objects::drawing_of(sheet.rels())? else {
                return Ok(DrawingLinks::default());
            };
            let part = self.inner.package.part(&uri)?;
            let mut links = DrawingLinks::inspect(part.rels());
            if !links.images && !links.charts && part.declared_uncompressed_size()? <= 4096 {
                links.present = memchr::memmem::find(part.data()?.as_bytes(), b"Anchor").is_some();
            }
            Ok(links)
        })
    }

    /// The charts of this worksheet's drawing, in drawing order, with their
    /// chart part markup.
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab, a changed source, or a
    /// malformed drawing graph.
    pub fn drawing_charts(&self) -> Result<Vec<crate::drawing::edit::ChartPart>> {
        self.fenced(|| {
            let partname = self.physical_partname()?.clone();
            crate::drawing::edit::source_charts(&self.inner.package, &partname)
        })
    }

    /// Visit the charts within the remaining workbook dump budget and return
    /// the total number of chart frames, including those skipped.
    ///
    /// # Errors
    /// Returns an error when the worksheet drawing cannot be read.
    pub fn visit_charts_for_dump(
        &self,
        spent: &mut usize,
        visit: &mut litchi_spreadsheet_drawing::chart::replay::Visitor<'_>,
    ) -> Result<usize> {
        self.fenced(|| {
            let worksheet = self.physical_partname()?;
            let rels = self.inner.package.part(worksheet)?.rels();
            Ok(
                litchi_spreadsheet_drawing::chart::replay::Package::Source(&self.inner.package)
                    .visit(rels, false, spent, visit)?,
            )
        })
    }

    /// Whether this worksheet's drawing hosts a chart. The chart parts are
    /// not read.
    ///
    /// # Errors
    ///
    /// Returns an error for a non-worksheet tab, a changed source, or a
    /// malformed drawing graph.
    pub fn has_drawing_charts(&self) -> Result<bool> {
        self.fenced(|| {
            let partname = self.physical_partname()?.clone();
            crate::drawing::edit::source_has_charts(&self.inner.package, &partname)
        })
    }
}

impl SourceBackedWorkbook {
    /// The differential formats (`BrtDXF`) of the styles part.
    ///
    /// # Errors
    ///
    /// Returns an error for a changed source or a malformed styles part.
    pub fn differential_formats(&self) -> Result<Vec<DifferentialStyle>> {
        let _ = preflight_package(&self.inner.package)?;
        let result = (|| {
            let Some(styles) = self.inner.styles_part.clone() else {
                return Ok(Vec::new());
            };
            let part = self.inner.package.part(&styles)?;
            let read = crate::conditional_formatting::edit::read_differentials(
                part.data()?.as_bytes(),
                self.inner.raw_limits,
            )?;
            Ok(read.0)
        })();
        postflight_package(&self.inner.package)?;
        result
    }
}

#[cfg(test)]
mod tests {
    use crate::Package;
    use crate::SourceBackedWorkbook;
    use crate::conditional_formatting::edit::DifferentialStyle;
    use crate::conditional_formatting::{Formatting, Rule, RuleType};
    use crate::data_validation::Validation;
    use crate::drawing::edit::{Marker, Placement, ShapeSpec};
    use crate::hyperlinks::Hyperlink;
    use crate::page_breaks::{Break, PageBreaks};
    use crate::sheet::FeatureSet;

    fn featured() -> Package {
        let package = Package::new().unwrap();
        let mut edit = package.edit_hyperlinks().unwrap();
        edit.add(
            0,
            Hyperlink::new_external(0, 0, 0, 0, "https://a.test/".into()),
        )
        .unwrap();
        let package = edit.commit().unwrap().into_package();
        let mut edit = package.edit_data_validations().unwrap();
        let mut validation = Validation::new(1, "A1:A3".to_owned());
        validation.operator = 4;
        validation.formula1 = Some("1".to_owned());
        edit.add(0, validation).unwrap();
        let package = edit.commit().unwrap().into_package();
        let mut edit = package.edit_conditional_formats().unwrap();
        let dxf = edit
            .add_differential(&DifferentialStyle {
                bold: Some(true),
                ..DifferentialStyle::default()
            })
            .unwrap();
        let mut rule = Rule::new(RuleType::CellIs, 1);
        rule.operator = Some(5);
        rule.formula_texts = vec!["3".to_owned()];
        rule.dxf_id = Some(dxf);
        let mut format = Formatting::new(vec!["B1:B4".to_owned()]);
        format.add_rule(rule);
        edit.add(0, format).unwrap();
        let package = edit.commit().unwrap().into_package();
        let mut edit = package.edit_page_breaks().unwrap();
        edit.set_page_breaks(
            0,
            &PageBreaks {
                rows: vec![Break::row(5)],
                columns: vec![],
            },
        )
        .unwrap();
        let package = edit.commit().unwrap().into_package();
        let mut edit = package.edit_comments().unwrap();
        edit.add(0, 2, 2, "Ann", "note").unwrap();
        let package = edit.commit().unwrap().into_package();
        let mut edit = package.edit_drawings().unwrap();
        let placement = Placement::TwoCell {
            from: Marker::cell(3, 3),
            to: Marker::cell(5, 6),
        };
        edit.add_shape(0, &ShapeSpec::new(placement, "Box"))
            .unwrap();
        edit.commit().unwrap().into_package()
    }

    #[test]
    fn source_reads_equal_eager_reads() {
        let package = featured();
        let bytes = package.to_bytes().unwrap();
        let workbook = package.workbook().unwrap();
        let source = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
        let sheet = source.sheet_by_index(0).unwrap().unwrap();
        let eager = workbook.sheet_features(0, FeatureSet::all()).unwrap();
        let lazy = sheet.features(FeatureSet::all()).unwrap();
        assert_eq!(lazy.hyperlinks, eager.hyperlinks);
        assert_eq!(
            lazy.hyperlinks[0].target.as_deref(),
            Some("https://a.test/")
        );
        assert_eq!(lazy.validations, eager.validations);
        assert_eq!(lazy.formats.len(), 1);
        assert_eq!(lazy.formats[0].rules[0].formula_texts, ["3"]);
        assert_eq!(lazy.page_breaks, eager.page_breaks);
        assert_eq!(
            sheet.comments().unwrap(),
            workbook.sheet_comments(0).unwrap()
        );
        assert_eq!(
            sheet.drawing_elements().unwrap(),
            workbook.drawing_elements(0).unwrap()
        );
        assert_eq!(
            source.differential_formats().unwrap(),
            workbook.differential_formats().unwrap()
        );
        assert_eq!(workbook.differential_formats().unwrap()[0].bold, Some(true));
    }

    #[test]
    fn charts_read_on_both_owners() {
        let bytes = std::fs::read(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/poi/test-data/spreadsheet/testVarious.xlsb"
        ))
        .unwrap();
        let workbook = Package::from_bytes(&bytes)
            .unwrap()
            .materialize_workbook()
            .unwrap();
        let eager = workbook.drawing_charts(0).unwrap();
        assert_eq!(eager.len(), 1);
        assert!(eager[0].xml.starts_with(b"<?xml"));
        let source = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
        let sheet = source.sheet_by_index(0).unwrap().unwrap();
        assert_eq!(sheet.drawing_charts().unwrap(), eager);
    }
}
