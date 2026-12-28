//! Worksheet feature reads of an eager [`Workbook`]: the values the
//! worksheet edit families list, read without decoding worksheet cells.

use super::Workbook;
use crate::comments::Record;
use crate::conditional_formatting::edit::DifferentialStyle;
use crate::drawing::edit::Element;
use crate::package::error::Result;
use crate::sheet::{FeatureSet, Features};

impl Workbook {
    /// Refresh the link tables after appending a worksheet reference.
    pub(crate) fn sparkline_context(
        &self,
        stream: &[u8],
    ) -> Result<crate::package::formula::Context> {
        let mut records = crate::raw::Records::new(stream, self.raw_limits);
        let info = Self::read_workbook(
            &mut records,
            &mut crate::ToleranceReport::default(),
            self.raw_limits,
        )?;
        let mut context = self.formula_context.clone();
        context.supporting_links = info.supporting_links.into();
        context.external_sheets = info.external_sheets.into();
        Ok(context)
    }

    /// Render a sparkline's data reference in the selected sheet's workbook context.
    pub fn sparkline_source(
        &self,
        sheet: usize,
        formula: &crate::sparkline::Formula,
    ) -> Result<String> {
        sparkline_source(
            &self.formula_context.for_sheet(sheet),
            formula,
            self.raw_limits,
        )
    }

    /// The sparkline groups of this worksheet in record order.
    pub fn worksheet_sparklines(&self, sheet: usize) -> Result<Option<crate::sparkline::Groups>> {
        let uri = crate::part_edit::worksheet_uri(self, sheet)?;
        crate::sparkline::worksheet::groups(
            self.package.get_part(&uri)?.blob(),
            self.semantic_limits.sparklines_value(),
        )
        .map_err(crate::package::PackageError::Sparkline)
    }

    /// Slicers owned by one worksheet, in relationship and record order.
    pub fn slicer_views(&self, sheet: usize) -> Result<Vec<crate::slicer::View>> {
        use crate::slicer::package::{VIEWS_CONTENT_TYPE, VIEWS_RELATIONSHIP_TYPE};
        let parts = self.related(
            sheet,
            &[VIEWS_RELATIONSHIP_TYPE],
            VIEWS_CONTENT_TYPE,
            crate::slicer::parse_views,
        )?;
        Ok(parts.into_iter().flat_map(|part| part.items).collect())
    }

    fn related<T>(
        &self,
        sheet: usize,
        types: &[&str],
        expected: &'static str,
        parse: fn(&[u8], crate::raw::Limits) -> Result<T>,
    ) -> Result<Vec<T>> {
        let uri = crate::part_edit::worksheet_uri(self, sheet)?;
        related_names(self.package.get_part(&uri)?.rels(), types)?
            .into_iter()
            .map(|uri| {
                let part = self.package.get_part(&uri)?;
                if part.content_type() != expected {
                    return Err(crate::package::PackageError::InvalidContentType { expected });
                }
                parse(part.blob(), self.raw_limits)
            })
            .collect()
    }

    /// The `select`ed hyperlinks, auto-filter, classic validations and
    /// conditional formats, and page breaks of the worksheet at
    /// complete-catalog position `sheet`.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or non-worksheet tab or a malformed
    /// stream.
    pub fn sheet_features(&self, sheet: usize, select: FeatureSet) -> Result<Features> {
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        let part = self.package.get_part(&worksheet)?;
        crate::sheet::features::read(
            part.blob(),
            part.rels(),
            &self.formula_context,
            sheet,
            self.leniency,
            select,
            self.raw_limits,
        )
    }

    /// Header and footer strings at a complete-catalog worksheet position.
    pub fn sheet_header_footer(
        &self,
        sheet: usize,
    ) -> Result<Option<crate::sheet::settings::HeaderFooter>> {
        let uri = crate::part_edit::worksheet_uri(self, sheet)?;
        let data = self.package.get_part(&uri)?.blob();
        let layout = crate::part_edit::SheetLayout::scan_with_limits(data, self.raw_limits)?;
        crate::sheet::settings::print::sections(data, &layout, self.raw_limits)
    }

    /// Inspect both direct and alternate print content before exporting a worksheet.
    pub fn sheet_print_content(
        &self,
        sheet: usize,
    ) -> Result<crate::sheet::settings::PrintContent> {
        use crate::sheet::settings::print::{self, PrintContent};
        let uri = crate::part_edit::worksheet_uri(self, sheet)?;
        let data = self.package.get_part(&uri)?.blob();
        let layout = crate::part_edit::SheetLayout::scan_with_limits(data, self.raw_limits)?;
        let (alternate_sections, alternate_setup) =
            print::alternate(data, &layout, self.raw_limits)?;
        Ok(PrintContent {
            sections: print::sections(data, &layout, self.raw_limits)?,
            alternate_sections,
            alternate_setup,
        })
    }

    /// Printed page orientation and odd-page text at a complete-catalog worksheet position.
    pub fn sheet_print_settings(&self, sheet: usize) -> Result<litchi_sheet::print::Settings> {
        let uri = crate::part_edit::worksheet_uri(self, sheet)?;
        let part = self.package.get_part(&uri)?;
        crate::sheet::settings::print::read(part.blob(), self.raw_limits)
    }

    /// The notes of the worksheet at complete-catalog position `sheet`, in
    /// stream order.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or non-worksheet tab or a malformed
    /// comments part.
    pub fn sheet_comments(&self, sheet: usize) -> Result<Vec<Record>> {
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        let part = self.package.get_part(&worksheet)?;
        match crate::comments::edit::comments_part(part.rels())? {
            Some((_, name)) => {
                crate::comments::edit::read(self.package.get_part(&name)?.blob(), self.raw_limits)
            },
            None => Ok(Vec::new()),
        }
    }

    /// The top-level objects of the drawing of the worksheet at
    /// complete-catalog position `sheet`, in drawing order.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or non-worksheet tab or a malformed
    /// drawing graph.
    pub fn drawing_elements(&self, sheet: usize) -> Result<Vec<Element>> {
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        litchi_spreadsheet_drawing::edit::eager_elements(&self.package, &worksheet)
    }

    /// The place and visibility of each note's box on the worksheet at
    /// complete-catalog position `sheet`, from its VML drawing. A note
    /// without a readable box is absent.
    #[must_use]
    pub fn note_boxes(&self, sheet: usize) -> litchi_spreadsheet_drawing::vml::NoteBoxes {
        crate::part_edit::worksheet_uri(self, sheet)
            .map(|part| litchi_spreadsheet_drawing::vml::note_boxes(&self.package, &part))
            .unwrap_or_default()
    }

    /// Inspect media and chart links without decoding drawing objects.
    ///
    /// # Errors
    /// Returns an error on a non-worksheet tab or an unresolved drawing.
    pub fn drawing_links(&self, sheet: usize) -> Result<crate::drawing::DrawingLinks> {
        use crate::drawing::DrawingLinks;
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        let Some(uri) = litchi_spreadsheet_drawing::objects::drawing_of(
            self.package.get_part(&worksheet)?.rels(),
        )?
        else {
            return Ok(DrawingLinks::default());
        };
        let part = self.package.get_part(&uri)?;
        let mut links = DrawingLinks::inspect(part.rels());
        if !links.images && !links.charts {
            links.present = memchr::memmem::find(part.blob(), b"Anchor").is_some();
        }
        Ok(links)
    }

    /// The charts of the drawing of the worksheet at complete-catalog
    /// position `sheet`, in drawing order, with their chart part markup.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or non-worksheet tab or a malformed
    /// drawing graph.
    pub fn drawing_charts(&self, sheet: usize) -> Result<Vec<crate::drawing::edit::ChartPart>> {
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        crate::drawing::edit::eager_charts(&self.package, &worksheet)
    }

    /// Visit the charts within the remaining workbook dump budget and return
    /// the total number of chart frames, including those skipped.
    ///
    /// # Errors
    /// Returns an error when the worksheet drawing cannot be read.
    pub fn visit_charts_for_dump(
        &self,
        sheet: usize,
        spent: &mut usize,
        visit: &mut litchi_spreadsheet_drawing::chart::replay::Visitor<'_>,
    ) -> Result<usize> {
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        let rels = self.package.get_part(&worksheet)?.rels();
        Ok(
            litchi_spreadsheet_drawing::chart::replay::Package::Eager(&self.package)
                .visit(rels, false, spent, visit)?,
        )
    }

    /// Whether the drawing of the worksheet at complete-catalog position
    /// `sheet` hosts a chart. The chart parts are not read.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or non-worksheet tab or a malformed
    /// drawing graph.
    pub fn has_drawing_charts(&self, sheet: usize) -> Result<bool> {
        let worksheet = crate::part_edit::worksheet_uri(self, sheet)?;
        crate::drawing::edit::eager_has_charts(&self.package, &worksheet)
    }

    /// The differential formats (`BrtDXF`) of the styles part.
    ///
    /// # Errors
    ///
    /// Returns an error for a malformed styles part.
    pub fn differential_formats(&self) -> Result<Vec<DifferentialStyle>> {
        Ok(self.differential_formats_with_gaps()?.0)
    }

    /// The differential formats with the ascending positions of those that
    /// have properties [`DifferentialStyle`] does not hold, such as borders,
    /// number formats and theme colors.
    ///
    /// # Errors
    ///
    /// Returns an error for a malformed styles part.
    pub fn differential_formats_with_gaps(&self) -> Result<(Vec<DifferentialStyle>, Vec<usize>)> {
        match crate::conditional_formatting::edit::styles_part(&self.package)? {
            Some(styles) => crate::conditional_formatting::edit::read_differentials(
                self.package.get_part(&styles)?.blob(),
                self.raw_limits,
            ),
            None => Ok(Default::default()),
        }
    }
}

/// Targets of the requested worksheet relationship types in stable order.
pub(super) fn related_names(
    rels: &litchi_opc::Relationships,
    types: &[&str],
) -> Result<Vec<litchi_opc::PackURI>> {
    let mut targets = Vec::new();
    for rel in rels.iter().filter(|rel| types.contains(&rel.reltype())) {
        if rel.is_external() {
            return Err(crate::package::PackageError::InvalidFormat(
                "a worksheet object relationship cannot be external",
            ));
        }
        targets.push((rel.r_id(), rel.target_partname()?));
    }
    targets.sort_unstable_by_key(|(id, _)| *id);
    Ok(targets.into_iter().map(|(_, uri)| uri).collect())
}

pub(super) fn sparkline_source(
    context: &crate::package::formula::Context,
    formula: &crate::sparkline::Formula,
    limits: crate::raw::Limits,
) -> Result<String> {
    let tokens = crate::formula::Parser::with_extra(formula.tokens(), formula.ancillary(), limits)
        .parse()?;
    Ok(crate::formula::Compiler::try_tokens_to_string_with_resolution(&tokens, context)?)
}
