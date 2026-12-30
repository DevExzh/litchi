//! SpreadsheetML object parts published alongside an authored workbook.

use super::{
    drawing::Drawing,
    model::{ConditionalFormat, Range, Sheet},
};
use crate::conditional_formatting::{ColorScale, DataBar, IconSet, Icons};
use crate::style::cell_format::Scheme;
use std::{
    collections::{BTreeMap, BTreeSet},
    sync::Arc,
};

pub(super) type PhoneticFormat = (crate::PhoneticType, crate::PhoneticAlignment);

/// Visual comparison applied to a cell range.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum VisualRule {
    /// Color ramp and its thresholds.
    ColorScale(ColorScale),
    /// Data-bar limits, direction and color.
    DataBar(DataBar),
    /// Icon family and its thresholds.
    IconSet(Icons<IconSet>),
}

#[derive(Debug, Clone)]
pub(super) struct VisualFormat {
    pub(super) ranges: Vec<Range>,
    pub(super) rule: VisualRule,
    pub(super) stop_if_true: bool,
}

#[derive(Default)]
pub(super) struct SheetObjects {
    pub(super) first_page: Option<litchi_sheet::print::PageNumber>,
    pub(super) visible_guides: BTreeSet<(u32, u32)>,
    pub(super) blank_runs: Vec<(usize, u32)>,
    pub(super) formulas: Vec<(usize, super::model::FormulaKind, String)>,
    pub(super) drawings: Vec<Drawing>,
    pub(super) code_name: Option<String>,
    pub(super) visuals: BTreeMap<usize, Vec<VisualFormat>>,
    pub(super) note_boxes: Option<Arc<super::NoteBoxes>>,
}

pub(super) enum Format<'a> {
    Classic(&'a ConditionalFormat),
    Visual(&'a VisualFormat),
}

pub(super) struct FormatGroup<'a> {
    pub(super) ranges: &'a [Range],
    pub(super) rules: Vec<(usize, Format<'a>)>,
}

impl SheetObjects {
    pub(super) fn check_rule_formulas(&self, sheet: &Sheet) -> std::io::Result<()> {
        use super::model::CfRule;
        use litchi_core::FileFormat::Xlsx;
        use litchi_sheet::formula::rule;
        for v in &sheet.validations {
            for f in v.formula1.iter().chain(&v.formula2) {
                if let Some(reason) = rule::refusal(Xlsx, f) {
                    return Err(std::io::Error::other(reason));
                }
            }
        }
        for cf in &sheet.conditional_formats {
            let formulas = match &cf.rule {
                CfRule::Expression(f) => std::slice::from_ref(f),
                CfRule::CellIs { formulas, .. } => formulas.as_slice(),
                CfRule::Top { .. } => continue,
            };
            if let Some(reason) = formulas.iter().find_map(|f| rule::refusal(Xlsx, f)) {
                return Err(std::io::Error::other(reason));
            }
        }
        for visual in self.visuals.values().flatten() {
            let thresholds = match &visual.rule {
                VisualRule::ColorScale(scale) => &scale.thresholds,
                VisualRule::DataBar(bar) => &bar.thresholds,
                VisualRule::IconSet(set) => &set.thresholds,
            };
            for value in thresholds {
                if let Some(text) = &value.value
                    && let Some(reason) = rule::text_refusal(Xlsx, text)
                {
                    return Err(std::io::Error::other(reason));
                }
            }
        }
        Ok(())
    }

    /// SpreadsheetML puts all rule priorities for an sqref in one element.
    pub(super) fn format_groups<'a>(&'a self, sheet: &'a Sheet) -> Vec<FormatGroup<'a>> {
        let mut slots = BTreeMap::new();
        let mut groups = Vec::new();
        for (ordinal, format) in self.formats(sheet).enumerate() {
            let ranges = match format {
                Format::Classic(rule) => rule.ranges.as_slice(),
                Format::Visual(rule) => rule.ranges.as_slice(),
            };
            let slot = *slots.entry(ranges).or_insert_with(|| {
                groups.push(FormatGroup {
                    ranges,
                    rules: Vec::new(),
                });
                groups.len() - 1
            });
            groups[slot].rules.push((ordinal + 1, format));
        }
        groups
    }

    fn formats<'a>(&'a self, sheet: &'a Sheet) -> impl Iterator<Item = Format<'a>> {
        (0..=sheet.conditional_formats.len()).flat_map(move |index| {
            self.visuals
                .get(&index)
                .into_iter()
                .flatten()
                .map(Format::Visual)
                .chain(sheet.conditional_formats.get(index).map(Format::Classic))
        })
    }
}

/// Workbook settings, drawings, visual conditional formats and optional VBA content for
/// [`super::write_to_with_parts`]. Sheet positions are zero-based.
#[derive(Default)]
#[non_exhaustive]
pub struct ObjectParts {
    pub(super) external_links: BTreeMap<usize, Vec<u8>>,
    font_schemes: BTreeMap<u32, Scheme>,
    pub(super) phonetic_formats: BTreeMap<u32, PhoneticFormat>,
    pub(super) sheets: BTreeMap<usize, SheetObjects>,
    pub(super) macro_enabled: bool,
    pub(super) workbook_code_name: Option<String>,
    pub(super) full_calculation_on_load: bool,
    pub(super) calculation_mode: crate::calculation_properties::Mode,
    pub(super) vba_project: Option<Arc<Vec<u8>>>,
}

impl ObjectParts {
    /// Bind a zero-based index in the authored font table to the theme's
    /// heading or body font. Use [`Scheme::None`] for a fixed typeface.
    pub fn set_font_scheme(&mut self, index: u32, scheme: Scheme) {
        if scheme == Scheme::None {
            self.font_schemes.remove(&index);
        } else {
            self.font_schemes.insert(index, scheme);
        }
    }

    /// Return the theme selection for a font, including its uses in
    /// rich text and pronunciation guides.
    #[must_use]
    pub fn font_scheme(&self, index: u32) -> Scheme {
        self.font_schemes
            .get(&index)
            .copied()
            .unwrap_or(Scheme::None)
    }

    /// Select the type and alignment of a pronunciation guide by index in
    /// the authored workbook's string table, before shared-string deduplication.
    pub fn set_phonetic_format(
        &mut self,
        index: u32,
        kind: crate::PhoneticType,
        alignment: crate::PhoneticAlignment,
    ) {
        if (kind, alignment)
            == (
                crate::PhoneticType::FullWidthKatakana,
                crate::PhoneticAlignment::Left,
            )
        {
            self.phonetic_formats.remove(&index);
        } else {
            self.phonetic_formats.insert(index, (kind, alignment));
        }
    }

    /// Return the effective type and alignment for an authored string.
    #[must_use]
    pub fn phonetic_format(&self, index: u32) -> (crate::PhoneticType, crate::PhoneticAlignment) {
        self.phonetic_formats.get(&index).copied().unwrap_or((
            crate::PhoneticType::FullWidthKatakana,
            crate::PhoneticAlignment::Left,
        ))
    }

    /// Whether the specified zero-based cell requests visible guides.
    #[must_use]
    pub fn shows_phonetic(&self, sheet: usize, row: u32, column: u32) -> bool {
        self.sheets
            .get(&sheet)
            .is_some_and(|s| s.visible_guides.contains(&(row, column)))
    }

    /// Display the pronunciation guide for this zero-based cell. Other
    /// cells sharing the same string retain their own visibility.
    pub fn show_phonetic(&mut self, sheet: usize, row: u32, column: u32) {
        self.sheets
            .entry(sheet)
            .or_default()
            .visible_guides
            .insert((row, column));
    }

    /// Whether the workbook requests a full calculation when opened.
    #[must_use]
    pub fn full_calculation_on_load(&self) -> bool {
        self.full_calculation_on_load
    }

    /// Request recalculation of all formulas when the workbook opens.
    pub fn set_full_calculation_on_load(&mut self, enabled: bool) {
        self.full_calculation_on_load = enabled;
    }

    /// Select the workbook's formula recalculation mode. The default is automatic.
    pub fn set_calculation_mode(&mut self, mode: crate::calculation_properties::Mode) {
        self.calculation_mode = mode;
    }

    /// The effective calculation mode of the authored workbook.
    #[must_use]
    pub fn calculation_mode(&self) -> crate::calculation_properties::Mode {
        self.calculation_mode
    }

    /// Override automatic page numbering on the zero-based worksheet.
    pub fn set_first_page_number(&mut self, sheet: usize, number: litchi_sheet::print::PageNumber) {
        self.sheets.entry(sheet).or_default().first_page = Some(number);
    }

    /// Explicit starting page number, if any, on the zero-based worksheet.
    #[must_use]
    pub fn first_page_number(&self, sheet: usize) -> Option<litchi_sheet::print::PageNumber> {
        self.sheets.get(&sheet)?.first_page
    }

    /// Place the boxes of the sheet's notes; a note without a place gets
    /// Excel's default box beside its cell.
    pub fn set_note_boxes(&mut self, sheet: usize, boxes: super::NoteBoxes) {
        self.sheets.entry(sheet).or_default().note_boxes = Some(boxes.into());
    }

    /// The boxes given to the notes of a sheet.
    #[must_use]
    pub fn note_boxes(&self, sheet: usize) -> Option<&Arc<super::NoteBoxes>> {
        self.sheets.get(&sheet)?.note_boxes.as_ref()
    }

    /// Render a cell formula now so its expression tree can be dropped.
    /// `index` is the zero-based position of the cached value in [`Sheet::cells`].
    /// Supply formulas in increasing cell order and leave the corresponding
    /// [`super::model::Cell::formula`] empty.
    pub fn push_cell_formula(
        &mut self,
        sheet: usize,
        index: usize,
        formula: super::model::Formula,
    ) {
        let text = super::formula::text::print(&formula.expr);
        self.sheets
            .entry(sheet)
            .or_default()
            .formulas
            .push((index, formula.kind, text));
    }

    /// Extend individual stored blanks through an inclusive final column,
    /// retaining their style. Each pair gives the zero-based position in
    /// [`Sheet::cells`] and the zero-based last column. Runs must be ordered
    /// by position and cannot cross another stored cell.
    pub fn set_blank_runs(&mut self, sheet: usize, runs: Vec<(usize, u32)>) {
        self.sheets.entry(sheet).or_default().blank_runs = runs;
    }

    /// Retain inert names and cell caches for an external workbook directory
    /// at the given zero-based position in the authored workbook.
    pub fn set_external_link_data(
        &mut self,
        index: usize,
        book: &super::model::ExternalBook,
        defined_names: Vec<crate::external_links::DefinedName>,
        cached_sheets: Vec<crate::external_links::SheetData>,
    ) -> Result<(), crate::external_links::Error> {
        use crate::external_links::{Link, Target, Workbook};
        let link = Link::Workbook(Workbook {
            target: Target {
                relationship_id: "rId1".into(),
                target: book.target.clone(),
                relationship_type: super::opc::REL_EXTERNAL_LINK_PATH.into(),
            },
            sheet_names: book.sheets.clone(),
            defined_names,
            cached_sheets,
            alternate_urls: None,
        });
        let data = link.to_xml(&litchi_opc::SourceLimits::default())?;
        self.external_links.insert(index, data);
        Ok(())
    }

    /// Select the macro-enabled SpreadsheetML main part even for an empty project.
    pub fn set_macro_enabled(&mut self, enabled: bool) {
        self.macro_enabled = enabled;
    }
    /// Set the original VBA streams, packaged as a standalone compound file.
    pub fn set_vba_project(&mut self, bytes: Vec<u8>) {
        self.vba_project = Some(Arc::new(bytes));
        self.macro_enabled = true;
    }
    /// Bind the workbook to its VBA document module.
    pub fn set_workbook_code_name(&mut self, name: impl Into<String>) {
        self.workbook_code_name = Some(name.into());
    }
    /// Bind the worksheet or chart sheet to its VBA document module.
    pub fn set_sheet_code_name(&mut self, sheet: usize, name: impl Into<String>) {
        self.sheets.entry(sheet).or_default().code_name = Some(name.into());
    }
    /// Append a drawing object in stacking order.
    pub fn add_drawing(&mut self, sheet: usize, drawing: Drawing) {
        self.sheets.entry(sheet).or_default().drawings.push(drawing);
    }
    /// The visual rules of a sheet in priority order: the number of classic
    /// rules before each one, its ranges, the rule and whether it stops.
    pub fn visual_rules(
        &self,
        sheet: usize,
    ) -> impl Iterator<Item = (usize, &[Range], &VisualRule, bool)> {
        self.sheets
            .get(&sheet)
            .into_iter()
            .flat_map(|objects| &objects.visuals)
            .flat_map(|(at, formats)| formats.iter().map(move |format| (*at, format)))
            .map(|(at, format)| {
                (
                    at,
                    format.ranges.as_slice(),
                    &format.rule,
                    format.stop_if_true,
                )
            })
    }
    /// Insert a visual rule after the specified number of classic rules.
    /// Visual rules at the same position retain insertion order.
    pub fn add_visual_rule(
        &mut self,
        sheet: usize,
        preceding_classic: usize,
        ranges: Vec<Range>,
        rule: VisualRule,
        stop_if_true: bool,
    ) {
        self.sheets
            .entry(sheet)
            .or_default()
            .visuals
            .entry(preceding_classic)
            .or_default()
            .push(VisualFormat {
                ranges,
                rule,
                stop_if_true,
            });
    }
}
