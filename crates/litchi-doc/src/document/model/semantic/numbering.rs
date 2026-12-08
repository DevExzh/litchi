use super::prelude::*;
use std::collections::HashSet;

#[cfg(test)]
std::thread_local! {
    static LIST_REPORT_PASSES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

impl Document {
    // ──────────────────────────────────────────────────────────────────
    // Numbering / Lists
    // ──────────────────────────────────────────────────────────────────

    /// Get the list tables (list definitions and overrides).
    ///
    /// Use this to look up list formatting for individual paragraphs
    /// via their `list_format_override` and `list_level` properties.
    ///
    /// # Example
    ///
    /// ```rust,ignore
    /// if let Some(tables) = doc.list_tables() {
    ///     for para in doc.paragraphs()? {
    ///         if let Some(info) = doc.paragraph_list_info(&para) {
    ///             println!("Level {}: {:?}", info.level, info.number_format);
    ///         }
    ///     }
    /// }
    /// ```
    #[must_use]
    pub fn list_tables(&self) -> Option<&ListTables> {
        self.0.list_tables.as_ref()
    }

    /// Resolve a non-empty `LISTNUM` name by zero-based `PlfLst` definition index.
    ///
    /// Entries beyond the list-definition array are ignored as required by `[MS-DOC]`.
    #[must_use]
    pub fn list_name_for_definition_index(&self, index: usize) -> Option<&str> {
        let definition_count = self.0.list_tables.as_ref()?.structures().len();
        if index >= definition_count {
            return None;
        }
        self.0.list_names.as_ref()?.name(index)
    }

    /// Get list/numbering information for a specific paragraph.
    ///
    /// Returns `Some(ListLevel)` if the paragraph is part of a list,
    /// `None` otherwise. Any `LFOLVL` start-at or formatting overrides
    /// attached to the paragraph's LFO are applied to the result.
    #[must_use]
    pub fn paragraph_list_info(
        &self,
        paragraph: &Paragraph,
    ) -> Option<crate::parts::numbering::ListLevel> {
        let binding = self.paragraph_list_binding(paragraph)?;
        let mut level = binding.effective_level().clone();
        level.start_at = binding.effective_start_at();
        Some(level)
    }

    /// Resolve typed list metadata for a paragraph without cloning list data.
    ///
    /// The returned binding exposes the selected `LSTF`, `LFO`, base `LVL`,
    /// optional `LFOLVL`, effective formatting, start value, and the
    /// preserve-indents bit encoded by a negative `sprmPIlfo`.
    #[must_use]
    pub fn paragraph_list_binding(
        &self,
        paragraph: &Paragraph,
    ) -> Option<ParagraphListBinding<'_>> {
        let properties = paragraph.properties();
        let signed_lfo = properties.list_format_override?;
        let level = properties.list_level.unwrap_or(0);
        self.0
            .list_tables
            .as_ref()?
            .bind_paragraph(signed_lfo, level)
    }

    /// A resolver for the labels Word displays in front of list paragraphs,
    /// with one counter set per story.
    ///
    /// Feed it every paragraph of [`Self::paragraphs`] in order; see
    /// [`ListLabelResolver`] for the numbering rules.
    #[must_use]
    pub fn list_label_resolver(&self) -> ListLabelResolver<'_> {
        self.resolver_with_coverage(self.numbering_resolver())
    }

    fn numbering_resolver(&self) -> ListLabelResolver<'_> {
        let stories = self
            .0
            .fib
            .get_all_subdoc_ranges()
            .into_iter()
            .map(|(_, start, end)| (start, end))
            .collect();
        if self.0.word_version.is_some() {
            ListLabelResolver::legacy(stories, self.sections())
        } else {
            ListLabelResolver::new(self.0.list_tables.as_ref(), stories)
        }
    }

    fn resolver_with_coverage<'a>(
        &'a self,
        resolver: ListLabelResolver<'a>,
    ) -> ListLabelResolver<'a> {
        let with_context = |resolver: ListLabelResolver<'a>| {
            resolver.with_document_context(
                &self.0.text_extractor,
                self.0.pap_bin_table.as_ref(),
                self.stylesheet(),
            )
        };
        let mut resolver = with_context(resolver);
        if self.0.word_version.is_some() {
            let descriptors = self.0.later_list_descriptors.get_or_init(|| {
                if self.0.pap_bin_table.as_ref().is_some_and(|pap| {
                    pap.stored_runs()
                        .iter()
                        .any(|run| resolver.may_repair(&run.properties))
                }) {
                    with_context(self.numbering_resolver()).discover_later_descriptors(self)
                } else {
                    Default::default()
                }
            });
            resolver.use_later_descriptors(descriptors);
        }
        resolver
    }

    // A paragraph's effective numbering can depend on an earlier paragraph
    // or a conditional table style. Use the same story-order resolution as
    // the projection. A document with no candidate only needs its open report.
    pub(super) fn list_repair_report(&self) -> Option<crate::ToleranceReport> {
        let pap = self.0.pap_bin_table.as_ref()?;
        let resolver = self.numbering_resolver();
        let mut checked_styles = HashSet::new();
        if !pap.stored_runs().iter().any(|run| {
            if resolver.may_repair(&run.properties) {
                return true;
            }
            let table_style = run
                .properties
                .table_properties
                .as_ref()
                .and_then(|table| table.table_style_index);
            table_style.is_some_and(|index| {
                checked_styles.insert(index)
                    && self
                        .stylesheet()
                        .is_some_and(|sheet| table_style_has_numbering(sheet, index))
            })
        }) {
            return None;
        }
        #[cfg(test)]
        LIST_REPORT_PASSES.with(|count| count.set(count.get() + 1));
        let mut resolver = self.resolver_with_coverage(resolver);
        for paragraph in self.paragraphs_iter().flatten() {
            let _ = resolver.resolve(&paragraph);
        }
        self.with_list_repairs(&resolver.repairs)
    }

    pub(super) fn with_list_repairs(
        &self,
        repairs: &crate::ToleranceReport,
    ) -> Option<crate::ToleranceReport> {
        if repairs.is_clean() {
            return None;
        }
        let mut report = self.0.tolerance.clone();
        report.append(repairs);
        Some(report)
    }
}

// Conditional cell properties are applied after the PAPX runs were read.
// Inspect the referenced style and its ancestors once, including its CNFs.
fn table_style_has_numbering(sheet: &StyleSheet, index: u16) -> bool {
    let Ok((_, pap, _)) = sheet.resolve_table_text_properties(index) else {
        return false;
    };
    let has_numbering = |p: &crate::parts::pap::ParagraphProperties| {
        p.list_format_override.is_some() || p.list_level.is_some()
    };
    has_numbering(&pap)
        || pap
            .conditional_formats
            .iter()
            .any(|cnf| has_numbering(&cnf.properties))
}

#[cfg(test)]
mod tests {
    use super::LIST_REPORT_PASSES;
    use crate::parts::tap::{TableLook, TableLookFlags, TableStyleCondition};
    use crate::sprm_operations::{SPRM_P_CNF, SPRM_P_F_KEEP, SPRM_P_ILFO};
    use crate::writer::{TableCell, TableRow, stylesheet::StyleDefinition};
    use crate::{Builder, Defect, ListLabelDefect, Package, StyleKind};

    fn styled_table(numbered: bool) -> Vec<u8> {
        let mut builder = Builder::new();
        let mut conditional = SPRM_P_CNF.to_le_bytes().to_vec();
        conditional.push(6);
        conditional.extend(TableStyleCondition::HeaderRow.code().to_le_bytes());
        conditional.extend(SPRM_P_ILFO.to_le_bytes());
        conditional.extend(7u16.to_le_bytes());
        let style = |name, pap| {
            StyleDefinition::new(StyleKind::Table, name).with_property_sets(vec![
                Vec::new(),
                pap,
                Vec::new(),
            ])
        };
        let list = builder
            .add_style(style("Numbered header", conditional))
            .unwrap();
        let plain = builder
            .add_style(style(
                "Plain grid",
                [SPRM_P_F_KEEP.to_le_bytes().as_slice(), &[1]].concat(),
            ))
            .unwrap();
        let derived = builder
            .add_style(
                StyleDefinition::new(StyleKind::Table, "Grid").with_base_style(if numbered {
                    list
                } else {
                    plain
                }),
            )
            .unwrap();
        let table = builder.add_table(1, 1).unwrap();
        builder.set_table_cell_text(table, 0, 0, "Item").unwrap();
        builder
            .set_table_row_formatting(
                table,
                0,
                TableRow {
                    table_style_index: Some(derived),
                    table_look: Some(TableLook {
                        autoformat_index: -1,
                        flags: TableLookFlags::HEADER_ROW,
                    }),
                    cells: vec![TableCell::default()],
                    ..Default::default()
                },
            )
            .unwrap();
        builder.build().unwrap().to_bytes().unwrap()
    }

    #[test]
    fn only_a_referenced_numbering_style_needs_a_label_report_pass() {
        for numbered in [false, true] {
            let bytes = styled_table(numbered);
            let doc = Package::from_bytes(&bytes).unwrap().document();
            LIST_REPORT_PASSES.with(|count| count.set(0));
            let report = doc.tolerance_report();
            assert_eq!(
                LIST_REPORT_PASSES.with(std::cell::Cell::get),
                usize::from(numbered)
            );
            assert_eq!(
                report
                    .defects()
                    .iter()
                    .any(|entry| entry.defect
                        == Defect::ListLabel(ListLabelDefect::MissingDefinition)),
                numbered
            );

            let projected = Package::from_bytes(&bytes).unwrap().document();
            projected.elements_with_list_labels().unwrap();
            assert_eq!(report, projected.tolerance_report());
        }
    }
}
