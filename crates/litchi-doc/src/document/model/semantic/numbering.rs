use super::prelude::*;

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
                    pap.runs()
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
        if !pap.runs().iter().any(|run| {
            resolver.may_repair(&run.properties)
                || run
                    .properties
                    .table_properties
                    .as_ref()
                    .is_some_and(|table| table.table_style_index.is_some())
        }) {
            return None;
        }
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
