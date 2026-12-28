use super::prelude::*;

impl Document {
    /// Read a layout operand even if an unrelated field or a producer
    /// extension prevents strict validation of the complete DOP.
    #[must_use]
    pub fn layout_value(&self, field: crate::section::LayoutField) -> Option<u16> {
        self.0.layout.get(field)
    }

    /// Whether note numbering and footnote placement apply to the whole
    /// document, as in Word 97 and Word 2000.
    #[must_use]
    pub fn document_wide_notes(&self) -> bool {
        self.fib()
            .table_pointer_count()
            .is_some_and(crate::section::dop::document_notes)
    }

    /// Versioned document and compatibility settings (`Dop`, MS-DOC 2.7.1).
    ///
    /// The base record is validated when this accessor is used. Call
    /// [`DocumentProperties::versioned`] to validate and inspect the exact
    /// Word-version extension, including Word 2007+ equation settings.
    ///
    /// # Errors
    ///
    /// Returns [`PackageError::Corrupted`] when the stored DOP range has a
    /// non-standard size or an invalid common `DopBase` field.
    pub fn document_properties(&self) -> Result<Option<&DocumentProperties>> {
        self.0
            .document_properties
            .as_ref()
            .map(Option::as_ref)
            .map_err(|error| {
                PackageError::Corrupted(format!("invalid document properties: {error}"))
            })
    }

    // ──────────────────────────────────────────────────────────────────
    // Bookmarks
    // ──────────────────────────────────────────────────────────────────

    /// Get all standard bookmarks in start-CP order.
    pub fn bookmarks(&self) -> Result<Vec<Bookmark>> {
        Ok(self.0.bookmarks_table.bookmarks().to_vec())
    }

    /// Strictly access the inert annotation-bookmark tag table
    /// (`SttbfAtnBkmk`, MS-DOC §2.9.277), when present.
    ///
    /// The tags are opaque identities used to associate annotation ranges
    /// with comments. They are not resolved to external data or applied to
    /// host UI state. When the table is independent of ranged-comment
    /// validation, parsing is deferred so malformed optional metadata does not
    /// prevent the document's primary text from opening. Documents with ranged
    /// comments validate this table while constructing the comments facade; the
    /// first deferred error is cached for deterministic repeated access.
    pub fn annotation_bookmarks(
        &self,
    ) -> Result<Option<&crate::parts::annotation_bookmarks::Tags>> {
        match self.0.annotation_bookmarks.get_or_init(|| {
            match &self.0.annotation_bookmarks_source {
                Ok(Some(source)) => crate::parts::annotation_bookmarks::Tags::parse_bytes(
                    source,
                    &self.0.source_limits,
                )
                .map(Some)
                .map_err(|error| crate::package::DeferredError::parse(error.to_string())),
                Ok(None) => Ok(None),
                Err(error) => Err(error.clone()),
            }
        }) {
            Ok(value) => Ok(value.as_ref()),
            Err(error) => Err(PackageError::Deferred(error.clone())),
        }
    }

    /// Legacy smart-tag metadata, when the document contains it.
    ///
    /// Recognition code and download URLs remain inert; this only exposes the
    /// validated ranges, property bags, types, and recognizer states.
    #[must_use]
    pub fn smart_tags(&self) -> Option<&DocumentSmartTags> {
        self.0.smart_tags.as_ref()
    }

    /// Revision-save identifiers assigned in the document (MS-DOC 2.9.203),
    /// when the document carries a `PLRSID` table.
    #[must_use]
    pub fn rsids(&self) -> Option<&DocumentRsids> {
        self.0.rsids.as_ref()
    }

    /// E-mail review threading data parallel to the revision-author table
    /// (MS-DOC 2.9.230), when the document carries an `RmdThreading`.
    ///
    /// The data is inert: message identifiers are exposed verbatim and no
    /// message is ever contacted, opened, or rendered.
    #[must_use]
    pub fn rmd_threading(&self) -> Option<&DocumentRmdThreading> {
        self.0.rmd_threading.as_ref()
    }

    /// Embedded TrueType font descriptions from the `SttbTtmbd` table
    /// (MS-DOC 2.9.296), when the document embeds fonts.
    ///
    /// The metadata is inert: font data stays in the `WordDocument` stream
    /// and is never loaded, installed, or executed.
    #[must_use]
    pub fn embedded_fonts(&self) -> Option<&DocumentEmbeddedFonts> {
        self.0.embedded_fonts.as_ref()
    }

    /// Typed, inert `MsoEnvelopeCLSID` metadata from the table stream
    /// (`fcMsoEnvelope`, `[MS-DOC]` 2.5.8 and `[MS-OSHARED]` 2.3.8).
    ///
    /// Unknown CLSIDs remain bounded opaque payloads. No mail transport,
    /// recipient resolution, attachment activation, or external lookup is
    /// performed.
    #[must_use]
    pub fn envelope(&self) -> Option<&crate::parts::envelope::Envelope> {
        self.0.envelope.as_ref()
    }

    /// `AutoSummary` priority ranges for the main document (MS-DOC 2.8.4),
    /// when the document carries a `PlcfAsumy`.
    #[must_use]
    pub fn auto_summary(&self) -> Option<&DocumentAutoSummary> {
        self.0.auto_summary.as_ref()
    }

    /// The legacy Word routing-slip lifecycle metadata (`RouteSlip`), when
    /// the document carries the optional FIB `fcRouteSlip` range.
    ///
    /// Recipient names and route text remain exact narrow bytes. The route
    /// protection value is descriptive policy metadata; this read facade does
    /// not authenticate callers or execute mail routing.
    pub fn route_slip(&self) -> Result<Option<&crate::parts::route_slip::Metadata>> {
        self.0
            .route_slip
            .as_ref()
            .map(Option::as_ref)
            .map_err(|error| {
                PackageError::Corrupted(format!("invalid route-slip metadata: {error}"))
            })
    }

    /// Word 2003 range-level protection ("editable ranges") metadata, when
    /// the document carries it (MS-DOC 2.9.283 and 2.9.293).
    ///
    /// The metadata is inert: usernames are exposed verbatim, never
    /// authenticated, and no protection policy is enforced.
    #[must_use]
    pub fn protected_ranges(&self) -> Option<&Ranges> {
        self.0.protected_ranges.as_ref()
    }

    /// Format consistency-checker marks, when the document carries them
    /// (MS-DOC 2.9.282 and 2.9.64).
    ///
    /// The data is inert: it records which text regions the checker flagged
    /// and why; no formatting is analyzed or modified.
    #[must_use]
    pub fn format_consistency_marks(&self) -> Option<&DocumentFormatConsistencyMarks> {
        self.0.format_consistency_marks.as_ref()
    }

    /// Word 2003 structured document tag bookmarks, when the document
    /// carries them (MS-DOC 2.9.284 and 2.9.239).
    ///
    /// The data is inert: no XML schema is resolved and no placeholder is
    /// rendered.
    #[must_use]
    pub fn structured_tags(&self) -> Option<&DocumentStructuredTags> {
        self.0.structured_tags.as_ref()
    }

    /// The XML schema definition references of the document (`Hplxsdr`,
    /// MS-DOC 2.9.117), when it carries any.
    ///
    /// The data is inert: schema URIs and name tables are exposed verbatim;
    /// no schema is fetched, resolved, or applied.
    #[must_use]
    pub fn xml_schemas(&self) -> Option<&crate::parts::xml_schemas::Collection> {
        self.0.xml_schemas.as_ref()
    }

    /// The custom XML save transform path (`fcCustomXForm`, MS-DOC 2.5.9):
    /// the XML stylesheet Word applies when saving the document in XML
    /// format, when the document names one.
    ///
    /// The path is inert: it is exposed verbatim and never opened, resolved,
    /// or applied.
    #[must_use]
    pub fn custom_xml_transform_path(&self) -> Option<&str> {
        self.0.custom_xml_transform_path.as_deref()
    }

    /// The OLE controls recorded in the document (`RgxOcxInfo`, MS-DOC
    /// 2.9.229), when it contains any.
    ///
    /// The data is inert: no control is instantiated or activated and no
    /// control code is executed.
    #[must_use]
    pub fn ole_controls(&self) -> Option<&RgxOcxInfo> {
        self.0.ole_controls.as_ref()
    }

    /// The mail-merge data-source state of the document (`Pms` plus the ODSO
    /// property set), when the document carries any (MS-DOC 2.9.205, 2.9.162).
    ///
    /// The state is inert: data-source paths, connection strings, and SQL
    /// queries are stored verbatim, never opened, resolved, contacted, or
    /// executed, and no merge is performed.
    #[must_use]
    pub fn mail_merge(&self) -> Option<&DocumentMailMerge> {
        self.0.mail_merge.as_ref()
    }

    /// The master-document subdocument directory (`PlcfWKB`) and the
    /// referenced-file name table (`SttbFnm`), when the document carries
    /// either (MS-DOC 2.8.34, 2.9.288).
    ///
    /// The metadata is inert: file paths are exposed verbatim and are never
    /// opened, resolved, or followed, and no subdocument content is loaded.
    #[must_use]
    pub fn subdocuments(&self) -> Option<&Collection> {
        self.0.subdocuments.as_ref()
    }

    /// The Word 97 mail-merge state (`Pms`), when the document carries one.
    pub fn mail_merge_state(&self) -> Option<&crate::parts::mail_merge::Pms> {
        self.0
            .mail_merge
            .as_ref()
            .and_then(DocumentMailMerge::state)
    }

    /// The Word 2002+ ODSO mail-merge properties, when the document carries
    /// mail-merge state. Never used to contact a data source.
    pub fn odso_properties(&self) -> Option<&[crate::parts::mail_merge::OdsoProperty]> {
        self.0
            .mail_merge
            .as_ref()
            .map(DocumentMailMerge::odso_properties)
    }

    /// Get author names used by tracked revisions and related annotations.
    #[must_use]
    pub fn revision_authors(&self) -> &[String] {
        self.0.revision_authors.authors()
    }

    /// Tracked text and formatting ranges of the main story, in character
    /// position order. Available on detached read projections.
    pub fn tracked_revisions(&self) -> Result<Vec<crate::Revision>> {
        crate::tracked_revision::read::inventory(
            self.0.chp_bin_table.as_ref(),
            self.0.pap_bin_table.as_ref(),
            self.revision_authors(),
            self,
            &[crate::body_text::Story::Main],
        )
    }

    /// Tracked changes in all stories, ordered by absolute character position.
    /// Main-story revisions retain the ordinals of [`Self::tracked_revisions`].
    ///
    /// # Errors
    ///
    /// Returns an error for invalid revision metadata or an excessive count.
    pub fn all_story_revisions(&self) -> Result<Vec<crate::Revision>> {
        crate::tracked_revision::read::inventory(
            self.0.chp_bin_table.as_ref(),
            self.0.pap_bin_table.as_ref(),
            self.revision_authors(),
            self,
            &crate::body_text::Story::ALL,
        )
    }

    /// The stored text of a revision in this document.
    pub fn revision_text(&self, revision: &crate::Revision) -> &str {
        self.0
            .text_extractor
            .text_at_range(revision.start_cp, revision.end_cp)
    }

    /// Get section property revision marks in document order.
    #[must_use]
    pub fn section_revisions(&self) -> &[crate::revision::SectionRevisionMark] {
        self.0.sections.revisions()
    }

    /// Get sections in main-document character-position order.
    #[must_use]
    pub fn sections(&self) -> &[crate::section::Section] {
        self.0.sections.sections()
    }

    /// Whether the section explicitly sets the left and right page margins.
    /// Word can use one-inch margins when these properties are absent.
    #[must_use]
    pub fn explicit_side_margins(&self, index: usize) -> [bool; 2] {
        self.0
            .sections
            .side_margins
            .get(index)
            .copied()
            .unwrap_or_default()
    }

    /// Top, left, bottom and right page border lines of a zero-based section,
    /// including full RGB colours. Art borders remain on the section model.
    pub fn page_border_lines(
        &self,
        index: usize,
    ) -> Option<&[Option<crate::parts::pap::Border>; 4]> {
        let lines = &self.0.sections.lines;
        Some(&lines[lines.binary_search_by_key(&index, |x| x.0).ok()?].1)
    }

    /// Find the section containing `cp` using half-open section ranges.
    #[must_use]
    pub fn section_at_cp(&self, cp: u32) -> Option<&crate::section::Section> {
        self.0.sections.section_at_cp(cp)
    }
}
