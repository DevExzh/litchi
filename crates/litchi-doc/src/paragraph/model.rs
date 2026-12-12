/// Paragraph and Run semantic models for legacy Word documents.
use crate::cp_range::CpRange;
use crate::package::Result;
use crate::parts::chp::{
    CharacterProperties, FormatChecks, RunSources, UnderlineStyle, VerticalPosition,
};
use crate::parts::numbering::{ListLabel, ListLabelError};
use crate::parts::revisions::RevisionAuthorTable;
use crate::revision::{
    DisplayFieldRevisionMark, NumberingRevisionMark, RevisionKind, RevisionMark, RevisionReason,
    decode_dttm,
};
use std::borrow::Cow;
use std::sync::Arc;

/// The text `text`, stored with `properties`, as Word displays it.
///
/// A special character (`fSpec`) stores a placeholder: a symbol run
/// (`sprmCSymbol`) shows its symbol's character for each placeholder
/// character, and the current page number (0x00) shows nothing, since its
/// number depends on the page. Word's break characters use their plain-text separators.
pub(crate) fn displayed<'a>(text: &'a str, properties: &CharacterProperties) -> Cow<'a, str> {
    if !properties.is_spec {
        return crate::parts::text::display_text_breaks(text);
    }
    if let Some(symbol) = properties.symbol
        && let Some(character) = char::from_u32(u32::from(symbol.character))
    {
        return Cow::Owned(std::iter::repeat_n(character, text.chars().count()).collect());
    }
    if text.contains('\0') {
        return Cow::Owned(
            text.chars()
                .filter(|&c| c != '\0')
                .map(crate::parts::text::display_text_char)
                .collect(),
        );
    }
    crate::parts::text::display_text_breaks(text)
}

/// A paragraph in a Word document.
///
/// Represents a paragraph in the binary DOC format.
///
/// # Example
///
/// ```rust,ignore
/// for para in document.paragraphs()? {
///     println!("Paragraph text: {}", para.text());
/// }
/// ```
#[derive(Debug, Clone)]
pub struct Paragraph {
    /// The text content of this paragraph
    text: String,
    /// Runs within this paragraph
    runs: Vec<Run>,
    /// Paragraph formatting properties (PAP)
    properties: Arc<crate::parts::pap::ParagraphProperties>,
    list_label: Option<std::result::Result<ListLabel, ListLabelError>>,
    list_label_resolved: bool,
    /// Resolved paragraph-formatting revision metadata.
    formatting_revision: Option<RevisionMark>,
    /// Resolved paragraph numbering revision metadata.
    numbering_revision: Option<NumberingRevisionMark>,
    /// Resolved property revision metadata for a containing table row.
    table_formatting_revision: Option<RevisionMark>,
    /// Where the paragraph sits in the document's CP space, its mark
    /// included; `None` for a paragraph not read from a story's text.
    cp_range: Option<CpRange>,
    /// Whether the last CP of `cp_range` is the paragraph's own mark.
    marked: bool,
}

impl Paragraph {
    /// Create a new Paragraph from text.
    ///
    /// # Arguments
    ///
    /// * `text` - The text content (may be empty if runs will be set separately)
    ///
    /// # Note
    ///
    /// Following Apache POI's design: when creating paragraphs with explicit runs,
    /// pass empty string here and set runs separately to avoid text duplication.
    pub(crate) fn new(text: String) -> Self {
        // Only create default run if text is non-empty
        let runs = if text.is_empty() {
            Vec::new()
        } else {
            vec![Run::new(text.clone(), CharacterProperties::default())]
        };

        Self {
            text,
            runs,
            properties: Arc::default(),
            formatting_revision: None,
            numbering_revision: None,
            list_label: None,
            list_label_resolved: false,
            table_formatting_revision: None,
            cp_range: None,
            marked: false,
        }
    }

    /// Create a new Paragraph with runs.
    ///
    /// # Arguments
    ///
    /// * `runs` - The runs within this paragraph
    #[allow(
        unused,
        reason = "parsed DOC metadata is retained for format completeness and future round-trip support"
    )]
    pub(crate) fn with_runs(runs: Vec<Run>) -> Self {
        let text = runs.iter().map(|r| r.text.as_str()).collect::<String>();
        Self {
            text,
            runs,
            properties: Arc::default(),
            formatting_revision: None,
            numbering_revision: None,
            list_label: None,
            list_label_resolved: false,
            table_formatting_revision: None,
            cp_range: None,
            marked: false,
        }
    }

    /// Create a new Paragraph with text and properties.
    pub(crate) fn with_properties(
        text: String,
        properties: impl Into<Arc<crate::parts::pap::ParagraphProperties>>,
    ) -> Self {
        Self {
            text,
            runs: Vec::new(),
            properties: properties.into(),
            formatting_revision: None,
            numbering_revision: None,
            list_label: None,
            list_label_resolved: false,
            table_formatting_revision: None,
            cp_range: None,
            marked: false,
        }
    }

    /// Get the text content of this paragraph, as stored.
    ///
    /// A special character's stored text is a placeholder: the run's
    /// [`CharacterProperties::is_spec`] flag and its
    /// [`CharacterProperties::symbol`] name what Word displays, and
    /// [`Run::displayed_text`] gives that text.
    ///
    /// # Performance
    ///
    /// Returns a reference to avoid cloning when paragraph has stored text.
    /// If runs are set, returns the stored text which should match run concatenation.
    pub fn text(&self) -> Result<&str> {
        // If we have an explicit text field (for compatibility), use it
        // Otherwise it will be empty and runs contain the actual text
        Ok(&self.text)
    }

    /// Get the runs in this paragraph.
    ///
    /// Each run represents a region of text with uniform formatting.
    pub fn runs(&self) -> Result<Vec<Run>> {
        Ok(self.runs.clone())
    }

    /// Clone the runs with the sequential character formatting used by
    /// inline text exporters. Style-relative edit checks still use the
    /// resolved formatting of the original paragraph.
    #[must_use]
    pub fn inline_runs(&self) -> Vec<Run> {
        let mut runs = self.runs.clone();
        for run in &mut runs {
            if let Some(inline) = run.inline.take() {
                run.properties = inline;
            }
        }
        runs
    }

    /// Borrow the paragraph's runs in document order.
    pub fn iter_runs(&self) -> std::slice::Iter<'_, Run> {
        self.runs.iter()
    }

    /// Set the runs for this paragraph (internal use).
    pub(crate) fn set_runs(&mut self, runs: Vec<Run>) {
        self.text.clear();
        self.text
            .reserve(runs.iter().map(|run| run.text.len()).sum());
        for run in &runs {
            self.text.push_str(&run.text);
        }
        self.runs = runs;
    }

    /// Set the paragraph properties (internal use).
    #[cfg(test)]
    pub(crate) fn set_properties(&mut self, properties: crate::parts::pap::ParagraphProperties) {
        self.properties = properties.into();
    }

    /// Get the paragraph properties.
    #[must_use]
    pub fn properties(&self) -> &crate::parts::pap::ParagraphProperties {
        &self.properties
    }

    /// The label computed by [`Document::elements_with_list_labels`], or the
    /// reason it could not be resolved. This includes paragraphs in table cells.
    /// Plain paragraphs and paragraphs read without that projection return `None`.
    ///
    /// [`Document::elements_with_list_labels`]: crate::Document::elements_with_list_labels
    #[must_use]
    pub fn list_label(&self) -> Option<&std::result::Result<ListLabel, ListLabelError>> {
        self.list_label.as_ref()
    }

    /// Whether this paragraph could have a list label that needs the
    /// surrounding document's numbering rules and counters. Paragraphs from
    /// [`crate::Document::elements_with_list_labels`] have already been resolved.
    #[must_use]
    pub fn needs_list_label_context(&self) -> bool {
        if self.list_label_resolved {
            return false;
        }
        let p = self.properties();
        let legacy = &p.legacy_numbering;
        matches!(
            legacy
                .word2_sequence_number
                .or(legacy.level)
                .or(legacy.style_level),
            Some(1..=11)
        ) || (p.list_level != Some(12)
            && p.list_format_override
                .is_some_and(|lfo| !matches!(lfo, 0 | -2047)))
    }

    pub(crate) fn set_list_label(
        &mut self,
        label: Option<std::result::Result<ListLabel, ListLabelError>>,
    ) {
        self.list_label = label;
        self.list_label_resolved = true;
    }

    /// The paragraph's character positions, its paragraph or cell mark
    /// included.
    ///
    /// Consecutive paragraphs of a story tile it: each starts where the
    /// previous one ends. The last paragraph of a story that ends without a
    /// mark ends with the story. `None` for a paragraph not read from a
    /// story's text, such as the empty paragraph of a row that holds only a
    /// row-end mark.
    #[must_use]
    pub fn cp_range(&self) -> Option<CpRange> {
        self.cp_range
    }

    /// The character positions of the paragraph's text: [`Self::cp_range`]
    /// without the paragraph's own mark.
    #[must_use]
    pub fn content_cp_range(&self) -> Option<CpRange> {
        self.cp_range.map(|range| {
            if self.marked && !range.is_empty() {
                CpRange {
                    start: range.start,
                    end: range.end - 1,
                }
            } else {
                range
            }
        })
    }

    /// Record where the paragraph was read from (internal use).
    pub(crate) fn set_cp_range(&mut self, range: Option<CpRange>, marked: bool) {
        self.cp_range = range;
        self.marked = marked && range.is_some();
    }

    /// Tracked paragraph-formatting revision metadata.
    #[must_use]
    pub fn formatting_revision(&self) -> Option<&RevisionMark> {
        self.formatting_revision.as_ref()
    }

    /// Numbering revision metadata for this paragraph.
    #[must_use]
    pub fn numbering_revision(&self) -> Option<&NumberingRevisionMark> {
        self.numbering_revision.as_ref()
    }

    /// Whether a numbered list was applied after the previous revision.
    #[must_use]
    pub fn numbering_revision_list_applied(&self) -> Option<bool> {
        self.properties.numbering_revision_list_applied
    }

    pub(crate) fn table_formatting_revision(&self) -> Option<&RevisionMark> {
        self.table_formatting_revision.as_ref()
    }

    pub(crate) fn resolve_revision(&mut self, authors: &RevisionAuthorTable) -> Result<()> {
        if self.properties.has_formatting_revision == Some(true) {
            let author_index = self
                .properties
                .formatting_revision_author_index
                .unwrap_or(0);
            let author = authors.get(author_index).unwrap_or_default();
            self.formatting_revision = Some(RevisionMark {
                kind: RevisionKind::Formatting,
                author_index,
                author: author.to_string(),
                timestamp: self
                    .properties
                    .formatting_revision_timestamp
                    .map(decode_dttm)
                    .transpose()?
                    .flatten(),
                revision_id: None,
                reason: None,
                revision_save_id: None,
            });
        }
        if let Some(revision) = &self.properties.numbering_revision {
            let author = authors.get(revision.author_index).unwrap_or_default();
            self.numbering_revision = Some(NumberingRevisionMark {
                was_numbered: revision.was_numbered,
                author_index: revision.author_index,
                author: author.to_string(),
                timestamp: decode_dttm(revision.timestamp)?,
                placeholder_positions: revision.placeholder_positions,
                number_formats: revision.number_formats,
                numbers: revision.numbers,
                format_string: revision.format_string.clone(),
            });
        }
        if self.properties.has_table_formatting_revision == Some(true) {
            let author_index = self
                .properties
                .table_formatting_revision_author_index
                .unwrap_or(0);
            let author = authors.get(author_index).unwrap_or_default();
            self.table_formatting_revision = Some(RevisionMark {
                kind: RevisionKind::Formatting,
                author_index,
                author: author.to_string(),
                timestamp: self
                    .properties
                    .table_formatting_revision_timestamp
                    .map(decode_dttm)
                    .transpose()?
                    .flatten(),
                revision_id: None,
                reason: None,
                revision_save_id: None,
            });
        }
        Ok(())
    }

    /// The LaTeX of every embedded MTEF equation in this paragraph, in run
    /// order.
    ///
    /// Equations are read with the `equation` feature; without it the list
    /// is empty.
    ///
    /// # Example
    ///
    /// ```rust,ignore
    /// for para in document.paragraphs()? {
    ///     for latex in para.equations_as_latex()? {
    ///         println!("Equation: {latex}");
    ///     }
    /// }
    /// ```
    pub fn equations_as_latex(&self) -> Result<Vec<String>> {
        let mut equations = Vec::new();
        for run in &self.runs {
            if let Some(latex) = run.equation_as_latex()? {
                equations.push(latex);
            }
        }
        Ok(equations)
    }

    /// Whether any run of this paragraph shows an embedded MTEF equation.
    #[must_use]
    pub fn has_equations(&self) -> bool {
        self.runs.iter().any(Run::has_mtef_equation)
    }
}

/// A run within a paragraph.
///
/// Represents a region of text with a single set of formatting properties
/// in the binary DOC format.
///
/// # Example
///
/// ```rust,ignore
/// for run in paragraph.runs()? {
///     println!("Run text: {}", run.text()?);
///     println!("Bold: {:?}", run.bold());
///
///     // Check for embedded MTEF equations
///     if let Some(latex) = run.mtef_equation_latex() {
///         println!("Equation: {latex}");
///     }
///
///     // Check for embedded images
///     if let Some(img) = run.image() {
///         println!("Image at offset: {}", img.pic_offset());
///     }
/// }
/// ```
#[derive(Debug, Clone)]
pub struct Run {
    /// The text content of this run
    text: String,
    /// Character formatting properties
    properties: Arc<CharacterProperties>,
    pub(crate) source: RunSources,
    pub(crate) inline: Option<Arc<CharacterProperties>>,
    /// The LaTeX of the embedded MTEF equation this run shows.
    mtef_equation_latex: Option<Arc<str>>,
    /// Embedded image (metadata only, data loaded lazily via `Document::image_data`)
    image: Option<crate::image::Image>,
    /// Resolved insertion revision metadata.
    insertion_revision: Option<RevisionMark>,
    /// Resolved deletion revision metadata.
    deletion_revision: Option<RevisionMark>,
    /// Resolved character-formatting revision metadata.
    formatting_revision: Option<RevisionMark>,
    /// Resolved LISTNUM display-field revision metadata.
    display_field_revision: Option<DisplayFieldRevisionMark>,
    /// Where the run's text sits in the document's CP space.
    cp_range: Option<CpRange>,
}

impl Run {
    /// Create a new Run from text with character properties.
    pub(crate) fn new(text: String, properties: impl Into<Arc<CharacterProperties>>) -> Self {
        Self {
            text,
            properties: properties.into(),
            source: RunSources::default(),
            inline: None,
            mtef_equation_latex: None,
            image: None,
            insertion_revision: None,
            deletion_revision: None,
            formatting_revision: None,
            display_field_revision: None,
            cp_range: None,
        }
    }

    /// Create a new Run that shows an embedded MTEF equation.
    pub(crate) fn with_mtef_equation(
        text: String,
        properties: impl Into<Arc<CharacterProperties>>,
        latex: Arc<str>,
    ) -> Self {
        Self {
            text,
            properties: properties.into(),
            source: RunSources::default(),
            inline: None,
            mtef_equation_latex: Some(latex),
            image: None,
            insertion_revision: None,
            deletion_revision: None,
            formatting_revision: None,
            display_field_revision: None,
            cp_range: None,
        }
    }

    /// Create a new Run with an embedded image.
    pub(crate) fn with_image(
        text: String,
        properties: impl Into<Arc<CharacterProperties>>,
        image: crate::image::Image,
    ) -> Self {
        Self {
            text,
            properties: properties.into(),
            source: RunSources::default(),
            inline: None,
            mtef_equation_latex: None,
            image: Some(image),
            insertion_revision: None,
            deletion_revision: None,
            formatting_revision: None,
            display_field_revision: None,
            cp_range: None,
        }
    }

    /// Get the text content of this run, as stored.
    ///
    /// A special character's stored text is a placeholder; the run's
    /// [`CharacterProperties::is_spec`] flag and its
    /// [`CharacterProperties::symbol`] name what Word displays, and
    /// [`Self::displayed_text`] gives that text.
    pub fn text(&self) -> Result<&str> {
        Ok(&self.text)
    }

    /// The text this run displays: its stored text, except that a symbol
    /// (`sprmCSymbol`) shows its symbol's character, a private-use character
    /// of its symbol font, for each placeholder, and the current page number
    /// special character (0x00) shows nothing. Manual, page and column breaks appear as LF.
    #[must_use]
    pub fn displayed_text(&self) -> Cow<'_, str> {
        displayed(&self.text, &self.properties)
    }

    /// The run's character positions.
    ///
    /// A run is a merge of adjacent character-property runs with equal
    /// properties, so its range runs from the first merged run's start to
    /// the last one's end; it never holds the paragraph's mark. `None` for a
    /// run not read from a story's text.
    #[must_use]
    pub fn cp_range(&self) -> Option<CpRange> {
        self.cp_range
    }

    /// Record where the run was read from (internal use).
    pub(crate) fn set_cp_range(&mut self, range: CpRange) {
        self.cp_range = Some(range);
    }

    /// Check if this run is bold.
    ///
    /// Returns `Some(true)` if bold is enabled,
    /// `Some(false)` if explicitly disabled,
    /// `None` if not specified (inherits from style).
    #[must_use]
    pub fn bold(&self) -> Option<bool> {
        self.properties.is_bold
    }

    /// Check if this run is italic.
    ///
    /// Returns `Some(true)` if italic is enabled,
    /// `Some(false)` if explicitly disabled,
    /// `None` if not specified (inherits from style).
    #[must_use]
    pub fn italic(&self) -> Option<bool> {
        self.properties.is_italic
    }

    /// Check if this run is underlined.
    ///
    /// Returns `Some(true)` if underline is present,
    /// `None` if not specified.
    #[must_use]
    pub fn underline(&self) -> Option<bool> {
        match self.properties.underline {
            UnderlineStyle::None => None,
            _ => Some(true),
        }
    }

    /// Get the underline style for this run.
    ///
    /// Returns the specific underline style if applied.
    #[must_use]
    pub fn underline_style(&self) -> UnderlineStyle {
        self.properties.underline
    }

    /// Check if this run is strikethrough.
    #[must_use]
    pub fn strikethrough(&self) -> Option<bool> {
        self.properties.is_strikethrough
    }

    /// Get the font size for this run in half-points.
    ///
    /// Returns the size if specified, None if inherited.
    /// Note: DOC format stores font size in half-points (e.g., 24 = 12pt).
    #[must_use]
    pub fn font_size(&self) -> Option<u16> {
        self.properties.font_size
    }

    /// The index of the run's font for ASCII text (`sprmCRgFtc0`) in the
    /// document's font table, after style inheritance; `None` when nothing
    /// sets it. [`crate::Document::font_name`] maps it to a name; the East
    /// Asian, other and complex-script indexes are in [`Self::properties`].
    #[must_use]
    pub fn font_index(&self) -> Option<u16> {
        self.properties.font_index
    }

    /// Get the text color as RGB tuple.
    #[must_use]
    pub fn color(&self) -> Option<(u8, u8, u8)> {
        self.properties.color
    }

    /// Check if text is superscript.
    #[must_use]
    pub fn is_superscript(&self) -> bool {
        self.properties.vertical_position == VerticalPosition::Superscript
    }

    /// Check if text is subscript.
    #[must_use]
    pub fn is_subscript(&self) -> bool {
        self.properties.vertical_position == VerticalPosition::Subscript
    }

    /// Check if text is in small caps.
    #[must_use]
    pub fn small_caps(&self) -> Option<bool> {
        self.properties.is_small_caps
    }

    /// Check if text is in all caps.
    #[must_use]
    pub fn all_caps(&self) -> Option<bool> {
        self.properties.is_all_caps
    }

    /// Get the character properties for this run.
    ///
    /// Provides access to all formatting properties.
    #[must_use]
    pub fn properties(&self) -> &CharacterProperties {
        &self.properties
    }

    /// Whether direct formatting must account for ordered modifiers such as a reset.
    #[must_use]
    pub fn requires_ordered_format_check(&self) -> bool {
        !self.source.checks().is_empty()
    }

    /// The properties whose stored modifiers can invalidate a matching value.
    #[must_use]
    pub fn ordered_format_checks(&self) -> FormatChecks {
        self.source.checks()
    }

    /// Whether both Word and LibreOffice resolve a Boolean character
    /// property to `value` throughout the run. Accepts a single bold, italic,
    /// hidden or double-strike flag. Unknown operands cannot prove a match.
    #[must_use]
    pub fn has_toggle_value(&self, property: FormatChecks, value: bool) -> bool {
        self.source
            .spans()
            .iter()
            .all(|span| span.toggles.matches(property, value))
    }

    /// Direct toggles whose original operand cannot be represented by a
    /// simple on/off value in a reversible formatting change.
    #[must_use]
    pub fn relative_toggles(&self) -> FormatChecks {
        self.source
            .spans()
            .iter()
            .fold(FormatChecks::empty(), |flags, span| flags | span.relative)
    }

    /// Whether a legacy relative size leaves the displayed font size
    /// uncertain. In that case `font_size` retains the last known size.
    #[must_use]
    pub fn has_unresolved_font_size(&self) -> bool {
        self.source.spans().iter().any(|span| span.unresolved_size)
    }

    /// Whether the stored order must be checked for this run's size.
    #[must_use]
    pub fn requires_ordered_size_check(&self) -> bool {
        self.source.checks().contains(FormatChecks::SIZE)
    }

    /// Whether the stored underline matches this style exactly, including
    /// when the public style is an approximation of a richer Word pattern.
    #[must_use]
    pub fn has_underline_style(&self, style: UnderlineStyle) -> bool {
        self.source
            .spans()
            .iter()
            .all(|span| span.unmodeled_underline.is_none())
            && self.properties.underline == style
    }

    /// Whether the effective complex-script language uses the obsolete 0x4A5F spelling.
    #[must_use]
    pub fn has_legacy_complex_script_language(&self) -> bool {
        self.source
            .spans()
            .iter()
            .any(|span| span.legacy_complex_script_language)
    }

    /// Insertion revision metadata for this run.
    #[must_use]
    pub fn insertion_revision(&self) -> Option<&RevisionMark> {
        self.insertion_revision.as_ref()
    }

    /// Deletion revision metadata for this run.
    #[must_use]
    pub fn deletion_revision(&self) -> Option<&RevisionMark> {
        self.deletion_revision.as_ref()
    }

    /// Character-formatting revision metadata for this run.
    #[must_use]
    pub fn formatting_revision(&self) -> Option<&RevisionMark> {
        self.formatting_revision.as_ref()
    }

    /// Revision metadata for a LISTNUM display-field result.
    #[must_use]
    pub fn display_field_revision(&self) -> Option<&DisplayFieldRevisionMark> {
        self.display_field_revision.as_ref()
    }

    pub(crate) fn resolve_revisions(&mut self, authors: &RevisionAuthorTable) -> Result<()> {
        if self.properties.is_revision_inserted == Some(true) {
            self.insertion_revision = Some(Self::revision_mark(
                RevisionKind::Insertion,
                self.properties.revision_author_index.unwrap_or(0),
                self.properties.revision_timestamp,
                self.properties.revision_id,
                self.properties.insertion_revision_save_id,
                authors,
            )?);
        }
        if self.properties.is_revision_deleted == Some(true) {
            self.deletion_revision = Some(Self::revision_mark(
                RevisionKind::Deletion,
                self.properties.deletion_author_index.unwrap_or(0),
                self.properties.deletion_timestamp,
                self.properties.deletion_revision_id,
                self.properties.deletion_revision_save_id,
                authors,
            )?);
        }
        if self.properties.has_formatting_revision == Some(true) {
            self.formatting_revision = Some(Self::revision_mark(
                RevisionKind::Formatting,
                self.properties
                    .formatting_revision_author_index
                    .unwrap_or(0),
                self.properties.formatting_revision_timestamp,
                self.properties.revision_id,
                self.properties.formatting_revision_save_id,
                authors,
            )?);
        }
        if let Some(revision) = &self.properties.display_field_revision
            && revision.active
        {
            let author = authors.get(revision.author_index).unwrap_or_default();
            self.display_field_revision = Some(DisplayFieldRevisionMark {
                author_index: revision.author_index,
                author: author.to_string(),
                timestamp: decode_dttm(revision.timestamp)?,
                previous_result: revision.previous_result.clone(),
            });
        }
        Ok(())
    }

    fn revision_mark(
        kind: RevisionKind,
        author_index: u16,
        packed_timestamp: Option<u32>,
        revision_id: Option<u16>,
        revision_save_id: Option<u32>,
        authors: &RevisionAuthorTable,
    ) -> Result<RevisionMark> {
        let author = authors.get(author_index).unwrap_or_default();
        Ok(RevisionMark {
            kind,
            author_index,
            author: author.to_string(),
            timestamp: packed_timestamp.map(decode_dttm).transpose()?.flatten(),
            reason: revision_id.and_then(RevisionReason::from_raw),
            revision_id,
            revision_save_id,
        })
    }

    /// Whether this run shows an embedded MTEF equation.
    ///
    /// A run shows an equation when its picture location names an
    /// `ObjectPool` equation object whose MTEF data decoded. Equations are
    /// read with the `equation` feature; without it no run shows one.
    #[must_use]
    pub fn has_mtef_equation(&self) -> bool {
        self.mtef_equation_latex.is_some()
    }

    /// The LaTeX of the embedded MTEF equation this run shows.
    #[must_use]
    pub fn mtef_equation_latex(&self) -> Option<&str> {
        self.mtef_equation_latex.as_deref()
    }

    /// Replace or remove the LaTeX of the equation this run shows.
    pub fn mtef_equation_latex_mut(&mut self) -> &mut Option<Arc<str>> {
        &mut self.mtef_equation_latex
    }

    /// The LaTeX of the embedded MTEF equation this run shows, owned.
    ///
    /// # Example
    ///
    /// ```rust,ignore
    /// for run in paragraph.runs()? {
    ///     if let Some(latex) = run.equation_as_latex()? {
    ///         println!("Equation: {latex}");
    ///     }
    /// }
    /// ```
    pub fn equation_as_latex(&self) -> Result<Option<String>> {
        Ok(self.mtef_equation_latex.as_deref().map(str::to_owned))
    }

    /// Check if this run is an OLE2 embedded object (like an equation or image).
    #[must_use]
    pub fn is_ole_object(&self) -> bool {
        self.properties.is_ole2
    }

    /// Check if this run contains an embedded image.
    #[must_use]
    pub fn has_image(&self) -> bool {
        self.image.is_some()
    }

    /// Get the embedded image if this run contains one.
    ///
    /// Returns the image metadata. Use `Document::image_data()` to get the actual binary data.
    ///
    /// # Example
    ///
    /// ```rust,ignore
    /// if let Some(img) = run.image() {
    ///     let data = doc.image_data(img)?;
    ///     // Process image data...
    /// }
    /// ```
    #[must_use]
    pub fn image(&self) -> Option<&crate::image::Image> {
        self.image.as_ref()
    }
}
