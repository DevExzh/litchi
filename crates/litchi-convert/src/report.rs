//! Fidelity report of one conversion.
//!
//! A conversion records each detected loss of fidelity as a [`Finding`].
//! The default [`Options`] include the output fidelity check.
//! Every construct carried over faithfully is counted per [`Category`].

#[cfg(feature = "sheet")]
mod xlsb;

use serde::Serialize;
use std::collections::BTreeMap;
use std::fmt;

use crate::error::{Error, Result};
use crate::options::{OnLoss, Options};

/// The output of a conversion together with its fidelity report.
#[derive(Debug, Clone)]
pub struct Converted<T> {
    /// The converted document.
    pub output: T,
    /// What was converted, degraded or dropped.
    pub report: Report,
}

impl<T> Converted<T> {
    /// Replaces the output, keeping the report.
    pub fn map<U>(self, map: impl FnOnce(T) -> U) -> Converted<U> {
        Converted {
            output: map(self.output),
            report: self.report,
        }
    }

    /// Replaces the output with a fallible mapping, keeping the report.
    ///
    /// # Errors
    ///
    /// The error of `map`.
    pub fn try_map<U, E>(
        self,
        map: impl FnOnce(T) -> std::result::Result<U, E>,
    ) -> std::result::Result<Converted<U>, E> {
        Ok(Converted {
            output: map(self.output)?,
            report: self.report,
        })
    }
}

/// The content family a finding or a converted count belongs to.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "snake_case")]
pub enum Category {
    // Shared by every family.
    /// Plain text content.
    Text,
    /// Run (character) properties: font, size, weight, colour, effects.
    CharacterFormatting,
    /// Paragraph properties: alignment, indentation, spacing, tabs, borders.
    ParagraphFormatting,
    /// Named styles and the style hierarchy.
    Styles,
    /// Fonts and the font table, including embedded fonts.
    Fonts,
    /// Themes, colour schemes and font schemes.
    Themes,
    /// Hyperlinks.
    Hyperlinks,
    /// Pictures.
    Images,
    /// Drawing shapes, text boxes, groups and connectors.
    Shapes,
    /// Charts.
    Charts,
    /// SmartArt and other diagrams.
    Diagrams,
    /// Equations.
    Equations,
    /// Embedded and linked OLE objects.
    EmbeddedObjects,
    /// ActiveX and form controls.
    Controls,
    /// Comments and annotations.
    Comments,
    /// Document properties and custom properties.
    Metadata,
    /// VBA projects and macro sheets.
    Macros,
    /// Document, workbook, sheet or presentation protection.
    Protection,
    /// Encryption of the package.
    Encryption,
    /// Digital signatures, which a conversion always invalidates.
    DigitalSignatures,
    /// Custom XML parts and data bindings.
    CustomXml,
    /// Revision tracking.
    TrackedChanges,
    /// Ink annotations.
    Ink,
    /// Construct kinds the converter does not classify further.
    Other,

    // Word processing.
    /// List numbering definitions and list membership.
    Numbering,
    /// Tables in a word-processing story.
    Tables,
    /// Section properties: page size, margins, columns, orientation.
    Sections,
    /// Headers and footers.
    HeadersFooters,
    /// Footnotes and endnotes.
    FootnotesEndnotes,
    /// Fields and their results.
    Fields,
    /// Bookmarks.
    Bookmarks,
    /// Content controls (structured document tags).
    ContentControls,
    /// Document settings, compatibility options and view state.
    Settings,

    // Spreadsheets.
    /// Cell values.
    Cells,
    /// Cell formulas, shared and array formulas.
    Formulas,
    /// Number formats.
    NumberFormats,
    /// Cell formats and named cell styles.
    CellStyles,
    /// Merged cell ranges.
    Merges,
    /// Row heights, column widths, hidden and outline state.
    Dimensions,
    /// Defined names.
    DefinedNames,
    /// Conditional formatting.
    ConditionalFormatting,
    /// Data validation.
    DataValidation,
    /// Pivot tables and pivot caches.
    Pivots,
    /// Auto filters and sort state.
    AutoFilters,
    /// Worksheet tables (list objects).
    WorksheetTables,
    /// Sheet views, panes and selections.
    SheetViews,
    /// Page setup, print areas, page breaks and print titles.
    PrintSettings,
    /// External workbook links, DDE and data connections.
    ExternalLinks,
    /// Saved what-if scenarios.
    Scenarios,
    /// Sparklines.
    Sparklines,
    /// Slicers and timelines.
    Slicers,
    /// Chart sheets, dialog sheets and macro sheets as sheet kinds.
    SheetKinds,
    /// Calculation properties and the 1900/1904 date system.
    Calculation,

    // Presentations.
    /// Slide size and orientation.
    SlideSize,
    /// Slide masters and layouts.
    MastersLayouts,
    /// Placeholders and their inheritance.
    Placeholders,
    /// Speaker notes and notes pages.
    SpeakerNotes,
    /// Handout master.
    Handouts,
    /// Slide backgrounds.
    Backgrounds,
    /// Animations and build steps.
    Animations,
    /// Slide transitions.
    Transitions,
    /// Audio and video.
    Media,
    /// Action settings on shapes.
    Actions,
    /// Custom shows and slide sections.
    SlideShows,
}

/// How badly a construct was affected.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[serde(rename_all = "snake_case")]
pub enum Severity {
    /// Carried over approximately: the target holds a nearest equivalent.
    Degraded,
    /// Not carried over at all.
    Dropped,
}

/// The story a word-processing location is in.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "snake_case")]
pub enum Story {
    /// The main document body.
    Main,
    /// A header.
    Header,
    /// A footer.
    Footer,
    /// A footnote.
    Footnote,
    /// An endnote.
    Endnote,
    /// A comment.
    Comment,
    /// A text box.
    TextBox,
}

/// The kind of drawing container a shape sits in.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(tag = "kind", content = "index", rename_all = "snake_case")]
pub enum ShapeContainer {
    /// A word-processing document.
    Document,
    /// A worksheet, by zero-based sheet index.
    Sheet(usize),
    /// A slide, by zero-based slide index.
    Slide(usize),
    /// A slide master, by zero-based master index.
    Master(usize),
    /// A slide layout, by zero-based layout index.
    Layout(usize),
    /// The notes master.
    NotesMaster,
    /// The handout master.
    HandoutMaster,
    /// The notes page of a slide, by zero-based slide index.
    NotesPage(usize),
}

/// Where in the source document a finding was observed.
///
/// Indices are zero-based and count in source document order.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(tag = "kind", rename_all = "snake_case")]
pub enum Location {
    /// The document, workbook or presentation as a whole.
    Document,
    /// A paragraph of a story.
    Paragraph {
        /// The story.
        story: Story,
        /// The paragraph index within the story.
        index: usize,
    },
    /// Consecutive paragraphs in one story with the same loss.
    ParagraphRange {
        /// The affected story.
        story: Story,
        /// Zero-based index of the first paragraph.
        first: usize,
        /// Number of affected paragraphs, including the first.
        count: usize,
    },
    /// A table of the main story.
    Table {
        /// The table index.
        index: usize,
    },
    /// A table cell.
    TableCell {
        /// The table index.
        table: usize,
        /// The row index.
        row: usize,
        /// The column index.
        column: usize,
    },
    /// A section.
    Section {
        /// The section index.
        index: usize,
    },
    /// A footnote, endnote or comment, by index within its story kind.
    Note {
        /// The story kind.
        story: Story,
        /// The index within that story kind.
        index: usize,
    },
    /// Source records grouped by translation decision in a BIFF4/5 workbook.
    BiffRecords {
        /// First byte offset in the worksheet file or BIFF5 workbook stream.
        offset: usize,
        /// The BIFF record number, when identifiable.
        record_type: Option<u16>,
        /// Number of occurrences of this decision.
        count: u32,
        /// The source grammar's description of the decision.
        description: &'static str,
    },
    /// A worksheet.
    Sheet {
        /// The sheet index.
        sheet: usize,
    },
    /// A worksheet cell.
    Cell {
        /// The sheet index.
        sheet: usize,
        /// The zero-based row.
        row: u32,
        /// The zero-based column.
        column: u32,
    },
    /// A rectangular worksheet range, inclusive.
    Range {
        /// The sheet index.
        sheet: usize,
        /// The first row.
        first_row: u32,
        /// The first column.
        first_column: u32,
        /// The last row.
        last_row: u32,
        /// The last column.
        last_column: u32,
    },
    /// A worksheet row.
    Row {
        /// The sheet index.
        sheet: usize,
        /// The zero-based row.
        row: u32,
    },
    /// A worksheet column.
    Column {
        /// The sheet index.
        sheet: usize,
        /// The zero-based column.
        column: u32,
    },
    /// A worksheet object of the finding's category, in source order.
    SheetObject { sheet: usize, index: usize },
    /// A defined name, by index in the workbook's name table.
    DefinedName {
        /// The name index.
        index: usize,
    },
    /// A slide.
    Slide {
        /// The slide index.
        slide: usize,
    },
    /// A slide master.
    Master {
        /// The master index.
        index: usize,
    },
    /// A slide layout.
    Layout {
        /// The layout index.
        index: usize,
    },
    /// The notes master.
    NotesMaster,
    /// The handout master.
    HandoutMaster,
    /// The notes page of a slide.
    NotesPage {
        /// The slide index.
        slide: usize,
    },
    /// A shape, by index in its container's shape tree. Binary PowerPoint
    /// drawings count groups and their children in preorder.
    Shape {
        /// The container.
        container: ShapeContainer,
        /// The shape index.
        index: usize,
    },
    /// A picture, by index in the source's picture store.
    Image {
        /// The picture index.
        index: usize,
    },
}

/// A group of document properties, named in a
/// [`Reason::UnreadableStream`] finding by the legacy property-set stream
/// that supplies it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "snake_case")]
pub enum PropertyGroup {
    /// The summary properties of `\u{5}SummaryInformation`: title, subject,
    /// author, keywords, comments, template, last author, revision, the
    /// dates, the page, word and character counts, the creating application
    /// and the security flags.
    Core,
    /// The document-summary properties of
    /// `\u{5}DocumentSummaryInformation`: category, manager, company and
    /// the others of its standard section.
    Extended,
    /// The user-defined (custom) properties of
    /// `\u{5}DocumentSummaryInformation`.
    Custom,
}

/// An image encoding, as named in a [`Reason`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "snake_case")]
pub enum ImageKind {
    /// PNG.
    Png,
    /// JPEG.
    Jpeg,
    /// GIF.
    Gif,
    /// BMP or a bare DIB.
    Bmp,
    /// TIFF.
    Tiff,
    /// Enhanced Metafile.
    Emf,
    /// Windows Metafile.
    Wmf,
    /// Macintosh PICT.
    Pict,
    /// SVG.
    Svg,
    /// An encoding not listed here.
    Other,
}

/// A hard ceiling of the target format.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "snake_case")]
pub enum TargetLimit {
    /// XML attributes in a PivotCache definition part.
    PivotCacheDefinitionAttributes,
    /// XML attributes in a PivotTable definition part.
    PivotTableAttributes,
    /// Rows per worksheet.
    Rows,
    /// Columns per worksheet.
    Columns,
    /// Characters in a sheet name.
    SheetNameLength,
    /// Characters in a cell's text.
    CellTextLength,
    /// Characters, or tokens, in a formula.
    FormulaLength,
    /// Nesting depth of a formula.
    FormulaDepth,
    /// Arguments to one function call.
    FunctionArguments,
    /// Distinct number formats.
    NumberFormats,
    /// Distinct cell formats.
    CellFormats,
    /// Distinct fonts.
    Fonts,
    /// Colours in the palette.
    PaletteColors,
    /// Conditional formatting rules.
    ConditionalFormats,
    /// Data validation rules.
    DataValidations,
    /// Characters in a defined name.
    NameLength,
    /// Slides in a presentation.
    Slides,
    /// Bytes in one record or stream.
    RecordSize,
    /// Characters in a paragraph, run or text property.
    TextLength,
    /// Columns in a table.
    TableColumns,
    /// Nesting depth of tables.
    TableDepth,
    /// Sections in a document.
    Sections,
    /// A numeric range, such as a measurement or a font size.
    NumericRange,
}

/// BIFF chart content that a SpreadsheetML chart could only partly retain.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "snake_case")]
pub enum ChartFeature {
    /// Shape, line, marker, or individual point formatting.
    Formatting,
    /// Text formatting and data labels.
    Labels,
    /// BIFF chart records without a DrawingML mapping.
    Records,
    /// A series reference, auxiliary series, sparse cache, axis or group setting.
    DataOrLayout,
}

/// Why a construct was degraded or dropped.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Serialize)]
#[non_exhaustive]
#[serde(tag = "kind", rename_all = "snake_case")]
pub enum Reason {
    /// Native math omitted across the document's text stories.
    OmittedEquations {
        /// Number of omitted equations.
        count: usize,
        /// Location of the first omitted equation.
        first: String,
    },
    /// A conversion could not keep a picture in its original text story.
    StoryPicture {
        /// The affected story and what happened to the picture.
        message: &'static str,
    },
    /// The target format has no equivalent construct.
    NotRepresentable,
    /// Select the `.xlsm` extension or [`Options::xlsm`](crate::Options::xlsm) to preserve this VBA project.
    RequiresXlsm {
        /// Filename extension that preserves the project.
        extension: &'static str,
    },
    /// A chart contains unmapped fields in this feature.
    ChartFeature {
        /// The affected chart feature.
        feature: ChartFeature,
    },
    /// The target has an equivalent, but the converter does not map it yet.
    NotYetSupported,
    /// Mapped to the nearest construct the target offers.
    Approximated,
    /// The route lacks an independent check against the source document.
    IndependentSourceVerificationUnavailable {
        /// Source format.
        source: String,
        /// Requested output format.
        target: String,
    },
    /// The source context has no verified rendering contract for the target.
    UnverifiedRendering,
    /// Strict readback found unequal or unresolved effective properties.
    OutputNotEquivalent,
    /// The source leaves the paper dimensions to the application.
    ImplicitPageSize,
    /// The selected page layout leaves its margins to the application.
    ImplicitPageMargins,
    /// A second definition would make selection of the source style ambiguous.
    DuplicateStyleName,
    /// The final RTF colour lacks its terminating semicolon.
    UnterminatedColorEntry,
    /// The page leaves less than one inch for body text in at least one direction.
    InsufficientTextArea,
    /// The source leaves the text font family to the application.
    ImplicitFontFamily,
    /// The source leaves the text size to the application.
    ImplicitFontSize,
    /// The source leaves the text script, language or regional variant to the application.
    ImplicitLanguage,
    /// The source leaves paragraph alignment to the application.
    ImplicitParagraphAlignment,
    /// The source leaves pair kerning to the application.
    ImplicitKerning,
    /// The source leaves the East Asian type size to the application.
    ImplicitEastAsianSize,
    /// The source leaves the writing direction to the application.
    ImplicitWritingDirection,
    /// Some readers apply an RTF control that the Unicode fallback count skips.
    AmbiguousUnicodeFallback,
    /// A colour was replaced by the nearest entry of a fixed palette.
    PaletteMapped,
    /// A measurement was rounded to the target's unit.
    Rounded,
    /// A value exceeded a ceiling of the target format.
    ExceedsTargetLimit {
        /// The ceiling.
        limit: TargetLimit,
        /// The observed value.
        value: u64,
        /// The largest value the target accepts.
        maximum: u64,
    },
    /// A producer supplied an invalid optional value that was ignored while
    /// retaining the rest of the document.
    ProducerOptionalValueIgnored {
        /// The optional field whose value was ignored.
        field: &'static str,
        /// The producer value.
        value: u32,
    },
    /// A raster picture lacked a physical resolution.
    AssumedImageDpi {
        /// Assumed pixels per inch.
        dpi: u16,
    },
    /// A picture was re-encoded because the target cannot hold its encoding.
    Transcoded {
        /// The source encoding.
        from: ImageKind,
        /// The encoding written.
        to: ImageKind,
    },
    /// A picture could not be decoded or re-encoded.
    ImageConversionFailed {
        /// The source encoding.
        from: ImageKind,
    },
    /// A picture was dropped because [`ImagePolicy::Drop`](crate::ImagePolicy::Drop) was requested.
    ImageDroppedByPolicy {
        /// The source encoding.
        from: ImageKind,
    },
    /// An equation could not be translated between MTEF and OMML.
    EquationConversionFailed,
    /// A formula uses syntax the target grammar cannot express.
    FormulaNotTranslatable,
    /// Spreadsheet applications disagree on the origin of a relative BrtDVal operand.
    XlsbValidationOrigin,
    /// A formula calls a function the target does not know.
    FunctionNotAvailable,
    /// A formula refers to a structure (table, external book, sheet) the
    /// target cannot reference.
    ReferenceNotTranslatable,
    /// Only the cached result was kept, not the formula or field code.
    CachedValueOnly,
    /// A font was replaced by a fallback.
    FontSubstituted,
    /// The source contains a threaded conversation with reply relationships.
    ThreadedConversation,
    /// A blank comment author used the target's required neutral author token.
    CommentAuthorNormalized,
    /// The source construct could not be read and was skipped.
    UnreadableSource,
    /// An RTF colour selector could not be resolved in the source palette.
    UnreadableColorSelector {
        /// Control word without the leading backslash.
        control: String,
        /// Original signed decimal argument, including digits lost in lexer repair.
        index: String,
    },
    /// A legacy file's property-set stream is unreadable (its own sector
    /// chain is broken), so the properties it supplies were not carried; the
    /// other stream's properties were.
    UnreadableStream {
        /// The stream name, `"\u{5}SummaryInformation"` or
        /// `"\u{5}DocumentSummaryInformation"`.
        stream: &'static str,
        /// The properties not carried.
        dropped: PropertyGroup,
    },
    /// A saved PivotCache records part would exceed the target XML attribute budget.
    /// A degraded finding refreshes the local cache on load. A dropped finding
    /// identifies a view whose external source cannot refresh from this workbook.
    PivotCacheRecordsAttributeLimit {
        /// Zero-based cache index in the source workbook.
        cache_index: u16,
        /// Exact number of XML attributes needed to store the saved rows.
        required: usize,
        /// Per-part attribute budget selected for this conversion.
        maximum: usize,
    },
    /// Pivot-specific differential formatting was omitted from a retained PivotTable.
    PivotFormattingRules {
        /// Number of SXFORMAT rules in the source view.
        count: u16,
    },
    /// A retained PivotTable has selection rules that the target cannot apply.
    PivotSelectionRules {
        /// Number of SXSELECT rules in the source view.
        count: u16,
    },
    /// Named cell styles for the page, body or vacated cells of a retained PivotTable were omitted.
    PivotCellStyles,
    /// The source PivotTable style could not be applied to its retained view.
    PivotTableStyle,
    /// A source PivotTable could not be carried to the target.
    PivotTable {
        /// The cache, view or layout feature that prevented conversion.
        detail: &'static str,
    },
    /// Deleted text in a source story may be visible in the output.
    UnresolvedDeletion {
        /// Which parts of the document to check before sharing.
        warning: &'static str,
    },
    /// An explicit source item is outside the verified conversion subset.
    UnmappedSourceItem {
        /// Source field, element, attribute or RTF control with its context.
        name: String,
    },
    /// The target file lacks a formatting property, or holds only the nearest
    /// value it offers. The finding stands for the whole document.
    FormattingProperty {
        /// The property, in words.
        name: &'static str,
        /// The number of places that lost it.
        count: u32,
    },
    /// A top-level compound-file stream or storage was left out of the output.
    OmittedCompoundEntry {
        /// Entry name in the source root storage.
        name: String,
    },
    /// The conversion invalidates the construct (for example a signature).
    Invalidated,
    /// The construct was replaced by a static picture of itself.
    ReplacedByPicture,
    /// The construct was flattened to plain text.
    FlattenedToText,
}

/// One construct that was degraded or dropped.
#[derive(Debug, Clone, PartialEq, Eq, Hash, Serialize)]
#[non_exhaustive]
pub struct Finding {
    /// The content family.
    pub category: Category,
    /// How badly it was affected.
    pub severity: Severity,
    /// Where in the source it was observed.
    pub location: Location,
    /// Why.
    pub reason: Reason,
}

impl Finding {
    /// A new finding.
    #[must_use]
    pub const fn new(
        category: Category,
        severity: Severity,
        location: Location,
        reason: Reason,
    ) -> Self {
        Self {
            category,
            severity,
            location,
            reason,
        }
    }

    /// A [`Severity::Degraded`] finding.
    #[must_use]
    pub const fn degraded(category: Category, location: Location, reason: Reason) -> Self {
        Self::new(category, Severity::Degraded, location, reason)
    }

    /// A [`Severity::Dropped`] finding.
    #[must_use]
    pub const fn dropped(category: Category, location: Location, reason: Reason) -> Self {
        Self::new(category, Severity::Dropped, location, reason)
    }
}

impl fmt::Display for Finding {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        if let Reason::StoryPicture { message } = self.reason {
            return formatter.write_str(message);
        }
        if let Reason::OmittedEquations { count, first } = &self.reason {
            let suffix = if *count == 1 { "" } else { "s" };
            return write!(
                formatter,
                "omitted {count} native equation{suffix}, first at {first}"
            );
        }
        if let Reason::IndependentSourceVerificationUnavailable { source, target } = &self.reason {
            return write!(
                formatter,
                "independent source verification is unavailable for {source} to {target}"
            );
        }
        write!(
            formatter,
            "{:?} {:?} at {:?}: {:?}",
            self.category, self.severity, self.location, self.reason
        )
    }
}

/// The fidelity report of one conversion.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Report {
    #[cfg(feature = "sheet")]
    xlsb: Option<Box<xlsb::Warnings>>,
    findings: Vec<Finding>,
    omitted: u64,
    dropped: u64,
    converted: BTreeMap<Category, u64>,
}

impl Report {
    /// An empty report.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Every recorded finding, in the order observed.
    #[must_use]
    pub fn findings(&self) -> &[Finding] {
        &self.findings
    }

    /// Findings beyond [`Limits::max_findings`](crate::Limits::max_findings)
    /// that were counted but not recorded.
    #[must_use]
    pub const fn omitted_findings(&self) -> u64 {
        self.omitted
    }

    /// The findings of one category.
    pub fn findings_in(&self, category: Category) -> impl Iterator<Item = &Finding> + '_ {
        self.findings
            .iter()
            .filter(move |finding| finding.category == category)
    }

    /// Whether nothing was degraded or dropped.
    #[must_use]
    pub fn is_lossless(&self) -> bool {
        self.findings.is_empty() && self.omitted == 0
    }

    /// Whether anything was dropped.
    #[must_use]
    pub fn has_dropped(&self) -> bool {
        self.dropped > 0
            || self
                .findings
                .iter()
                .any(|finding| finding.severity == Severity::Dropped)
    }

    /// How many constructs of `category` were carried over faithfully.
    #[must_use]
    pub fn converted(&self, category: Category) -> u64 {
        self.converted.get(&category).copied().unwrap_or(0)
    }

    /// Every non-zero converted count, ordered by category.
    pub fn converted_counts(&self) -> impl Iterator<Item = (Category, u64)> + '_ {
        self.converted
            .iter()
            .map(|(category, count)| (*category, *count))
    }

    /// Adds `count` faithfully converted constructs of `category`.
    pub fn add_converted(&mut self, category: Category, count: u64) {
        if count > 0 {
            let entry = self.converted.entry(category).or_insert(0);
            *entry = entry.saturating_add(count);
        }
    }

    /// Appends a finding without applying any policy.
    pub fn push(&mut self, finding: Finding) {
        self.findings.push(finding);
    }

    /// Appends every finding and count of `other`.
    pub fn merge(&mut self, other: Self) {
        #[cfg(feature = "sheet")]
        self.merge_xlsb(&other);
        self.findings.extend(other.findings);
        self.omitted = self.omitted.saturating_add(other.omitted);
        self.dropped = self.dropped.saturating_add(other.dropped);
        for (category, count) in other.converted {
            self.add_converted(category, count);
        }
    }
}

/// Accumulates a [`Report`] under the loss policy and finding budget of an
/// [`Options`].
///
/// Converters record every faithfully converted construct with
/// [`Recorder::converted`] and every loss with [`Recorder::loss`], which
/// fails under [`OnLoss::Fail`].
#[derive(Debug)]
pub(crate) struct Recorder<'options> {
    // A writer sees retained rules in evaluation order. Diagnostics still
    // identify the source document's rule positions.
    #[cfg(feature = "sheet")]
    rule_positions: BTreeMap<(usize, Category), Vec<usize>>,
    // Each projected name, including a generated alias, belongs to a
    // declaration in the original workbook.
    #[cfg(feature = "sheet")]
    name_positions: Option<Vec<usize>>,
    options: &'options Options,
    report: Report,
    // Package relationships can provide a fallback finding when a sheet
    // reader has already reported the same loss at a more precise location.
    #[cfg(feature = "ods")]
    dropped_categories: Option<std::collections::BTreeSet<Category>>,
}

#[allow(
    dead_code,
    reason = "the family converters call these as they record their content"
)]
impl<'options> Recorder<'options> {
    /// Records the properties a legacy file's unreadable property-set
    /// `stream` supplies as dropped: the core group for
    /// `\u{5}SummaryInformation`, and for `\u{5}DocumentSummaryInformation`
    /// the extended group and, when the converter carries them, the custom
    /// properties.
    ///
    /// # Errors
    ///
    /// [`Error::LossRefused`] under [`OnLoss::Fail`].
    pub(crate) fn unreadable_property_set(
        &mut self,
        stream: &'static str,
        carries_custom: bool,
    ) -> Result<()> {
        let groups: &[PropertyGroup] = if stream == "\u{5}SummaryInformation" {
            &[PropertyGroup::Core]
        } else if carries_custom {
            &[PropertyGroup::Extended, PropertyGroup::Custom]
        } else {
            &[PropertyGroup::Extended]
        };
        for &dropped in groups {
            self.dropped(
                Category::Metadata,
                Location::Document,
                Reason::UnreadableStream { stream, dropped },
            )?;
        }
        Ok(())
    }

    /// A recorder for one conversion.
    pub(crate) fn new(options: &'options Options) -> Self {
        Self {
            options,
            report: Report::new(),
            #[cfg(feature = "sheet")]
            rule_positions: Default::default(),
            #[cfg(feature = "sheet")]
            name_positions: None,
            #[cfg(feature = "ods")]
            dropped_categories: None,
        }
    }

    /// The options of this conversion.
    pub(crate) const fn options(&self) -> &'options Options {
        self.options
    }

    #[cfg(feature = "ods")]
    pub(crate) fn track_ods_sources(&mut self) {
        self.dropped_categories = Some(Default::default());
        self.name_positions = Some(Vec::new());
    }

    /// The strict pass reuses the projected workbook with a fresh loss budget.
    #[cfg(feature = "ods")]
    pub(crate) fn ods_recheck(&mut self) -> Self {
        let mut checked = Self::new(self.options);
        checked.dropped_categories = Some(Default::default());
        checked.name_positions = self.name_positions.take();
        checked
    }

    /// Attribute every declaration and alias just appended to the same input name.
    #[cfg(feature = "sheet")]
    pub(crate) fn published_name(&mut self, source: usize, total: usize) {
        if let Some(positions) = &mut self.name_positions {
            positions.resize(total, source);
        }
    }

    #[cfg(feature = "sheet")]
    pub(crate) fn name_ordinal(&self, index: usize) -> usize {
        self.name_positions
            .as_ref()
            .map_or(index, |indices| indices[index])
    }

    #[cfg(feature = "sheet")]
    pub(crate) fn filter_names(&mut self, unavailable: &std::collections::HashSet<usize>) {
        if let Some(positions) = &mut self.name_positions {
            let mut ordinal = 0;
            positions.retain(|_| {
                let keep = !unavailable.contains(&ordinal);
                ordinal += 1;
                keep
            });
        }
    }

    /// A package-wide fallback must not duplicate a detailed loss, even
    /// when the findings retention budget omitted the detailed finding.
    #[cfg(feature = "ods")]
    pub(crate) fn dropped_fallback(&mut self, category: Category) -> Result<()> {
        if self
            .dropped_categories
            .as_ref()
            .is_some_and(|seen| seen.contains(&category))
        {
            return Ok(());
        }
        self.dropped(category, Location::Document, Reason::NotYetSupported)
    }

    pub(crate) fn converted_count(&self, category: Category) -> u64 {
        self.report.converted(category)
    }

    /// Counts `count` faithfully converted constructs of `category`.
    pub(crate) fn converted(&mut self, category: Category, count: u64) {
        self.report.add_converted(category, count);
    }

    /// Compose a filter or stable priority sort with prior projections.
    #[cfg(feature = "sheet")]
    pub(crate) fn project_rules(
        &mut self,
        sheet: usize,
        category: Category,
        mut indices: Vec<usize>,
    ) {
        if indices.iter().copied().eq(0..indices.len()) {
            return;
        }
        if let Some(source) = self.rule_positions.get(&(sheet, category)) {
            for index in &mut indices {
                *index = source[*index];
            }
        }
        self.rule_positions.insert((sheet, category), indices);
    }

    #[cfg(feature = "sheet")]
    pub(crate) fn source_rule(&self, sheet: usize, category: Category, index: usize) -> usize {
        self.rule_positions
            .get(&(sheet, category))
            .and_then(|items| items.get(index))
            .copied()
            .unwrap_or(index)
    }

    /// Records a loss.
    ///
    /// # Errors
    ///
    /// [`Error::LossRefused`] under [`OnLoss::Fail`].
    pub(crate) fn loss(&mut self, finding: Finding) -> Result<()> {
        #[cfg(feature = "sheet")]
        let finding = {
            let mut f = finding;
            if let Location::SheetObject { sheet, index } = &mut f.location {
                *index = self.source_rule(*sheet, f.category, *index);
            }
            f
        };
        if self.options.on_loss == OnLoss::Fail {
            return Err(Error::LossRefused {
                finding: Box::new(finding),
            });
        }
        if finding.severity == Severity::Dropped {
            #[cfg(feature = "ods")]
            if let Some(seen) = &mut self.dropped_categories {
                seen.insert(finding.category);
            }
            self.report.dropped = self.report.dropped.saturating_add(1);
        }
        #[cfg(feature = "sheet")]
        if let Some(warnings) = &mut self.report.xlsb {
            warnings.count(&finding, 1);
        }
        let cap = self.options.limits.max_findings;
        if self.report.findings.len() < cap {
            self.report.findings.push(finding);
        } else {
            self.report.omitted = self.report.omitted.saturating_add(1);
        }
        Ok(())
    }

    /// Records a [`Severity::Degraded`] loss.
    ///
    /// # Errors
    ///
    /// [`Error::LossRefused`] under [`OnLoss::Fail`].
    pub(crate) fn degraded(
        &mut self,
        category: Category,
        location: Location,
        reason: Reason,
    ) -> Result<()> {
        self.loss(Finding::degraded(category, location, reason))
    }

    /// Records a [`Severity::Dropped`] loss.
    ///
    /// # Errors
    ///
    /// [`Error::LossRefused`] under [`OnLoss::Fail`].
    pub(crate) fn dropped(
        &mut self,
        category: Category,
        location: Location,
        reason: Reason,
    ) -> Result<()> {
        self.loss(Finding::dropped(category, location, reason))
    }

    /// Records an explicit source property omitted from the target.
    pub(crate) fn unmapped(
        &mut self,
        category: Category,
        location: Location,
        name: &str,
    ) -> Result<()> {
        self.dropped(
            category,
            location,
            Reason::UnmappedSourceItem {
                name: name.to_owned(),
            },
        )
    }

    /// Extend the preceding group in place even if there are intervening
    /// findings for other properties. An over-budget group stays omitted.
    #[cfg(feature = "word")]
    pub(crate) fn paragraph_loss(
        &mut self,
        category: Category,
        location: Location,
        property: &str,
        previous: Option<usize>,
    ) -> Result<usize> {
        if let Some(slot) = previous
            && let Location::Paragraph { story, index } = location
        {
            let Some(finding) = self.report.findings.get_mut(slot) else {
                return Ok(slot);
            };
            let (prior_story, first, count) = match finding.location {
                Location::Paragraph { story, index } => (story, index, 1),
                Location::ParagraphRange {
                    story,
                    first,
                    count,
                } => (story, first, count),
                _ => unreachable!("paragraph loss always references paragraphs"),
            };
            if prior_story == story && first + count == index {
                finding.location = Location::ParagraphRange {
                    story,
                    first,
                    count: count + 1,
                };
                return Ok(slot);
            }
        }
        let slot = self.report.findings.len();
        self.unmapped(category, location, property)?;
        Ok(slot)
    }

    /// Ends the conversion with its output.
    pub(crate) fn finish<T>(self, output: T) -> Converted<T> {
        Converted {
            output,
            report: self.report,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::options::Limits;

    #[test]
    fn degrade_policy_records_and_caps_findings() {
        let options = Options::new().limits(Limits::new().max_findings(1));
        let mut recorder = Recorder::new(&options);
        recorder.converted(Category::Text, 3);
        recorder
            .dropped(
                Category::Macros,
                Location::Document,
                Reason::NotRepresentable,
            )
            .unwrap();
        recorder
            .degraded(Category::Fonts, Location::Document, Reason::FontSubstituted)
            .unwrap();
        let report = recorder.finish(()).report;
        assert_eq!(report.findings().len(), 1);
        assert_eq!(report.omitted_findings(), 1);
        assert_eq!(report.converted(Category::Text), 3);
        assert!(report.has_dropped());
        assert!(!report.is_lossless());
    }

    #[test]
    fn fail_policy_refuses_the_first_loss() {
        let options = Options::new().on_loss(OnLoss::Fail);
        let mut recorder = Recorder::new(&options);
        let error = recorder
            .dropped(
                Category::Pivots,
                Location::Sheet { sheet: 0 },
                Reason::NotYetSupported,
            )
            .unwrap_err();
        assert!(
            matches!(error, Error::LossRefused { finding } if finding.category == Category::Pivots)
        );
    }

    #[test]
    fn dropped_state_survives_a_zero_finding_budget() {
        let options = Options::new().limits(Limits::new().max_findings(0));
        let mut recorder = Recorder::new(&options);
        recorder
            .degraded(Category::Text, Location::Document, Reason::Approximated)
            .unwrap();
        recorder
            .dropped(
                Category::Images,
                Location::Document,
                Reason::NotRepresentable,
            )
            .unwrap();
        let report = recorder.finish(()).report;
        assert_eq!(report.findings().len(), 0);
        assert_eq!(report.omitted_findings(), 2);
        assert!(report.has_dropped());
        assert!(!report.is_lossless());
    }
    #[cfg(feature = "ods")]
    #[test]
    fn a_package_fallback_respects_detailed_losses_omitted_from_the_report() {
        let options = Options::new().limits(Limits::new().max_findings(0));
        let mut recorder = Recorder::new(&options);
        recorder.track_ods_sources();
        recorder
            .dropped(
                Category::Charts,
                Location::Sheet { sheet: 0 },
                Reason::NotYetSupported,
            )
            .unwrap();
        recorder.dropped_fallback(Category::Charts).unwrap();
        recorder.dropped_fallback(Category::Images).unwrap();
        let report = recorder.finish(()).report;
        assert_eq!(report.omitted_findings(), 2);
    }
}
