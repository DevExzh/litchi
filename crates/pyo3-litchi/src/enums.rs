//! The closed vocabularies of the API as Rust enums that convert to and from
//! the `enum.Enum` classes of `litchi_py._enums`.
//!
//! Each Python class is the source of the type checker's view; its member
//! values are the wire spellings. [`py_enum!`] declares the Rust side once:
//! the variants with their spellings, a `FromPyObject` that accepts only a
//! member of the Python class (anything else is `invalid_argument`, naming
//! the class), and an `IntoPyObject` that returns the member. The classes
//! are imported from `litchi_py._enums` the first time they are needed and
//! kept for the life of the process.
//!
//! [`vocabularies`] reports every Rust table, keyed by the Python class
//! name, so the Python suite can compare both sides; the error codes and view
//! modes come straight from `litchi::Code::ALL` and `Mode::ALL`, so a code or
//! mode Rust adds fails that comparison until Python learns it.

use pyo3::exceptions::PyRuntimeError;
use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::{PyDict, PyType};

use crate::errors::Failure;

/// The Python class `name` of `litchi_py.<module>`, imported once.
pub(crate) fn class<'py>(
    py: Python<'py>,
    cell: &'static PyOnceLock<Py<PyType>>,
    module: &str,
    name: &str,
) -> PyResult<&'py Bound<'py, PyType>> {
    cell.import(py, module, name)
}

/// The member of the enum class `cls` whose value is `value`.
pub(crate) fn member<'py>(cls: &Bound<'py, PyType>, value: &str) -> PyResult<Bound<'py, PyAny>> {
    cls.call1((value,)).map_err(|_| {
        PyRuntimeError::new_err(format!(
            "litchi_py: {} has no member with the value {value:?}; the bindings and the \
             Python package are out of step",
            cls.name()
                .map_or_else(|_| "an enum".to_owned(), |name| name.to_string())
        ))
    })
}

/// Declares a Rust enum mirroring one `litchi_py._enums` class.
macro_rules! py_enum {
    (
        $(#[$meta:meta])*
        $vis:vis enum $name:ident = $class:literal {
            $($(#[$vmeta:meta])* $variant:ident => $value:literal),+ $(,)?
        }
    ) => {
        $(#[$meta])*
        #[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
        $vis enum $name {
            $($(#[$vmeta])* $variant),+
        }

        impl $name {
            /// Every variant, in the Python class's order.
            pub(crate) const ALL: &'static [Self] = &[$(Self::$variant),+];

            /// The Python member's value.
            pub(crate) const fn value(self) -> &'static str {
                match self {
                    $(Self::$variant => $value),+
                }
            }

            /// The Python class.
            pub(crate) fn class(py: Python<'_>) -> PyResult<&Bound<'_, pyo3::types::PyType>> {
                static CLASS: pyo3::sync::PyOnceLock<Py<pyo3::types::PyType>> =
                    pyo3::sync::PyOnceLock::new();
                $crate::enums::class(py, &CLASS, "litchi_py._enums", $class)
            }
        }

        impl<'a, 'py> FromPyObject<'a, 'py> for $name {
            type Error = PyErr;

            fn extract(object: pyo3::Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
                let class = Self::class(object.py())?;
                if !object.is_instance(class)? {
                    return Err($crate::errors::Failure::argument(concat!(
                        "expected a litchi_py.", $class, " member"
                    ))
                    .with_suggestion(concat!(
                        "pass a litchi_py.", $class, " member, or convert text with ",
                        $class, ".parse or ", $class, "(value)"
                    ))
                    .into());
                }
                let value: pyo3::pybacked::PyBackedStr = object.getattr("value")?.extract()?;
                Self::ALL
                    .iter()
                    .copied()
                    .find(|variant| variant.value() == &*value)
                    .ok_or_else(|| {
                        PyRuntimeError::new_err(concat!(
                            "litchi_py: a ", $class,
                            " member has no Rust counterpart; the bindings and the Python \
                             package are out of step"
                        ))
                    })
            }
        }

        impl<'py> IntoPyObject<'py> for $name {
            type Target = PyAny;
            type Output = Bound<'py, PyAny>;
            type Error = PyErr;

            fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
                $crate::enums::member(Self::class(py)?, self.value())
            }
        }
    };
}

py_enum! {
    /// `litchi_py.OnLoss`: how conversion fidelity findings are handled.
    pub(crate) enum OnLoss = "OnLoss" {
        Degrade => "degrade",
        Fail => "fail",
    }
}

py_enum! {
    /// `litchi_py.Category`: the content family affected by a conversion finding.
    pub(crate) enum Category = "Category" {
        Text => "text",
        CharacterFormatting => "character_formatting",
        ParagraphFormatting => "paragraph_formatting",
        Styles => "styles",
        Fonts => "fonts",
        Themes => "themes",
        Hyperlinks => "hyperlinks",
        Images => "images",
        Shapes => "shapes",
        Charts => "charts",
        Diagrams => "diagrams",
        Equations => "equations",
        EmbeddedObjects => "embedded_objects",
        Controls => "controls",
        Comments => "comments",
        Metadata => "metadata",
        Macros => "macros",
        Protection => "protection",
        Encryption => "encryption",
        DigitalSignatures => "digital_signatures",
        CustomXml => "custom_xml",
        TrackedChanges => "tracked_changes",
        Ink => "ink",
        Other => "other",
        Numbering => "numbering",
        Tables => "tables",
        Sections => "sections",
        HeadersFooters => "headers_footers",
        FootnotesEndnotes => "footnotes_endnotes",
        Fields => "fields",
        Bookmarks => "bookmarks",
        ContentControls => "content_controls",
        Settings => "settings",
        Cells => "cells",
        Formulas => "formulas",
        NumberFormats => "number_formats",
        CellStyles => "cell_styles",
        Merges => "merges",
        Dimensions => "dimensions",
        DefinedNames => "defined_names",
        ConditionalFormatting => "conditional_formatting",
        DataValidation => "data_validation",
        Pivots => "pivots",
        AutoFilters => "auto_filters",
        WorksheetTables => "worksheet_tables",
        SheetViews => "sheet_views",
        PrintSettings => "print_settings",
        ExternalLinks => "external_links",
        Scenarios => "scenarios",
        Sparklines => "sparklines",
        Slicers => "slicers",
        SheetKinds => "sheet_kinds",
        Calculation => "calculation",
        SlideSize => "slide_size",
        MastersLayouts => "masters_layouts",
        Placeholders => "placeholders",
        SpeakerNotes => "speaker_notes",
        Handouts => "handouts",
        Backgrounds => "backgrounds",
        Animations => "animations",
        Transitions => "transitions",
        Media => "media",
        Actions => "actions",
        SlideShows => "slide_shows",
        Unknown => "unknown",
    }
}

impl Category {
    /// Convert a core category, retaining an explicit value for future variants.
    pub(crate) fn from_core(category: litchi_convert::Category) -> Self {
        use litchi_convert::Category as Core;
        match category {
            Core::Text => Self::Text,
            Core::CharacterFormatting => Self::CharacterFormatting,
            Core::ParagraphFormatting => Self::ParagraphFormatting,
            Core::Styles => Self::Styles,
            Core::Fonts => Self::Fonts,
            Core::Themes => Self::Themes,
            Core::Hyperlinks => Self::Hyperlinks,
            Core::Images => Self::Images,
            Core::Shapes => Self::Shapes,
            Core::Charts => Self::Charts,
            Core::Diagrams => Self::Diagrams,
            Core::Equations => Self::Equations,
            Core::EmbeddedObjects => Self::EmbeddedObjects,
            Core::Controls => Self::Controls,
            Core::Comments => Self::Comments,
            Core::Metadata => Self::Metadata,
            Core::Macros => Self::Macros,
            Core::Protection => Self::Protection,
            Core::Encryption => Self::Encryption,
            Core::DigitalSignatures => Self::DigitalSignatures,
            Core::CustomXml => Self::CustomXml,
            Core::TrackedChanges => Self::TrackedChanges,
            Core::Ink => Self::Ink,
            Core::Other => Self::Other,
            Core::Numbering => Self::Numbering,
            Core::Tables => Self::Tables,
            Core::Sections => Self::Sections,
            Core::HeadersFooters => Self::HeadersFooters,
            Core::FootnotesEndnotes => Self::FootnotesEndnotes,
            Core::Fields => Self::Fields,
            Core::Bookmarks => Self::Bookmarks,
            Core::ContentControls => Self::ContentControls,
            Core::Settings => Self::Settings,
            Core::Cells => Self::Cells,
            Core::Formulas => Self::Formulas,
            Core::NumberFormats => Self::NumberFormats,
            Core::CellStyles => Self::CellStyles,
            Core::Merges => Self::Merges,
            Core::Dimensions => Self::Dimensions,
            Core::DefinedNames => Self::DefinedNames,
            Core::ConditionalFormatting => Self::ConditionalFormatting,
            Core::DataValidation => Self::DataValidation,
            Core::Pivots => Self::Pivots,
            Core::AutoFilters => Self::AutoFilters,
            Core::WorksheetTables => Self::WorksheetTables,
            Core::SheetViews => Self::SheetViews,
            Core::PrintSettings => Self::PrintSettings,
            Core::ExternalLinks => Self::ExternalLinks,
            Core::Scenarios => Self::Scenarios,
            Core::Sparklines => Self::Sparklines,
            Core::Slicers => Self::Slicers,
            Core::SheetKinds => Self::SheetKinds,
            Core::Calculation => Self::Calculation,
            Core::SlideSize => Self::SlideSize,
            Core::MastersLayouts => Self::MastersLayouts,
            Core::Placeholders => Self::Placeholders,
            Core::SpeakerNotes => Self::SpeakerNotes,
            Core::Handouts => Self::Handouts,
            Core::Backgrounds => Self::Backgrounds,
            Core::Animations => Self::Animations,
            Core::Transitions => Self::Transitions,
            Core::Media => Self::Media,
            Core::Actions => Self::Actions,
            Core::SlideShows => Self::SlideShows,
            _ => Self::Unknown,
        }
    }
}

py_enum! {
    /// `litchi_py.Severity`: how badly a conversion finding affected content.
    pub(crate) enum Severity = "Severity" {
        Degraded => "degraded",
        Dropped => "dropped",
    }
}

impl Severity {
    /// Convert a core severity.
    pub(crate) const fn from_core(severity: litchi_convert::Severity) -> Self {
        match severity {
            litchi_convert::Severity::Degraded => Self::Degraded,
            litchi_convert::Severity::Dropped => Self::Dropped,
        }
    }
}

py_enum! {
    /// `litchi_py.Story`: a word-processing story containing a finding.
    pub(crate) enum Story = "Story" {
        Main => "main",
        Header => "header",
        Footer => "footer",
        Footnote => "footnote",
        Endnote => "endnote",
        Comment => "comment",
        TextBox => "text_box",
        Unknown => "unknown",
    }
}

impl Story {
    /// Convert a core story, retaining an explicit value for future variants.
    pub(crate) const fn from_core(story: litchi_convert::Story) -> Self {
        match story {
            litchi_convert::Story::Main => Self::Main,
            litchi_convert::Story::Header => Self::Header,
            litchi_convert::Story::Footer => Self::Footer,
            litchi_convert::Story::Footnote => Self::Footnote,
            litchi_convert::Story::Endnote => Self::Endnote,
            litchi_convert::Story::Comment => Self::Comment,
            litchi_convert::Story::TextBox => Self::TextBox,
            _ => Self::Unknown,
        }
    }
}

py_enum! {
    /// `litchi_py.ShapeContainerKind`: the kind of a shape's source container.
    pub(crate) enum ShapeContainerKind = "ShapeContainerKind" {
        Document => "document",
        Sheet => "sheet",
        Slide => "slide",
        Master => "master",
        Layout => "layout",
        NotesPage => "notes_page",
        Unknown => "unknown",
    }
}

py_enum! {
    /// `litchi_py.LocationKind`: the kind of a source location.
    pub(crate) enum LocationKind = "LocationKind" {
        BiffRecords => "biff_records",
        Document => "document",
        Paragraph => "paragraph",
        Table => "table",
        TableCell => "table_cell",
        Section => "section",
        Note => "note",
        Sheet => "sheet",
        Cell => "cell",
        Range => "range",
        Row => "row",
        Column => "column",
        SheetObject => "sheet_object",
        DefinedName => "defined_name",
        Slide => "slide",
        Master => "master",
        Layout => "layout",
        NotesPage => "notes_page",
        Shape => "shape",
        Image => "image",
        Unknown => "unknown",
    }
}

py_enum! {
    /// `litchi_py.ImageKind`: an image encoding named by a finding.
    pub(crate) enum ImageKind = "ImageKind" {
        Png => "png",
        Jpeg => "jpeg",
        Gif => "gif",
        Bmp => "bmp",
        Tiff => "tiff",
        Emf => "emf",
        Wmf => "wmf",
        Pict => "pict",
        Svg => "svg",
        Other => "other",
        Unknown => "unknown",
    }
}

impl ImageKind {
    /// Convert a core image kind, retaining an explicit value for future variants.
    pub(crate) const fn from_core(kind: litchi_convert::ImageKind) -> Self {
        match kind {
            litchi_convert::ImageKind::Png => Self::Png,
            litchi_convert::ImageKind::Jpeg => Self::Jpeg,
            litchi_convert::ImageKind::Gif => Self::Gif,
            litchi_convert::ImageKind::Bmp => Self::Bmp,
            litchi_convert::ImageKind::Tiff => Self::Tiff,
            litchi_convert::ImageKind::Emf => Self::Emf,
            litchi_convert::ImageKind::Wmf => Self::Wmf,
            litchi_convert::ImageKind::Pict => Self::Pict,
            litchi_convert::ImageKind::Svg => Self::Svg,
            litchi_convert::ImageKind::Other => Self::Other,
            _ => Self::Unknown,
        }
    }
}

py_enum! {
    /// `litchi_py.PropertyGroup`: a group of document properties named by a
    /// finding.
    pub(crate) enum PropertyGroup = "PropertyGroup" {
        Core => "core",
        Extended => "extended",
        Custom => "custom",
        Unknown => "unknown",
    }
}

impl PropertyGroup {
    /// Convert a core property group, retaining an explicit value for future
    /// variants.
    pub(crate) const fn from_core(group: litchi_convert::PropertyGroup) -> Self {
        match group {
            litchi_convert::PropertyGroup::Core => Self::Core,
            litchi_convert::PropertyGroup::Extended => Self::Extended,
            litchi_convert::PropertyGroup::Custom => Self::Custom,
            _ => Self::Unknown,
        }
    }
}

py_enum! {
    /// `litchi_py.TargetLimit`: a target-format ceiling named by a finding.
    pub(crate) enum TargetLimit = "TargetLimit" {
        Rows => "rows",
        Columns => "columns",
        SheetNameLength => "sheet_name_length",
        CellTextLength => "cell_text_length",
        FormulaLength => "formula_length",
        FormulaDepth => "formula_depth",
        FunctionArguments => "function_arguments",
        NumberFormats => "number_formats",
        CellFormats => "cell_formats",
        Fonts => "fonts",
        PaletteColors => "palette_colors",
        ConditionalFormats => "conditional_formats",
        DataValidations => "data_validations",
        NameLength => "name_length",
        Slides => "slides",
        RecordSize => "record_size",
        TextLength => "text_length",
        TableColumns => "table_columns",
        TableDepth => "table_depth",
        Sections => "sections",
        NumericRange => "numeric_range",
        PivotCacheDefinitionAttributes => "pivot_cache_definition_attributes",
        PivotTableAttributes => "pivot_table_attributes",
        Unknown => "unknown",
    }
}

impl TargetLimit {
    /// Convert a core target limit, retaining an explicit value for future variants.
    pub(crate) const fn from_core(limit: litchi_convert::TargetLimit) -> Self {
        match limit {
            litchi_convert::TargetLimit::Rows => Self::Rows,
            litchi_convert::TargetLimit::Columns => Self::Columns,
            litchi_convert::TargetLimit::SheetNameLength => Self::SheetNameLength,
            litchi_convert::TargetLimit::CellTextLength => Self::CellTextLength,
            litchi_convert::TargetLimit::FormulaLength => Self::FormulaLength,
            litchi_convert::TargetLimit::FormulaDepth => Self::FormulaDepth,
            litchi_convert::TargetLimit::FunctionArguments => Self::FunctionArguments,
            litchi_convert::TargetLimit::NumberFormats => Self::NumberFormats,
            litchi_convert::TargetLimit::CellFormats => Self::CellFormats,
            litchi_convert::TargetLimit::Fonts => Self::Fonts,
            litchi_convert::TargetLimit::PaletteColors => Self::PaletteColors,
            litchi_convert::TargetLimit::ConditionalFormats => Self::ConditionalFormats,
            litchi_convert::TargetLimit::DataValidations => Self::DataValidations,
            litchi_convert::TargetLimit::NameLength => Self::NameLength,
            litchi_convert::TargetLimit::Slides => Self::Slides,
            litchi_convert::TargetLimit::RecordSize => Self::RecordSize,
            litchi_convert::TargetLimit::TextLength => Self::TextLength,
            litchi_convert::TargetLimit::TableColumns => Self::TableColumns,
            litchi_convert::TargetLimit::TableDepth => Self::TableDepth,
            litchi_convert::TargetLimit::Sections => Self::Sections,
            litchi_convert::TargetLimit::NumericRange => Self::NumericRange,
            litchi_convert::TargetLimit::PivotCacheDefinitionAttributes => {
                Self::PivotCacheDefinitionAttributes
            },
            litchi_convert::TargetLimit::PivotTableAttributes => Self::PivotTableAttributes,
            _ => Self::Unknown,
        }
    }
}

py_enum! {
    /// A chart feature identified by a conversion finding.
    pub(crate) enum ChartFeature = "ChartFeature" {
        Formatting => "formatting",
        Labels => "labels",
        Records => "records",
        DataOrLayout => "data_or_layout",
        Unknown => "unknown",
    }
}

impl ChartFeature {
    pub(crate) const fn from_core(feature: litchi_convert::ChartFeature) -> Self {
        use litchi_convert::ChartFeature as Core;
        match feature {
            Core::Formatting => Self::Formatting,
            Core::Labels => Self::Labels,
            Core::Records => Self::Records,
            Core::DataOrLayout => Self::DataOrLayout,
            _ => Self::Unknown,
        }
    }
}

py_enum! {
    /// `litchi_py.ReasonKind`: the reason a conversion finding was emitted.
    pub(crate) enum ReasonKind = "ReasonKind" {
        RequiresXlsm => "requires_xlsm",
        ChartFeature => "chart_feature",
        ThreadedConversation => "threaded_conversation",
        OmittedCompoundEntry => "omitted_compound_entry",
        UnmappedSourceItem => "unmapped_source_item",
        FormattingProperty => "formatting_property",
        NotRepresentable => "not_representable",
        NotYetSupported => "not_yet_supported",
        Approximated => "approximated",
        IndependentSourceVerificationUnavailable => "independent_source_verification_unavailable",
        UnverifiedRendering => "unverified_rendering",
        OutputNotEquivalent => "output_not_equivalent",
        ImplicitPageSize => "implicit_page_size",
        ImplicitPageMargins => "implicit_page_margins",
        DuplicateStyleName => "duplicate_style_name",
        UnterminatedColorEntry => "unterminated_color_entry",
        InsufficientTextArea => "insufficient_text_area",
        ImplicitFontFamily => "implicit_font_family",
        ImplicitFontSize => "implicit_font_size",
        ImplicitLanguage => "implicit_language",
        ImplicitParagraphAlignment => "implicit_paragraph_alignment",
        ImplicitKerning => "implicit_kerning",
        ImplicitEastAsianSize => "implicit_east_asian_size",
        ImplicitWritingDirection => "implicit_writing_direction",
        AmbiguousUnicodeFallback => "ambiguous_unicode_fallback",
        PaletteMapped => "palette_mapped",
        Rounded => "rounded",
        ExceedsTargetLimit => "exceeds_target_limit",
        ProducerOptionalValueIgnored => "producer_optional_value_ignored",
        CommentAuthorNormalized => "comment_author_normalized",
        Transcoded => "transcoded",
        AssumedImageDpi => "assumed_image_dpi",
        ImageConversionFailed => "image_conversion_failed",
        ImageDroppedByPolicy => "image_dropped_by_policy",
        EquationConversionFailed => "equation_conversion_failed",
        FormulaNotTranslatable => "formula_not_translatable",
        XlsbValidationOrigin => "xlsb_validation_origin",
        FunctionNotAvailable => "function_not_available",
        ReferenceNotTranslatable => "reference_not_translatable",
        CachedValueOnly => "cached_value_only",
        FontSubstituted => "font_substituted",
        UnreadableSource => "unreadable_source",
        UnreadableStream => "unreadable_stream",
        PivotCacheRecordsAttributeLimit => "pivot_cache_records_attribute_limit",
        PivotFormattingRules => "pivot_formatting_rules",
        PivotSelectionRules => "pivot_selection_rules",
        PivotCellStyles => "pivot_cell_styles",
        PivotTableStyle => "pivot_table_style",
        PivotTable => "pivot_table",
        Invalidated => "invalidated",
        ReplacedByPicture => "replaced_by_picture",
        FlattenedToText => "flattened_to_text",
        Unknown => "unknown",
    }
}

impl ReasonKind {
    /// Convert a core reason, retaining an explicit value for future variants.
    pub(crate) const fn from_core(reason: &litchi_convert::Reason) -> Self {
        match reason {
            litchi_convert::Reason::RequiresXlsm { .. } => Self::RequiresXlsm,
            litchi_convert::Reason::ChartFeature { .. } => Self::ChartFeature,
            litchi_convert::Reason::ThreadedConversation => Self::ThreadedConversation,
            litchi_convert::Reason::NotRepresentable => Self::NotRepresentable,
            litchi_convert::Reason::NotYetSupported => Self::NotYetSupported,
            litchi_convert::Reason::AssumedImageDpi { .. } => Self::AssumedImageDpi,
            litchi_convert::Reason::Approximated => Self::Approximated,
            litchi_convert::Reason::IndependentSourceVerificationUnavailable { .. } => {
                Self::IndependentSourceVerificationUnavailable
            },
            litchi_convert::Reason::UnverifiedRendering => Self::UnverifiedRendering,
            litchi_convert::Reason::OutputNotEquivalent => Self::OutputNotEquivalent,
            litchi_convert::Reason::ImplicitPageSize => Self::ImplicitPageSize,
            litchi_convert::Reason::ImplicitPageMargins => Self::ImplicitPageMargins,
            litchi_convert::Reason::DuplicateStyleName => Self::DuplicateStyleName,
            litchi_convert::Reason::UnterminatedColorEntry => Self::UnterminatedColorEntry,
            litchi_convert::Reason::InsufficientTextArea => Self::InsufficientTextArea,
            litchi_convert::Reason::ImplicitFontFamily => Self::ImplicitFontFamily,
            litchi_convert::Reason::ImplicitFontSize => Self::ImplicitFontSize,
            litchi_convert::Reason::ImplicitLanguage => Self::ImplicitLanguage,
            litchi_convert::Reason::ImplicitParagraphAlignment => Self::ImplicitParagraphAlignment,
            litchi_convert::Reason::ImplicitKerning => Self::ImplicitKerning,
            litchi_convert::Reason::ImplicitEastAsianSize => Self::ImplicitEastAsianSize,
            litchi_convert::Reason::ImplicitWritingDirection => Self::ImplicitWritingDirection,
            litchi_convert::Reason::AmbiguousUnicodeFallback => Self::AmbiguousUnicodeFallback,
            litchi_convert::Reason::PaletteMapped => Self::PaletteMapped,
            litchi_convert::Reason::Rounded => Self::Rounded,
            litchi_convert::Reason::ExceedsTargetLimit { .. } => Self::ExceedsTargetLimit,
            litchi_convert::Reason::ProducerOptionalValueIgnored { .. } => {
                Self::ProducerOptionalValueIgnored
            },
            litchi_convert::Reason::CommentAuthorNormalized => Self::CommentAuthorNormalized,
            litchi_convert::Reason::Transcoded { .. } => Self::Transcoded,
            litchi_convert::Reason::ImageConversionFailed { .. } => Self::ImageConversionFailed,
            litchi_convert::Reason::ImageDroppedByPolicy { .. } => Self::ImageDroppedByPolicy,
            litchi_convert::Reason::EquationConversionFailed => Self::EquationConversionFailed,
            litchi_convert::Reason::FormulaNotTranslatable => Self::FormulaNotTranslatable,
            litchi_convert::Reason::XlsbValidationOrigin => Self::XlsbValidationOrigin,
            litchi_convert::Reason::FunctionNotAvailable => Self::FunctionNotAvailable,
            litchi_convert::Reason::ReferenceNotTranslatable => Self::ReferenceNotTranslatable,
            litchi_convert::Reason::UnmappedSourceItem { .. } => Self::UnmappedSourceItem,
            litchi_convert::Reason::FormattingProperty { .. } => Self::FormattingProperty,
            litchi_convert::Reason::OmittedCompoundEntry { .. } => Self::OmittedCompoundEntry,
            litchi_convert::Reason::CachedValueOnly => Self::CachedValueOnly,
            litchi_convert::Reason::FontSubstituted => Self::FontSubstituted,
            litchi_convert::Reason::UnreadableSource => Self::UnreadableSource,
            litchi_convert::Reason::UnreadableStream { .. } => Self::UnreadableStream,
            litchi_convert::Reason::PivotCacheRecordsAttributeLimit { .. } => {
                Self::PivotCacheRecordsAttributeLimit
            },
            litchi_convert::Reason::PivotFormattingRules { .. } => Self::PivotFormattingRules,
            litchi_convert::Reason::PivotSelectionRules { .. } => Self::PivotSelectionRules,
            litchi_convert::Reason::PivotCellStyles => Self::PivotCellStyles,
            litchi_convert::Reason::PivotTableStyle => Self::PivotTableStyle,
            litchi_convert::Reason::PivotTable { .. } => Self::PivotTable,
            litchi_convert::Reason::Invalidated => Self::Invalidated,
            litchi_convert::Reason::ReplacedByPicture => Self::ReplacedByPicture,
            litchi_convert::Reason::FlattenedToText => Self::FlattenedToText,
            _ => Self::Unknown,
        }
    }
}

impl OnLoss {
    pub(crate) const fn to_core(self) -> litchi_convert::OnLoss {
        match self {
            Self::Degrade => litchi_convert::OnLoss::Degrade,
            Self::Fail => litchi_convert::OnLoss::Fail,
        }
    }
}

py_enum! {
    /// `litchi_py.FileFormat`.
    pub(crate) enum FileFormat = "FileFormat" {
        Doc => "doc",
        Docx => "docx",
        Ppt => "ppt",
        Pptx => "pptx",
        Xls => "xls",
        Xlsx => "xlsx",
        Xlsb => "xlsb",
        Odt => "odt",
        Ods => "ods",
        Odp => "odp",
        Odg => "odg",
        Odc => "odc",
        Odf => "odf",
        Odi => "odi",
        Odm => "odm",
        Oth => "oth",
        Pages => "pages",
        Keynote => "keynote",
        Numbers => "numbers",
        Rtf => "rtf",
        Odb => "odb",
    }
}

impl FileFormat {
    /// The Python value of a detected format.
    ///
    /// Every format of this Litchi build has a Python value; a format a
    /// newer Litchi adds before these bindings learn it is reported as an
    /// internal error instead of being given another format's name.
    pub(crate) fn from_core(format: litchi::FileFormat) -> Result<Self, Failure> {
        use litchi::FileFormat as Core;
        Ok(match format {
            Core::Doc => Self::Doc,
            Core::Docx => Self::Docx,
            Core::Ppt => Self::Ppt,
            Core::Pptx => Self::Pptx,
            Core::Xls => Self::Xls,
            Core::Xlsx => Self::Xlsx,
            Core::Xlsb => Self::Xlsb,
            Core::Odt => Self::Odt,
            Core::Ods => Self::Ods,
            Core::Odp => Self::Odp,
            Core::Odg => Self::Odg,
            Core::Odc => Self::Odc,
            Core::Odf => Self::Odf,
            Core::Odi => Self::Odi,
            Core::Odm => Self::Odm,
            Core::Oth => Self::Oth,
            Core::Odb => Self::Odb,
            Core::Pages => Self::Pages,
            Core::Keynote => Self::Keynote,
            Core::Numbers => Self::Numbers,
            Core::Rtf => Self::Rtf,
            other => return Err(Failure::unknown_format(other)),
        })
    }

    /// The core format of this value.
    pub(crate) const fn to_core(self) -> litchi::FileFormat {
        use litchi::FileFormat as Core;
        match self {
            Self::Doc => Core::Doc,
            Self::Docx => Core::Docx,
            Self::Ppt => Core::Ppt,
            Self::Pptx => Core::Pptx,
            Self::Xls => Core::Xls,
            Self::Xlsx => Core::Xlsx,
            Self::Xlsb => Core::Xlsb,
            Self::Odt => Core::Odt,
            Self::Ods => Core::Ods,
            Self::Odp => Core::Odp,
            Self::Odg => Core::Odg,
            Self::Odc => Core::Odc,
            Self::Odf => Core::Odf,
            Self::Odi => Core::Odi,
            Self::Odm => Core::Odm,
            Self::Oth => Core::Oth,
            Self::Odb => Core::Odb,
            Self::Pages => Core::Pages,
            Self::Keynote => Core::Keynote,
            Self::Numbers => Core::Numbers,
            Self::Rtf => Core::Rtf,
        }
    }
}

py_enum! {
    /// `litchi_py.ViewMode`.
    pub(crate) enum ViewMode = "ViewMode" {
        Text => "text",
        Annotated => "annotated",
        Outline => "outline",
        Stats => "stats",
        Issues => "issues",
        Forms => "forms",
        Html => "html",
        Svg => "svg",
        Screenshot => "screenshot",
        Pdf => "pdf",
    }
}

impl ViewMode {
    /// The Rust view mode.
    pub(crate) fn to_core(self) -> Result<litchi::view::Mode, Failure> {
        litchi::view::Mode::parse(self.value()).ok_or_else(|| {
            Failure::new(
                litchi::Code::InternalError,
                format!("Litchi has no view mode {:?}", self.value()),
            )
        })
    }
}

py_enum! {
    /// `litchi_py.BatchMode`.
    pub(crate) enum BatchMode = "BatchMode" {
        Atomic => "atomic",
        BestEffort => "best_effort",
    }
}

impl BatchMode {
    /// The Rust batch mode.
    pub(crate) const fn to_core(self) -> litchi::BatchMode {
        match self {
            Self::Atomic => litchi::BatchMode::Atomic,
            Self::BestEffort => litchi::BatchMode::BestEffort,
        }
    }
}

py_enum! {
    /// `litchi_py.Comparison`.
    pub(crate) enum Comparison = "Comparison" {
        Eq => "=",
        Ne => "!=",
        Contains => "~=",
        Gt => ">",
        Lt => "<",
        Ge => ">=",
        Le => "<=",
    }
}

py_enum! {
    /// `litchi_py.CsvEncoding`.
    pub(crate) enum CsvEncoding = "CsvEncoding" {
        Auto => "auto",
        Utf8 => "utf-8",
        Utf16Le => "utf-16le",
        Utf16Be => "utf-16be",
    }
}

impl CsvEncoding {
    /// The Rust encoding.
    pub(crate) const fn to_core(self) -> litchi::import::Encoding {
        use litchi::import::Encoding;
        match self {
            Self::Auto => Encoding::Auto,
            Self::Utf8 => Encoding::Utf8,
            Self::Utf16Le => Encoding::Utf16Le,
            Self::Utf16Be => Encoding::Utf16Be,
        }
    }
}

py_enum! {
    /// `litchi_py.MissingPolicy`.
    pub(crate) enum MissingPolicy = "MissingPolicy" {
        Keep => "keep",
        Empty => "empty",
    }
}

impl MissingPolicy {
    /// The Rust policy.
    pub(crate) const fn to_core(self) -> litchi::merge::Missing {
        match self {
            Self::Keep => litchi::merge::Missing::Keep,
            Self::Empty => litchi::merge::Missing::Empty,
        }
    }
}

py_enum! {
    /// `litchi_py.PageNumbers`.
    pub(crate) enum PageNumbers = "PageNumbers" {
        Keep => "keep",
        Require => "require",
    }
}

impl PageNumbers {
    /// The Rust policy.
    pub(crate) const fn to_core(self) -> litchi::refresh::PageNumbers {
        match self {
            Self::Keep => litchi::refresh::PageNumbers::Keep,
            Self::Require => litchi::refresh::PageNumbers::Require,
        }
    }
}

py_enum! {
    /// `litchi_py.PartType`.
    pub(crate) enum PartType = "PartType" {
        Chart => "chart",
        Header => "header",
        Footer => "footer",
    }
}

py_enum! {
    /// `litchi_py.RawAction`.
    pub(crate) enum RawAction = "RawAction" {
        Append => "append",
        Prepend => "prepend",
        InsertBefore => "insertbefore",
        InsertAfter => "insertafter",
        Replace => "replace",
        Remove => "remove",
        SetAttr => "setattr",
    }
}

impl RawAction {
    /// The Rust action.
    pub(crate) const fn to_core(self) -> litchi::raw::Action {
        use litchi::raw::Action;
        match self {
            Self::Append => Action::Append,
            Self::Prepend => Action::Prepend,
            Self::InsertBefore => Action::InsertBefore,
            Self::InsertAfter => Action::InsertAfter,
            Self::Replace => Action::Replace,
            Self::Remove => Action::Remove,
            Self::SetAttr => Action::SetAttr,
        }
    }
}

py_enum! {
    /// `litchi_py.ValueOrigin`.
    pub(crate) enum ValueOrigin = "ValueOrigin" {
        Literal => "literal",
        Cached => "cached",
        Computed => "computed",
    }
}

py_enum! {
    /// `litchi_py.FormulaStatus`.
    pub(crate) enum FormulaStatus = "FormulaStatus" {
        Match => "match",
        Mismatch => "mismatch",
        Uncached => "uncached",
        Unsupported => "unsupported",
        Volatile => "volatile",
    }
}

impl RefreshStatus {
    /// The core status (exhaustive over the Python members).
    pub(crate) const fn to_core(self) -> litchi::refresh::Status {
        use litchi::refresh::Status;
        match self {
            Self::Refreshed => Status::Refreshed,
            Self::Unchanged => Status::Unchanged,
            Self::Stale => Status::Stale,
            Self::NeedsLayout => Status::NeedsLayout,
            Self::NeedsClock => Status::NeedsClock,
            Self::Locked => Status::Locked,
            Self::Unresolved => Status::Unresolved,
            Self::Unsupported => Status::Unsupported,
        }
    }
}

py_enum! {
    /// `litchi_py.RefreshStatus`.
    pub(crate) enum RefreshStatus = "RefreshStatus" {
        Refreshed => "refreshed",
        Unchanged => "unchanged",
        Stale => "stale",
        NeedsLayout => "needs_layout",
        NeedsClock => "needs_clock",
        Locked => "locked",
        Unresolved => "unresolved",
        Unsupported => "unsupported",
    }
}

/// `litchi_py.ErrorCode`: the Python member of a Rust error code, found by
/// its wire spelling, so the Rust enum is the only table.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct ErrorCode(pub(crate) litchi::Code);

impl ErrorCode {
    /// The Python class.
    pub(crate) fn class(py: Python<'_>) -> PyResult<&Bound<'_, PyType>> {
        static CLASS: PyOnceLock<Py<PyType>> = PyOnceLock::new();
        class(py, &CLASS, "litchi_py._enums", "ErrorCode")
    }
}

impl<'py> IntoPyObject<'py> for ErrorCode {
    type Target = PyAny;
    type Output = Bound<'py, PyAny>;
    type Error = PyErr;

    fn into_pyobject(self, py: Python<'py>) -> PyResult<Self::Output> {
        member(Self::class(py)?, self.0.as_str())
    }
}

/// Every Rust vocabulary table, keyed by its Python class name: the values
/// the Rust side converts, in its order. Private API for the vocabulary sync
/// test.
#[pyfunction]
pub(crate) fn _vocabularies(py: Python<'_>) -> PyResult<Bound<'_, PyDict>> {
    fn values(table: impl IntoIterator<Item = &'static str>) -> Vec<&'static str> {
        table.into_iter().collect()
    }
    let tables = PyDict::new(py);
    tables.set_item(
        "ErrorCode",
        values(litchi::Code::ALL.iter().map(|code| code.as_str())),
    )?;
    tables.set_item(
        "ViewMode",
        values(litchi::view::Mode::ALL.iter().map(|mode| mode.name())),
    )?;
    tables.set_item(
        "FileFormat",
        values(FileFormat::ALL.iter().map(|format| format.value())),
    )?;
    tables.set_item(
        "BatchMode",
        values(BatchMode::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item("OnLoss", values(["degrade", "fail"]))?;
    tables.set_item("Category", values(Category::ALL.iter().map(|v| v.value())))?;
    tables.set_item(
        "ChartFeature",
        values(ChartFeature::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item("Severity", values(Severity::ALL.iter().map(|v| v.value())))?;
    tables.set_item("Story", values(Story::ALL.iter().map(|v| v.value())))?;
    tables.set_item(
        "ShapeContainerKind",
        values(ShapeContainerKind::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "LocationKind",
        values(LocationKind::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "ImageKind",
        values(ImageKind::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "PropertyGroup",
        values(PropertyGroup::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "TargetLimit",
        values(TargetLimit::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "ReasonKind",
        values(ReasonKind::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "Comparison",
        values(Comparison::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "CsvEncoding",
        values(CsvEncoding::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "MissingPolicy",
        values(MissingPolicy::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "PageNumbers",
        values(PageNumbers::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item("PartType", values(PartType::ALL.iter().map(|v| v.value())))?;
    tables.set_item(
        "RawAction",
        values(
            RawAction::ALL
                .iter()
                .map(|action| action.to_core().as_str()),
        ),
    )?;
    tables.set_item(
        "ValueOrigin",
        values(ValueOrigin::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "FormulaStatus",
        values(FormulaStatus::ALL.iter().map(|v| v.value())),
    )?;
    tables.set_item(
        "VerbName",
        values(
            litchi::capabilities::Verb::ALL
                .iter()
                .map(|verb| verb.as_str()),
        ),
    )?;
    tables.set_item(
        "RefreshStatus",
        values(RefreshStatus::ALL.iter().map(|v| v.value())),
    )?;
    Ok(tables)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Every Rust format has a Python value and back.
    #[test]
    fn file_formats_round_trip() {
        for format in FileFormat::ALL {
            assert_eq!(FileFormat::from_core(format.to_core()).ok(), Some(*format));
        }
    }

    /// Every Python view mode is a Rust view mode.
    #[test]
    fn view_modes_are_rust_modes() {
        for mode in ViewMode::ALL {
            assert_eq!(
                mode.to_core().ok().map(litchi::view::Mode::name),
                Some(mode.value())
            );
        }
        assert_eq!(ViewMode::ALL.len(), litchi::view::Mode::ALL.len());
    }

    /// The Python spellings are Rust's, for every enum whose core type
    /// spells itself (the core enums are `#[non_exhaustive]` and, but for
    /// `Code`, `Mode` and `Verb`, have no `ALL` to compare member lists).
    #[test]
    fn spellings_match_rust() {
        for action in RawAction::ALL {
            assert_eq!(action.value(), action.to_core().as_str());
        }
        for status in RefreshStatus::ALL {
            assert_eq!(status.value(), status.to_core().as_str());
        }
        use litchi::path::CompareOp;
        // Listed by hand until `CompareOp` has an `ALL` constant to derive
        // the operators from.
        let ops = [
            CompareOp::Eq,
            CompareOp::Ne,
            CompareOp::Contains,
            CompareOp::Gt,
            CompareOp::Lt,
            CompareOp::Ge,
            CompareOp::Le,
        ];
        let spelled: Vec<&str> = ops.iter().map(|op| op.as_str()).collect();
        let ours: Vec<&str> = Comparison::ALL.iter().map(|op| op.value()).collect();
        assert_eq!(spelled, ours);
        for encoding in CsvEncoding::ALL {
            assert_eq!(
                litchi::import::Encoding::parse(encoding.value()),
                Some(encoding.to_core())
            );
        }
    }

    #[test]
    fn comment_author_normalization_has_a_typed_python_reason() {
        let reason = litchi_convert::Reason::CommentAuthorNormalized;
        assert_eq!(
            ReasonKind::from_core(&reason),
            ReasonKind::CommentAuthorNormalized
        );
        assert_eq!(
            ReasonKind::CommentAuthorNormalized.value(),
            "comment_author_normalized"
        );
    }
}
