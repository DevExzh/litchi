#![cfg_attr(docsrs, feature(doc_cfg))]
#![forbid(unsafe_code)]
// This crate exposes a large, established binary-DOC API. The following lints
// recommend signature, naming, or documentation changes that should be made as
// a separately versioned API migration rather than as codec maintenance.
#![allow(
    clippy::module_inception,
    reason = "retrofitting these public-API lints would change established DOC-facing signatures and documentation independently of binary-format correctness"
)]
// DOC wire structures contain fixed-width integers, reserved sentinels, and
// offsets whose range is validated by the surrounding record parser or writer.
// Preserve those established conversions and error classifications here.
#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    reason = "legacy DOC codecs deliberately preserve fixed-width conversions, validated internal invariants, and the crate's stable typed-error taxonomy"
)]
// These structural/style rewrites would obscure the mechanically verified
// codec fixes above. Keep the exception confined to this legacy-format crate;
// new code remains subject to the workspace defaults.
#![allow(
    clippy::empty_line_after_doc_comments,
    reason = "style-only cleanup of the mature codec is deferred so strict-lint adoption remains behavior preserving and reviewable"
)]
#![cfg_attr(
    test,
    allow(
        clippy::bool_assert_comparison,
        clippy::field_reassign_with_default,
        clippy::manual_repeat_n,
        reason = "unit-test fixtures favor explicit wire values and concise panic-driven assertions over production-style ergonomics"
    )
)]

//! Read, inspect, edit, and write legacy Word (`.doc`) documents.
//!
//! Compound-file and `OfficeArt` primitives live in `litchi-cfb`,
//! `litchi-ole-common`, and `litchi-odraw`. The public API is re-exported at
//! this crate's root so callers can use concise paths such as
//! [`Package`] and [`Builder`].
//!
//! A Word binary document is an OLE2 structured storage containing a
//! `WordDocument` stream, a `0Table` or `1Table` stream, and optional data,
//! object, drawing, macro, and property streams. [`Package`] owns the
//! container-facing state; [`Document`] exposes typed content such as
//! [`Paragraph`], [`Run`], and [`Table`].
//!
//! # Example
//!
//! ```rust,no_run
//! use litchi_doc::Package;
//!
//! let package = Package::open("document.doc")?;
//! let document = package.document();
//!
//! for paragraph in document.paragraphs()? {
//!     println!("{}", paragraph.text()?);
//! }
//!
//! for table in document.tables()? {
//!     for row in table.rows()? {
//!         for cell in row.cells()? {
//!             println!("{}", cell.text()?);
//!         }
//!     }
//! }
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

/// The MTEF equations embedded in `ObjectPool` (internal use only).
#[cfg(feature = "equation")]
mod mtef_extractor;

/// Shared SPRM (Single Property Modifier) parsing.
///
/// SPRM parsing logic shared between DOC and PPT formats.
/// Based on Apache POI's SPRM handling.
pub mod sprm;

/// SPRM operation constants and utilities.
///
/// Complete SPRM operation definitions based on Apache POI.
pub mod sprm_operations;

/// Immutable, durable ordinary-DOC text, revision, and embedded-resource edits.
pub mod body_text;
pub mod bookmark;
pub mod formatting;
/// Contextual Word caption and `AutoCaption` metadata.
pub mod captions {
    pub use crate::parts::captions::{
        AutoEntry, AutoTable, Commit, Definition, Diagnostics, Edit, Error, Format, Heading, Info,
        LabelTable, LimitKind, Location, Numbering, Patch, Result, Separator, Tables, record,
    };
}
pub mod comment;
mod cp_range;
// The parsed document owner is intentionally private; `Document` is exposed
// directly at the crate facade instead of behind an outer `document` module.
pub mod builder;
mod document;
mod encryption;
mod flat;
pub mod footnote;
pub mod header_footer;
pub mod hyperlink;
pub mod image;
mod legacy;
pub mod leniency;
pub mod package;
pub mod source_backed;
/// Low-level cursor-backed CFB access for format-specific callers.
pub mod raw {
    pub use crate::package::raw::Reader;
    pub use crate::package::raw::{OpenOutcome, open_package};
}
pub mod paragraph;
pub mod parts;
mod plcf;
pub mod revision;
/// Layered route-slip lifecycle and protection metadata.
pub mod route_slip;
mod scoped;

#[cfg(test)]
extern crate self as litchi_doc;
#[cfg(test)]
mod internal_tests;
pub mod section;
pub mod shape;
pub mod table;
pub mod tracked_revision;
/// Inert contextual metadata for the reserved user-defined `_PID_HLINKS` property.
pub mod user_defined_hyperlinks;
pub mod vba;

/// Typed, inert MS-OFFCRYPTO `DataSpaces` and legacy-binary IRM metadata.
///
/// The package facade exposes [`raw::Reader::data_spaces`] for structural
/// inspection. Rights evaluation, decryption, and external policy services
/// remain outside this crate.
pub use litchi_crypto::spaces;

/// Inert `[MS-OSHARED]` VBA digital-signature blob storage.
///
/// The package facade exposes this owner through [`raw::Reader::vba_signature`].
/// PKCS#7 `SignedData`, `contentInfo` form (`SpcIndirectDataContent` versus
/// `SpcIndirectDataContentV2`), and certificate-store trust remain opaque:
/// parsing and editing never establish trust or execute a VBA project.
pub use litchi_ole_common::vba_signature;

pub mod embedded_object;
pub mod equation;
pub use parts::annotation_bookmarks;
/// Word 6.0 and Word 95 documents, read through the same document model.
pub mod word6;
/// Word for MS-DOS documents, read through the same document model.
pub mod write;
/// DOC file writing
pub mod writer;

pub use bookmark::Bookmark;
pub use builder::Builder;
pub use comment::{Comment, DateTime, ExtendedMetadata};
pub use cp_range::CpRange;
pub use document::{
    BodyParagraphs, Document, HeaderFooterSlot, Paragraphs, StoryBlock, StoryBlockKind,
    StoryBlocks, StoryIndexDiagnostics,
};
pub use embedded_object::WriteOptions;
pub use encryption::EncryptionProfile;
pub use equation::{
    EQUATION_3_CLSID, EquationContent, EquationKind, MATH_TYPE_CLSID, MtefEquationObject,
};
pub use flat::is_flat_word_file;
pub use footnote::{Endnote, Footnote};
pub use header_footer::HeaderFooter;
pub use hyperlink::Hyperlink;
pub use image::{Image, ImageError};
pub use legacy::LegacyVersion;
pub use leniency::{
    AuxiliaryTableDefect, BookmarkDefect, ChpDefect, CommentDefect, Defect, EquationDefect,
    Leniency, ListLabelDefect, ListTableDefect, PapxDefect, PieceDefect, RsidDefect, SectionDefect,
    SprmDefect, StshifDefect, StyleDefect, StylesheetDefect, TableDefinitionDefect,
    ToleranceReport, ToleratedDefect,
};
pub use package::{
    Commit, DeferredError, DeferredErrorKind, Diagnostics, Edit, EditOptions, EncryptionKind,
    Error, LimitKind, OpenOptions, Package, Password, Patch, Result, SourceLimitKind, SourceLimits,
    SourceLimitsBuilder, UnsupportedStructure,
};
pub use paragraph::{Paragraph, Run};
pub use parts::associated_strings::{AssociatedStringSlot, DocumentAssociatedStrings};
pub use parts::auto_summary::{AutoSummaryRange, DocumentAutoSummary};
pub use parts::chp::CharacterConditionalFormatting;
pub use parts::command_bars::{
    Action, AllocatedCommand, AllocatedCommands, CommandBars, CommandId, CommandString,
    CommandStrings, Control, Customization, CustomizationData, Entry, KeyMap, KeyMapKind, KeyMaps,
    MacroCommand, MacroCommands, MacroName, MacroNames, Operation, Toolbar, ToolbarDelta,
    ToolbarWrapper, XString,
};
pub use parts::document_properties::{
    CompatibilityOptions60, DocumentProperties, DocumentPropertiesBase, DocumentPropertyVersion,
    DocumentStatistics, DocumentTimestamp, EndnotePlacement, FootnotePlacement,
    NoteNumberingRestart, ProtectionSettings, SavedView, SavedViewKind, SavedZoomKind,
    Versioned as VersionedDocumentProperties,
};
pub use parts::document_properties_97::{
    AutoSummaryState, AutoSummaryView, CompatibilityOptions80, CustomKinsokuLanguage,
    DocumentClassification, DocumentEventFlags, DocumentTypography, Dop95, Dop97,
    DopExtensionError, DrawingGrid, KinsokuLevel, MacroSecurityMetadata, OutlineDisplayLevel,
    TypographyJustification,
};
pub use parts::document_properties_2000::{
    CompatibilityOptions, Dop2000, LegacyFeatureSet, WebExportOptions, WebScreenSize,
};
pub use parts::document_properties_2002::{
    DocumentFeatureSet, Dop2002, RevisionBoundaries, StoryCharacterCounts, StylePaneFormatFilter,
    TextCodePage, TextLineEnding,
};
pub use parts::document_properties_2003::{
    DocumentProtectionMode, DocumentStateToolbars, Dop2003, ReadingModePageLock,
};
pub use parts::document_properties_2007::{
    Dop2007, DopMth, MathBreakPlacement, MathJustification, MathSubtractionBreak, StyleSortMethod,
};
pub use parts::document_properties_2010::{DocumentId, Dop2010};
pub use parts::document_properties_2013::Dop2013;
pub use parts::dofr::{
    DofrArray, DofrChildMarker, DofrDivider, DofrDividerUnits, DofrFrame, DofrFrameKind,
    DofrListStyle, DofrListStyles, DofrPayload, DofrRecord, DofrScrollType, DofrSplitter, DofrType,
    DofrXstz,
};
pub use parts::embedded_fonts::{DocumentEmbeddedFonts, EmbeddedFont};
pub use parts::envelope::{
    Attachment, Envelope, FIB_INDEX as MSO_ENVELOPE_FIB_INDEX, FollowUpStatus, Importance,
    MSO_ENVELOPE_CLSID, Message, Payload, PropertyValue, RecipientCollection, RecipientProperties,
    RecipientProperty, SecurityFlags, Sensitivity, Text, Version,
};
pub use parts::fields::BarcodeField;
pub use parts::fields::BidiOutlineField;
pub use parts::fields::CompareField;
pub use parts::fields::DocumentPropertyField;
pub use parts::fields::DocumentVariableField;
pub use parts::fields::EmbedField;
pub use parts::fields::EquationField;
pub use parts::fields::FormulaField;
pub use parts::fields::HyperlinkField;
pub use parts::fields::InfoField;
pub use parts::fields::ListNumberField;
pub use parts::fields::PrintField;
pub use parts::fields::PrivateField;
pub use parts::fields::QuoteField;
pub use parts::fields::SequenceField;
pub use parts::fields::SetField;
pub use parts::fields::ShapeField;
pub use parts::fields::SymbolField;
pub use parts::fields::{ActiveContentField, ActiveContentFieldKind};
pub use parts::fields::{
    AddressBlockCountryInclusion, Field, FieldBoundary, FieldDescriptor, FieldEndFlags,
    FieldMarker, FieldMarkerValue, FieldStory, FieldStoryTable, FieldText, FieldType, FieldsTable,
    GoToButtonField, IfField, MacroButtonField, MailMergeConditionalControlField,
    MailMergeConditionalControlKind, MailMergeCounterField, MailMergeCounterKind,
    MailMergeDataField, MailMergeNextField, MailMergeRecipientField, MailMergeRecipientFieldKind,
    MergeField, MergeFieldSwitch, NonPlcfFields, PromptField, PromptFieldKind,
    TableOfAuthoritiesEntryField, TableOfAuthoritiesEntryOption, TableOfAuthoritiesField,
    TableOfAuthoritiesOption, TableOfContentsEntryField, TableOfContentsEntryOption,
    TableOfContentsField, TableOfContentsOption, UserIdentityField, UserIdentityFieldKind,
    UserIdentityFormatting,
};
pub use parts::fields::{AdvanceField, AdvanceFieldAdjustment, AdvanceFieldOperation};
pub use parts::fields::{AutoNumberField, AutoNumberFieldKind};
pub use parts::fields::{AutoTextField, AutoTextFieldKind, AutoTextListField, AutoTextListOption};
pub use parts::fields::{DdeField, DdeFieldKind, DdeRepresentation};
pub use parts::fields::{
    DocumentContextField, DocumentContextFieldKind, DocumentInformationField,
    DocumentInformationFieldKind,
};
pub use parts::fields::{ExternalIncludeField, ExternalIncludeOption, IncludeFieldKind};
pub use parts::fields::{IndexEntryField, IndexEntryOption, IndexField, IndexOption};
pub use parts::fields::{LegacyFormField, LegacyFormFieldKind};
pub use parts::fields::{LinkField, LinkFormatting, LinkResultOption};
pub use parts::fields::{
    ReferenceField, ReferenceFieldKind, ReferenceFieldOption, ReferencedDocumentField,
};
pub use parts::fields::{StyleReferenceField, StyleReferenceFieldOption};
pub use parts::fonts::{Font, FontFamily, FontPitch, FontTable};
pub use parts::form_fields::{
    CheckBoxState, FormFieldData, FormFieldDataKind, FormFieldTextKind, NilPicfAndBinData,
};
pub use parts::format_consistency::{
    DocumentFormatConsistencyMarks, FormatConsistencyInfo, FormatConsistencyKind,
    FormatConsistencyMark, FormatConsistencyProperties,
};
pub use parts::glossary::{
    AttachedGlossary, GlossaryItem, GlossaryItemKind, GlossaryMetadata, GlossaryStyle,
    GlossaryTables,
};
pub use parts::grammar_cookies::{
    CookieElement, CookieEntry, CookieErrorType, GrammarCookie, GrammarCookiePlc,
    GrammarCookieTable, GrammarCookieTables, LegacyGrammarCookie, LegacyGrammarCookieTable,
};
pub use parts::headers::HeaderFooterType;
pub use parts::list_names::ListNamesTable;
pub use parts::list_templates::{
    BuiltInListTemplate, ListTemplateCode, ListTemplateLanguageId, ListTemplateTable,
};
pub use parts::mail_merge::{
    DocumentMailMerge, FieldMapInfo, FieldMapping, FilterComparison, FilterCondition,
    FilterDataItem, Fnpi, MailMergeDestination, MailMergeDocumentType, MailMergeType,
    MergeDataSourceKind, MergeErrorCheck, MergeFileToken, OdsoProperty, Pmfs, Pms, RecipientEntry,
    RecipientInfo, Rfs, SortColumnAndDirection, SortDirection, SttbfRfs, Wpms,
};
pub use parts::numbering::{ListLevel, ListTables, NumberFormat, ParagraphListBinding};
pub use parts::ole_controls;
pub use parts::pap::ParagraphConditionalFormatting;
pub use parts::paragraph_groups::{PgpArray, PgpInfo, PgpOptions, PgpType};
pub use parts::print_environment::{DocumentPrintEnvironment, PrintDriver, PrintEnvironment};
pub use parts::proofing::{
    ProofingEntry, ProofingFeature, ProofingRange, ProofingState, ProofingStateTable,
    ProofingStatus, ProofingTables,
};
pub use parts::protection::{
    AuthorizationError as ProtectionAuthorizationError, EditProtection, Mode, PackagePatch,
    ProtectionAuthorization, ProtectionPolicy, Range, Ranges, Reserved, Role, Selector, User,
};
pub use parts::repair_bookmarks::{DocumentRepairBookmarks, RepairBookmark};
pub use parts::rmd_threading::{DocumentRmdThreading, MessageDisplayProperties, ThreadingMessage};
pub use parts::rsids::DocumentRsids;
pub use parts::saved_by::{SavedByEntry, SavedByTable};
pub use parts::saved_selection::{SavedSelection, SelectionGeometry, SelectionStyle};
pub use parts::smart_tags::{
    DocumentSmartTag, DocumentSmartTags, SmartTagBookmarkInfo, SmartTagOrigin,
    SmartTagRecognizerRange, SmartTagRecognizerState,
};
pub use parts::spa::{
    ShapeAnchor, ShapeHorizontalOrigin, ShapeTextWrap, ShapeVerticalOrigin, ShapeWrapSide, Spa,
};
pub use parts::structured_tags::{
    DocumentStructuredTag, DocumentStructuredTags, StructuredTagAttribute, StructuredTagInfo,
    StructuredTagKind, StructuredTagName,
};
pub use parts::styles::{
    StyleDefinition, StyleFlags, StyleKind, StylePost2000, StyleRevisionMark, StyleSheet,
    StyleSheetHeader,
};
pub use parts::subdocuments::{
    Collection, FileNameKey, FileNameKeyError, FileNameMetadata,
    FileNameSelector as SubdocumentFileNameSelector, Kind, Name,
    PatchError as SubdocumentPatchError, Reference,
    ReferenceSelector as SubdocumentReferenceSelector, SelectionError as SubdocumentSelectionError,
    SourceContext as SubdocumentSourceContext, SourceRanges as SubdocumentSourceRanges,
    TablePatch as SubdocumentTablePatch, TableRange as SubdocumentTableRange,
};
pub use parts::table_char_cache::{TableCharEntry, TableCharInfo, TableCharacterCache};
pub use parts::tap::TableStyleCondition;
pub use parts::text_services::{TextServicesTables, Uim, UimEntry, UimGuidTable, UimTable};
pub use parts::textbox::TextBox;
pub use parts::textbox_breaks::{
    TextBoxBreak, TextBoxBreakEntry, TextBoxBreakKind, TextBoxBreakTable, TextBoxBreakTables,
};
pub use parts::vba_signature::{DocumentVbaSignatures, SignatureName, WordVbaSignature};
pub use revision::{
    DisplayFieldRevisionMark, NumberingRevisionMark, RevisionKind, RevisionMark, RevisionReason,
    SectionRevisionMark,
};
pub use section::borders::{
    ApplyTo, Art, Border, Borders, Color, Depth, Error as BorderError, Offset, Style,
};
pub use section::{
    Behavior, BreakKind, ChapterNumberSeparator, FootnotePosition, LineNumberRestart,
    LineNumbering, Margins, NoteNumberRestart, NoteSettings, PageGrid, PageGridMode, PageLayout,
    PageNumbering, PageOrientation, PaperSettings, Protection, Section, TextFlow,
    VerticalJustification, VerticalMargin,
};
pub use shape::{Bounds, Kind as ShapeKind, Shape, UnknownRecord};
pub use shape::{count_shapes, extract_drawing_shapes, extract_shape_text, extract_shapes};
pub use table::{Cell, Row, Table};
pub use tracked_revision::{Revision, RevisionMetadata};
pub use user_defined_hyperlinks::{
    FieldCandidate, HyperlinkAssociation, MutationError, ResolutionError, UserDefinedHyperlink,
    UserDefinedHyperlinks,
};
pub use vba::VbaProjectStorage;
pub use writer::{
    AutoNumberAlignment, BookmarkEntry, CharacterFormatting, CommentEntry, DisplayFieldRevision,
    DropCap, DropCapType, FloatingPosition, FontAlignment, FormattingRevision, FrameAnchor,
    FrameHeight, FrameHorizontalAnchor, FrameHorizontalPosition, FrameTextFlow, FrameTextWrap,
    FrameVerticalAnchor, FrameVerticalPosition, HeaderFooterParagraph, HeaderKind,
    Kind as DrawingKind, LegacyAutoNumbering, LegacyBorderPosition, LegacyBorderStyle, LineSpacing,
    NumberingRevision, ParagraphBorder, ParagraphBorderStyle, ParagraphBorders,
    ParagraphFormatting, ParagraphShading, PhysicalJustification, Picture, Shape as DrawingShape,
    SmartTagEntry, StyleRevision, StyleWriteError, TabAlignment, TabLeader, TabStop,
    TextBoxTightWrap, TextRevision, WriteError,
};

/// Crate-native ordered document element returned by [`Document::elements`].
///
/// The umbrella `litchi` crate maps this into its public `DocumentElement`
/// variants. Keeping it crate-local avoids a reverse dependency from
/// `litchi-doc` back to the umbrella's `document` types.
#[derive(Debug, Clone)]
pub enum Element {
    /// A paragraph element.
    Paragraph(Box<Paragraph>),
    /// A table element.
    Table(Box<Table>),
}
