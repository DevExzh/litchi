//! Litchi: one Rust API for Microsoft Office, OpenDocument and Apple iWork
//! documents.
//!
//! Enable a Cargo feature such as `docx`, `xlsx`, or `pages` to open that
//! format, or `all-formats` for every supported format. Each enabled format
//! is available through the unified `File` API.
//!
#![cfg_attr(litchi_unified, doc = include_str!("unified_api.md"))]
#![cfg_attr(docsrs, feature(doc_cfg))]
#![forbid(unsafe_code)]

/// Common types, traits, and utilities shared across formats.
///
/// Re-export of the `litchi-core` crate under the concise `common` path.
///
/// Smart-detection items (`DetectedFormat`, `detect_format_smart`) live in
/// the umbrella's `detection_smart` module; this facade also exposes them
/// under `common::detection` beside the core detection vocabulary.
pub mod common {
    // Re-export the common vocabulary without the format crates' private helpers.
    pub use litchi_core::{
        AffinityPolicy, BlobBundle, BlobId, BlobLimits, BomKind, BoundedU32, BoundsError, Budget,
        CancellationSource, CancellationToken, CheckCapabilityId, CheckStatus, CompatibilityImpact,
        CompositionError, CompositionLimitKind, CompositionLimits, ConflictSet,
        DEFAULT_MAX_TEXT_OUTPUT_BYTES, DEFAULT_MAX_TEXT_OUTPUT_CELLS,
        DEFAULT_MAX_TEXT_OUTPUT_OBJECTS, DEFAULT_VALIDATION_LIMITS, DiagnosticFingerprint,
        Durability, EffectAccess, EffectConflict, EffectSet, Error, EvidenceDigest, EvidenceValue,
        ExecutionContext, ExecutionError, ExecutionLease, ExecutionLimits, FileFormat, ForwardOnly,
        History, HistoryLimits, IssueEvidence, IssueId, IssueLocation, IssueSeverity,
        JoinedSubEdits, JsonLimitKind, Lease, Length, LengthUnit, Limits, MergeChoice, Metadata,
        OwnedSource, Patch, PatchError, PatchLimits, PatchOperation, PlaceholderType, Position,
        Profile, RGBColor, ReadAt, RepairAvailability, Reservation, Resource, ResourceLimit,
        Result, Reversible, ReversibleOperation, ScopedReservation, ScopedWorkers, Selector,
        SequentialTextWriter, ShapeType, SheetTextLayout, SliceSource, SourceVersion, SpecCitation,
        SubEdit, SubEditConflict, SubEditJoinError, SubEditJoinFailure, TextObjectKind,
        TextOutputError, TextOutputLimit, TextOutputLimitKind, TextOutputOptions, TextOutputReport,
        ThreeWayMergeError, ThreeWayMergeFailure, ThreeWayMergePlan, UTF8_BOM, UTF16_BE_BOM,
        UTF16_LE_BOM, UTF32_BE_BOM, UTF32_LE_BOM, ValidateReport, ValidationCheck, ValidationIssue,
        ValidationLimitKind, ValidationLimits, ValidationReportError, VerticalPosition, atomic,
        binary, bom, bounded, budget, canonical_json, durability, edit, error, execution, hex,
        hex_fmt, hex_fmt_lower, id, language, metadata, mso_crc32, patch, producer, selector,
        shapes, sheet, simd, source, strip_bom, style, text_output, unit, validation, write_bom,
        xml, xml_slice,
    };
    #[cfg(any(unix, windows))]
    pub use litchi_core::{FileSource, FileVersionPolicy};
    #[doc(hidden)]
    pub use litchi_core::{XmlArenaBuilder, XmlSlice};

    // Re-export the smart-detection entry points beside the core vocabulary.
    #[cfg(litchi_unified)]
    pub use crate::detection_smart::{
        SourceLimits, detect_file_format, detect_file_format_from_bytes,
    };

    /// Detection re-exports — merges `litchi-core`'s signature detection with
    /// the umbrella's smart-detection entry points.
    pub mod detection {
        #[cfg(litchi_unified)]
        pub use crate::detection_smart::{
            DetectedFormat, SourceLimits, detect_file_format, detect_file_format_from_bytes,
            detect_format_from_reader, detect_format_smart,
        };
        #[cfg(all(
            any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
            any(unix, windows)
        ))]
        pub use crate::detection_smart::{PreparedDetection, detect_and_prepare};
        pub use litchi_core::detection::*;
    }
}

// Smart format detection (depends on per-format crates; can't live in litchi-core).
#[cfg(litchi_unified)]
pub mod detection_smart;

#[cfg(feature = "yaml")]
mod metadata_ext;

#[cfg(feature = "yaml")]
pub use metadata_ext::MetadataYaml;

/// Format-neutral repair reports
///
/// See [`ToleranceReport`] and [`File::tolerance_report`].
#[cfg(litchi_unified)]
pub mod tolerance;

/// Image processing and conversion module
///
/// Provides functionality to parse and convert Office Drawing formats
/// (EMF, WMF, PICT) to modern image standards (PNG, JPEG, WebP).
///
/// **Note**: This requires the `images` feature to be enabled.
#[cfg(feature = "images")]
pub mod images;

/// Spreadsheet vocabulary: the generic sheet traits, text workbooks and
/// formula evaluation.
#[cfg(feature = "sheet")]
pub mod sheet;

/// Markdown conversion
///
/// [`markdown::ToMarkdown`] converts a [`File`] holding a document or a
/// presentation, and its family views, to Markdown.
#[cfg(feature = "markdown")]
pub mod markdown;

/// Compound File Binary (CFB) container primitives.
#[cfg(feature = "cfb")]
pub mod cfb {
    pub use litchi_cfb::*;
}

/// Shared OLE property-set and metadata primitives.
#[cfg(feature = "ole")]
pub mod ole {
    pub use litchi_ole_common::*;
}

/// Legacy Word binary parser and writer (`.doc`).
#[cfg(feature = "doc")]
pub mod doc {
    pub use litchi_doc::{
        Action, ActiveContentField, ActiveContentFieldKind, AddressBlockCountryInclusion,
        AdvanceField, AdvanceFieldAdjustment, AdvanceFieldOperation, AllocatedCommand,
        AllocatedCommands, ApplyTo, Art, AssociatedStringSlot, AttachedGlossary, Attachment,
        AutoNumberAlignment, AutoNumberField, AutoNumberFieldKind, AutoSummaryRange,
        AutoSummaryState, AutoSummaryView, AutoTextField, AutoTextFieldKind, AutoTextListField,
        AutoTextListOption, AuxiliaryTableDefect, BarcodeField, Behavior, BidiOutlineField,
        BodyParagraphs, Bookmark, BookmarkDefect, BookmarkEntry, Border, BorderError, Borders,
        Bounds, BreakKind, Builder, BuiltInListTemplate, Cell, ChapterNumberSeparator,
        CharacterConditionalFormatting, CharacterFormatting, CheckBoxState, ChpDefect, Collection,
        Color, CommandBars, CommandId, CommandString, CommandStrings, Comment, CommentDefect,
        CommentEntry, Commit, CompareField, CompatibilityOptions, CompatibilityOptions60,
        CompatibilityOptions80, Control, CookieElement, CookieEntry, CookieErrorType, CpRange,
        CustomKinsokuLanguage, Customization, CustomizationData, DateTime, DdeField, DdeFieldKind,
        DdeRepresentation, Defect, Depth, Diagnostics, DisplayFieldRevision,
        DisplayFieldRevisionMark, Document, DocumentAssociatedStrings, DocumentAutoSummary,
        DocumentClassification, DocumentContextField, DocumentContextFieldKind,
        DocumentEmbeddedFonts, DocumentEventFlags, DocumentFeatureSet,
        DocumentFormatConsistencyMarks, DocumentId, DocumentInformationField,
        DocumentInformationFieldKind, DocumentMailMerge, DocumentPrintEnvironment,
        DocumentProperties, DocumentPropertiesBase, DocumentPropertyField, DocumentPropertyVersion,
        DocumentProtectionMode, DocumentRepairBookmarks, DocumentRmdThreading, DocumentRsids,
        DocumentSmartTag, DocumentSmartTags, DocumentStateToolbars, DocumentStatistics,
        DocumentStructuredTag, DocumentStructuredTags, DocumentTimestamp, DocumentTypography,
        DocumentVariableField, DocumentVbaSignatures, DofrArray, DofrChildMarker, DofrDivider,
        DofrDividerUnits, DofrFrame, DofrFrameKind, DofrListStyle, DofrListStyles, DofrPayload,
        DofrRecord, DofrScrollType, DofrSplitter, DofrType, DofrXstz, Dop95, Dop97, Dop2000,
        Dop2002, Dop2003, Dop2007, Dop2010, Dop2013, DopExtensionError, DopMth, DrawingGrid,
        DrawingKind, DrawingShape, DropCap, DropCapType, EQUATION_3_CLSID, Edit, EditOptions,
        EditProtection, EmbedField, EmbeddedFont, EncryptionKind, EncryptionProfile, Endnote,
        EndnotePlacement, Entry, Envelope, EquationContent, EquationDefect, EquationField,
        EquationKind, Error, ExtendedMetadata, ExternalIncludeField, ExternalIncludeOption, Field,
        FieldBoundary, FieldCandidate, FieldDescriptor, FieldEndFlags, FieldMapInfo, FieldMapping,
        FieldMarker, FieldMarkerValue, FieldStory, FieldStoryTable, FieldText, FieldType,
        FieldsTable, FileNameKey, FileNameKeyError, FileNameMetadata, FilterComparison,
        FilterCondition, FilterDataItem, FloatingPosition, Fnpi, FollowUpStatus, Font,
        FontAlignment, FontFamily, FontPitch, FontTable, Footnote, FootnotePlacement,
        FootnotePosition, FormFieldData, FormFieldDataKind, FormFieldTextKind,
        FormatConsistencyInfo, FormatConsistencyKind, FormatConsistencyMark,
        FormatConsistencyProperties, FormattingRevision, FormulaField, FrameAnchor, FrameHeight,
        FrameHorizontalAnchor, FrameHorizontalPosition, FrameTextFlow, FrameTextWrap,
        FrameVerticalAnchor, FrameVerticalPosition, GlossaryItem, GlossaryItemKind,
        GlossaryMetadata, GlossaryStyle, GlossaryTables, GoToButtonField, GrammarCookie,
        GrammarCookiePlc, GrammarCookieTable, GrammarCookieTables, HeaderFooter,
        HeaderFooterParagraph, HeaderFooterSlot, HeaderFooterType, HeaderKind, Hyperlink,
        HyperlinkAssociation, HyperlinkField, IfField, Image, ImageError, Importance,
        IncludeFieldKind, IndexEntryField, IndexEntryOption, IndexField, IndexOption, InfoField,
        KeyMap, KeyMapKind, KeyMaps, Kind, KinsokuLevel, LegacyAutoNumbering, LegacyBorderPosition,
        LegacyBorderStyle, LegacyFeatureSet, LegacyFormField, LegacyFormFieldKind,
        LegacyGrammarCookie, LegacyGrammarCookieTable, LegacyVersion, Leniency, LimitKind,
        LineNumberRestart, LineNumbering, LineSpacing, LinkField, LinkFormatting, LinkResultOption,
        ListLevel, ListNamesTable, ListNumberField, ListTables, ListTemplateCode,
        ListTemplateLanguageId, ListTemplateTable, MATH_TYPE_CLSID, MSO_ENVELOPE_CLSID,
        MSO_ENVELOPE_FIB_INDEX, MacroButtonField, MacroCommand, MacroCommands, MacroName,
        MacroNames, MacroSecurityMetadata, MailMergeConditionalControlField,
        MailMergeConditionalControlKind, MailMergeCounterField, MailMergeCounterKind,
        MailMergeDataField, MailMergeDestination, MailMergeDocumentType, MailMergeNextField,
        MailMergeRecipientField, MailMergeRecipientFieldKind, MailMergeType, Margins,
        MathBreakPlacement, MathJustification, MathSubtractionBreak, MergeDataSourceKind,
        MergeErrorCheck, MergeField, MergeFieldSwitch, MergeFileToken, Message,
        MessageDisplayProperties, Mode, MtefEquationObject, MutationError, Name, NilPicfAndBinData,
        NonPlcfFields, NoteNumberRestart, NoteNumberingRestart, NoteSettings, NumberFormat,
        NumberingRevision, NumberingRevisionMark, OdsoProperty, Offset, OpenOptions, Operation,
        OutlineDisplayLevel, Package, PackagePatch, PageGrid, PageGridMode, PageLayout,
        PageNumbering, PageOrientation, PaperSettings, PapxDefect, Paragraph, ParagraphBorder,
        ParagraphBorderStyle, ParagraphBorders, ParagraphConditionalFormatting,
        ParagraphFormatting, ParagraphListBinding, ParagraphShading, Password, Patch, Payload,
        PgpArray, PgpInfo, PgpOptions, PgpType, PhysicalJustification, Picture, PieceDefect, Pmfs,
        Pms, PrintDriver, PrintEnvironment, PrintField, PrivateField, PromptField, PromptFieldKind,
        ProofingEntry, ProofingFeature, ProofingRange, ProofingState, ProofingStateTable,
        ProofingStatus, ProofingTables, PropertyValue, Protection, ProtectionAuthorization,
        ProtectionAuthorizationError, ProtectionPolicy, ProtectionSettings, QuoteField, Range,
        Ranges, ReadingModePageLock, RecipientCollection, RecipientEntry, RecipientInfo,
        RecipientProperties, RecipientProperty, Reference, ReferenceField, ReferenceFieldKind,
        ReferenceFieldOption, ReferencedDocumentField, RepairBookmark, Reserved, ResolutionError,
        Result, Revision, RevisionBoundaries, RevisionKind, RevisionMark, RevisionMetadata,
        RevisionReason, Rfs, Role, Row, RsidDefect, Run, SavedByEntry, SavedByTable,
        SavedSelection, SavedView, SavedViewKind, SavedZoomKind, Section, SectionDefect,
        SectionRevisionMark, SecurityFlags, SelectionGeometry, SelectionStyle, Selector,
        Sensitivity, SequenceField, SetField, Shape, ShapeAnchor, ShapeField,
        ShapeHorizontalOrigin, ShapeKind, ShapeTextWrap, ShapeVerticalOrigin, ShapeWrapSide,
        SignatureName, SmartTagBookmarkInfo, SmartTagEntry, SmartTagOrigin,
        SmartTagRecognizerRange, SmartTagRecognizerState, SortColumnAndDirection, SortDirection,
        SourceLimitKind, SourceLimits, SourceLimitsBuilder, Spa, SprmDefect, StoryBlock,
        StoryBlockKind, StoryBlocks, StoryCharacterCounts, StoryIndexDiagnostics,
        StructuredTagAttribute, StructuredTagInfo, StructuredTagKind, StructuredTagName,
        StshifDefect, SttbfRfs, Style, StyleDefect, StyleDefinition, StyleFlags, StyleKind,
        StylePaneFormatFilter, StylePost2000, StyleReferenceField, StyleReferenceFieldOption,
        StyleRevision, StyleRevisionMark, StyleSheet, StyleSheetHeader, StyleSortMethod,
        StyleWriteError, StylesheetDefect, SubdocumentFileNameSelector, SubdocumentPatchError,
        SubdocumentReferenceSelector, SubdocumentSelectionError, SubdocumentSourceContext,
        SubdocumentSourceRanges, SubdocumentTablePatch, SubdocumentTableRange, SymbolField,
        TabAlignment, TabLeader, TabStop, Table, TableCharEntry, TableCharInfo,
        TableCharacterCache, TableDefinitionDefect, TableOfAuthoritiesEntryField,
        TableOfAuthoritiesEntryOption, TableOfAuthoritiesField, TableOfAuthoritiesOption,
        TableOfContentsEntryField, TableOfContentsEntryOption, TableOfContentsField,
        TableOfContentsOption, TableStyleCondition, Text, TextBox, TextBoxBreak, TextBoxBreakEntry,
        TextBoxBreakKind, TextBoxBreakTable, TextBoxBreakTables, TextBoxTightWrap, TextCodePage,
        TextFlow, TextLineEnding, TextRevision, TextServicesTables, ThreadingMessage,
        ToleranceReport, ToleratedDefect, Toolbar, ToolbarDelta, ToolbarWrapper,
        TypographyJustification, Uim, UimEntry, UimGuidTable, UimTable, UnknownRecord, User,
        UserDefinedHyperlink, UserDefinedHyperlinks, UserIdentityField, UserIdentityFieldKind,
        UserIdentityFormatting, VbaProjectStorage, Version, VersionedDocumentProperties,
        VerticalJustification, VerticalMargin, WebExportOptions, WebScreenSize, WordVbaSignature,
        Wpms, WriteError, WriteOptions, XString, annotation_bookmarks, body_text, bookmark,
        builder, captions, comment, count_shapes, embedded_object, equation,
        extract_drawing_shapes, extract_shape_text, extract_shapes, footnote, header_footer,
        hyperlink, image, leniency, ole_controls, package, paragraph, parts, raw, revision,
        route_slip, section, shape, source_backed, spaces, sprm, sprm_operations, table,
        tracked_revision, user_defined_hyperlinks, vba, vba_signature, word6, write, writer,
    };
}

/// Legacy PowerPoint binary parser and writer (`.ppt`).
///
/// This is the canonical low-level facade for the independently owned
/// `litchi-ppt` package. It is independent from [`doc`].
///
/// **Note**: This requires the `ppt` feature to be enabled.
#[cfg(feature = "ppt")]
pub mod ppt {
    pub use litchi_ppt::{
        Address, AdvanceMode, AdvisorRule, Anchor, AnimationPackage, AtomPlaceholderSize, Author,
        Authors, AutoShape, BaseKinsokuSettings, Bookmark, Broadcast, BroadcastProperties,
        Broadcasts, Builder, BuiltinId, BulletFlags, CFStyle, Catalog, CdAudio, CdTime, ClientData,
        ClientDataChild, ClientDataChildKind, ClientDataLimits, CodePage, Collection, ColorFollow,
        ColorIndex, ColorIndexKind, ColorMapping, ColorMappingKind, ColorMappingValues,
        ColorScheme, ColorSchemeAtom, ColorSchemeAtomKind, ColorSchemeIndex, Commit, ContainerKind,
        ContentMasterInfo, ContentMasterReference, Control, CurrentRecipient, CurrentUser,
        CustomTableStyles, CustomTableStylesPlacement, DateTimeFormatId, Defect, DefectLocation,
        Definition, Diagnostics, DiffFlags, DiffNode, DiffRecordHeaders, DiffTree10, DiffType,
        DimensionPolicy, DocBinaryTagExtension, DocBinaryTagExtension9, DocBinaryTagExtension10,
        DocBinaryTagExtension11, DocBinaryTagExtension12, DocDiffFlags, DocumentAtom,
        DocumentDimensions, DocumentInfo, DocumentProperties10, DocumentProperties12,
        DocumentStructure, DocumentTagExtensions, DrawAspect, Edit, EditOptions, ElementType,
        EmbedPreferences, EmbeddedFont, EmbeddedWav, EmbeddedXmlPackage, EncryptionKind,
        EnvelopeData, EnvelopePayload, EnvelopeSettings, EotMetadata, Error, EscherTextboxWrapper,
        ExternalObject, ExternalObjectDefect, Font, FontCollection, FontCollections,
        FontEmbeddingFlags, FontFacet, FontLimits, FontPackageLimits, FontPackageOptions,
        FontRevision, FontScope, FontSnapshot, FreeformGeometry, GeometryRect, GridSpacing, Guide,
        GuideOrientation, HeaderFooter, HeaderFooterDefaults, HeaderFooterDisplayText,
        HeaderFooterOptions, HeaderFooterParent, HeaderFooterParentOrdinal,
        HeaderFooterPlaceholder, HeaderFooterScope, HeaderFooters, HtmlDocumentSettings,
        HtmlPublishSettings, Hyperlink, HyperlinkExtension, Hyperlinks, Interaction,
        InteractionAction, InteractionJump, InteractionLimits, InteractionLinkTarget,
        InteractionTrigger, InteractiveInfoAtom, Kinsoku, KinsokuLanguage, KinsokuLevel,
        KinsokuSettings9, LegacyShapeAnimation, Leniency, LibraryUrl, LimitKind, LinkInfo,
        LinkedAudio, LinkedAudioKind, MAX_PICTURE_BULLET_INDEX, MAX_TEXT_BYTES, MSO_ENVELOPE_CLSID,
        MacroNameAtom, MainMasterDiffFlags, MainMasterMetadata12, MainMasterTextStyles,
        MainMasterTextStylesSource, MasterTextPropLevels, MasterTextPropRun, Media, MetacharKind,
        Metadata, ModifyPassword, Movie, MovieKind, MsoAttachment, MsoEnvelope, MsoEnvelopeText,
        MsoEnvelopeVersion, MsoFollowUpStatus, MsoImportance, MsoPropertyValue,
        MsoRecipientCollection, MsoRecipientProperties, MsoRecipientProperty, MsoSecurityFlags,
        MsoSensitivity, NamedShow, NamedShows, NewPlaceholder, NoZoomViewInfo, NonZoomViewKind,
        NormalViewSet, NormalViewSetInfo, NormalViewSetPayload, NotesTextViewInfo,
        OFFICE_ART_CLIENT_DATA_RECORD_TYPE, Object, ObjectSubtype, ObjectType, OpenOptions,
        OutlineSorterViewInfo, OutlineSorterViewInformation, OutlineTextBody, OutlineTextRef,
        Package, ParagraphAlignment, ParagraphFontAlignment, ParagraphRun, ParagraphRunFormatting,
        ParagraphTabAlignment, ParagraphTabStop, ParagraphTextDirection, ParsedComment,
        ParsedCustomShow, ParsedSlideComments, ParsedSlideTiming, Patch, PersistDefect,
        PersistMapping, PersistPtrHolder, PhotoAlbumFrameShape, PhotoAlbumLayout,
        PhotoAlbumSettings, PictureBullet, PictureBulletChange, PictureBulletChangeKind,
        PictureBulletCollection, PictureBulletLimits, PictureBulletPackageLimits,
        PictureBulletRevision, PictureBulletSnapshot, PictureBulletType, Placeholder,
        PlaceholderAtom, PlaceholderContext, PlaceholderEntry, PlaceholderKind, PlaceholderLimits,
        PlaceholderProjection, PlaceholderSize, PlaceholderType, PowerPoint40Defect,
        PowerPoint95Defect, Presentation, PresentationAdvisorSettings,
        PresentationPlaceholderEntry, PresentationShapeFlagEntry,
        PresentationShapeProgrammableTagsEntry, PrintColorMode, PrintOptions, PrintTarget,
        PrivacySettings, ProgBinaryTag, ProgBinaryTagVersion, ProgStringTag, ProgTag,
        ProgTagLimits, ProgTagScope, ProgTags, Ratio, RecolorBitmapType, RecolorBrush,
        RecolorEntry, RecolorHatch, RecolorInfo, RecolorLimits, RecolorPattern, RecolorSource,
        Record, RecordFramingDefect, RecordParser, RecordPayload, RecordType, Reference,
        ReviewingToolbarStates, SchemeColor, Scope, ScopedHeaderFooterDisplayText, ServerId, Shape,
        ShapeBinaryTag, ShapeBinaryTagPayload, ShapeBinaryTagVersion, ShapeChecksums, ShapeDefect,
        ShapeDiffFlags, ShapeFlagEntry, ShapeFlagLimits, ShapeFlagProjection, ShapeFlags,
        ShapeFlags10, ShapeInteractionEntry, ShapeMetadata, ShapePathType, ShapeProgrammableTag,
        ShapeProgrammableTagLimits, ShapeProgrammableTags, ShapeProgrammableTagsEntry,
        ShapeProperties, ShapeStringTag, ShapeStyleAtom, ShapeTextInteractionEntry, ShapeType,
        Slide, SlideAtomsSet, SlideBinaryTagExtension, SlideBinaryTagExtension9,
        SlideBinaryTagExtension10, SlideBinaryTagExtension12, SlideCreationEntry, SlideData,
        SlideDiffFlags, SlideDirectory, SlideDirectoryEntry, SlideExtension, SlideFactory,
        SlideInfo, SlideListDefect, SlideListTable10, SlideRoundTripMetadata12, SlideShowFlags,
        SlideShowSettings, SlideSizeType, SlideSyncLimits, SlideSyncRevision, SlideSyncSnapshot,
        SlideTagExtensions, SlideViewInfo, SlideViewInformation, SlideViewPreferences, Slip,
        SmartTag, SmartTagDefinition, SmartTagIndex, SmartTagProperty, SmartTagStore, SmartTagType,
        Sound, SoundAction, SourceBackedPackage, SourceLimitKind, SourceLimits,
        SourceLimitsBuilder, SpeakerNotes, SpellingFlags, StyleTextPropAtom, Summary,
        Synchronization, SystemTime, TabAlign, TabStop, TableDiffFlags, Target, Text,
        TextAlignment, TextBodyInteractions, TextBookmark, TextBox, TextCFException, TextCFRun,
        TextCharacterExtension9, TextCharacterExtension10, TextDefaultsExtension9,
        TextDefaultsExtension10, TextDiffFlags, TextDirection, TextFontAlign, TextInteraction,
        TextInteractionLimits, TextMasterStyle, TextMasterStyleExtension9,
        TextMasterStyleExtension9Level, TextMasterStyleExtension10, TextMasterStyleLevel,
        TextMetachar, TextPFException, TextPFRun, TextParagraphExtension9, TextProp,
        TextPropCollection, TextPropDefect, TextPropType, TextRange, TextRuler, TextRulerLevel,
        TextRun, TextRunExtractor, TextRunFormatting, TextSIException, TextSIRun,
        TextSpecialInfoDefaults, TextSpecialInfoExtension9, TextSpecialInfoExtension11,
        TextSpecialInfoRuns, TextStyleExtension9, TextStyleExtension9Run, TextStyleExtension10,
        TextStyleExtension11, TextTabStop, TextType, ThemeKind, ThemePackage, Timeline,
        ToleranceReport, ToleratedDefect, TransitionDirection, TransitionInfo, TransitionSpeed,
        TransitionType, UnknownRecord, UpdateMode, UserEditChainDefect, VersionedTextDefaults,
        VersionedTextMasterStyles, Video, ViewBarState, ViewKind, ViewOrigin, WebFrameColors,
        WebOutput, WebScreenSize, WideColor, WmfBrushStyle, WmfHatchStyle, WrapFlags, WriteError,
        ZoomViewInfo, animation, bookmark_summary, broadcast, builder, chart, client_anchor,
        client_data, color_scheme, comments, current_user, diagram, document_atom,
        document_comparison, document_properties, document_structure, embedded, envelope,
        envelope_data, equation, escher_textbox, external_media, font, header_footer, html_publish,
        hyperlink, kinsoku, leniency, main_master, master, master_layout, master_style,
        modify_password, named_shows, non_zoom_view, odraw, outline_text, package,
        parse_default_text_ruler, parsers, persist, picture_bullets, placeholder_atom,
        powerpoint40, powerpoint95, presentation, presentation_advisor, print_options, privacy,
        prog_tag_extensions, prog_tags, raw, recolor, records, routing_slip, shape_flags,
        shape_programmable_tags, shapes, slide, slide_extension, slide_order, slide_round_trip,
        slide_show_settings, slide_sync, smart_tags, sound_collection, style_text_prop, text,
        text_bookmark, text_edit, text_extensions, text_format_exception, text_interaction,
        text_metachar, text_prop, text_ruler, text_run, text_si_exception, text_special_info,
        theme, transition, validate_source, validation, view_info, view_set_info, writer,
    };
    #[cfg(feature = "encryption")]
    pub use litchi_ppt::{EncryptionEntropy, EncryptionProfile};
    #[cfg(feature = "vba-inspection")]
    pub use litchi_ppt::{
        VbaInfo, VbaProjectCompression, VbaProjectError, VbaProjectLimits, VbaProjectStorage,
        vba_info,
    };
}

/// Legacy Excel BIFF parser and writer (`.xls`).
///
/// This is the canonical low-level facade for the independently owned
/// `litchi-xls` package. It is independent from [`doc`].
///
/// **Note**: This requires the `xls` feature to be enabled.
#[cfg(feature = "xls")]
pub mod xls {
    pub use litchi_xls::{
        AUTO_FILTER12_RECORD_TYPE, AnchorBehavior, AnchorPoint, AutoFilter12Criterion,
        AutoFilter12DateGroup, AutoFilter12DateLevel, AutoFilter12DifferentialFormat,
        AutoFilter12DynamicType, AutoFilter12FormatKind, AutoFilter12Icon, AutoFilter12IconSet,
        AutoFilter12Operator, AutoFilter12Value, AxesUsed, AxesUsedCount, AxisGroupPosition,
        AxisParent, BackgroundImage, BackgroundImageFormat, Backup, BookExt, BookExtConditional11,
        BookExtConditional12, BopPop, BopPopCustom, BopPopSplit, BopPopSubtype, BorderSide,
        BorderStyle, Builder, BuiltInFunctionCategories, BuiltInName, CUsr, CacheRow,
        CachedDiskHeader, CachedValue, CalculationMode, CbUsr, Cell, CellAlignment, CellBorders,
        CellCursor, CellFill, CellFormatDefect, CellWatch, Chart3d, ChartRgb,
        ChartSheetCustomViewBegin, CheckState, ClipboardFormat, Color, Column, Commit,
        CompatibilityProfile, ConditionalAlignment, ConditionalBorder, ConditionalComparison,
        ConditionalExtension, ConditionalFont, ConditionalFormatRange, ConditionalFormatting,
        ConditionalFormatting12, ConditionalNumberFormat, ConditionalPattern,
        ConditionalProtection, ConditionalRule, ConditionalRule12, ConditionalRule12Kind,
        ConditionalRuleKind, ConditionalStyle, Consolidation, ConsolidationBuiltInName,
        ConsolidationFile, ConsolidationFunction, ConsolidationRange, ConsolidationSource, Control,
        CrtLayout12, CrtLayout12A, CrtLayout12Mode, CubeFunction, CustomViewHiddenRows,
        CustomViewNoteDisplay, CustomViewTopLeft, DataBinding, DataLabExt, DataLabExtContents,
        DataMarkerKind, DataTable, DataTableInputCell, DataTableKind, DataTableRange,
        DataValidationErrorStyle, DataValidationFormula, DataValidationImeMode, DataValidationKind,
        DataValidationOperator, DataValidationRange, DataValidationRule, DataValidationSettings,
        DateSystem, DbCellRecord, Defect, DefinedName, DefinedNameFutureRecords, DefinedNameKind,
        Diagnostics, DifferentialFormat, DifferentialFormatId, DocRoute, DropDownStyle, Edit,
        EditBoxValidation, EditError, EditOptions, EffectiveExtendedFormat, EmbeddedObjectDraft,
        EmbeddedPayload, EncodingDefect, EncryptionEntropy, EncryptionKind, EncryptionProfile,
        EntExU2, Error, ErrorBarDirection, ErrorBarSource, ErrorValue, ExtProp, ExtendedFormat,
        ExtendedFormatApplications, ExtendedFormatKind, ExternalLinkLimitKind, ExternalLinkLimits,
        ExternalTableField, ExternalTableMetadata, ExternalTableVersion, ExternalWorkbook,
        FactoidDisplay, Fbi, FileLock, FileLockPurpose, FillPattern, FixedPoint, Font, FontCharset,
        FontEscapement, FontFamily, FontScaleBasis, FontUnderline, ForceFullCalculation,
        FormControl, Formatting, FormattingDefect, FormulaErrorChecks, FormulaErrorFeature,
        FormulaErrorHeader, FormulaErrorRange, FormulaMetadata, FtCblsData, FtCf, FtCmo, FtEdoData,
        FtGboData, FtLbsData, FtPictFmla, FtPioGrbit, FtRboData, FtSbs, FullColorExt,
        FullColorType, FunctionGroups, GridSet, HeaderFooter, HeaderFooterPicture, HiddenMemberSet,
        HorizontalAlignment, HtmlFormatting, IndexedRow, InterfaceEnd, InterfaceHdr, KpiProperty,
        Layout, LbsDropData, LbsItem, Leniency, LimitKind, LinkUpdateMode, Links,
        ListBehaviorClass, ListColumnId, ListObject, ListObjectColumn, ListObjectFeatureVersion,
        ListObjectId, ListObjectRange, ListObjectSourceMetadata, ListObjectStyleOptions,
        ListSelectionType, ListTotalAggregation, LoadMode, Map, MapId, MapInfo, MarkerFormat, Mdb,
        MdtInfo, MdtInfoFlags, MdxKpi, MdxMetadata, MdxMetadataDir, MdxMetadataRecord, MdxProp,
        MdxSet, MdxSetSortOrder, MdxTuple, MultithreadedCalculation, Name, NameBody, NameFnGrp12,
        NamePublish, NameScope, NamespaceDeclaration, NumberFormat, ObjSubrecord,
        ObjectDisplayMode, ObjectLink, ObjectLinkTarget, ObjectType, OlapSequence, OleDbConnection,
        OleObjectRecord, OpaqueListObjectFeature, OpaqueListObjectFutureRecord,
        OpaqueRevisionRecord, OpaqueXml, OpenOptions, Package, PageBreak, PageFieldEntry,
        PageSetup, Palette, PaletteDefect, Patch, PhoneticAlignment, PhoneticFormat, PhoneticInfo,
        PhoneticRange, PhoneticRun, PhoneticString, PhoneticType, PivotAdditionalExtension,
        PivotAxis, PivotAxisField, PivotCache, PivotCacheDateGroupUnit, PivotCacheDateGrouping,
        PivotCacheDateTime, PivotCacheDiscreteGrouping, PivotCacheError, PivotCacheField,
        PivotCacheGrouping, PivotCacheItem, PivotCacheNumericGrouping, PivotDataItem,
        PivotFieldOlapExt, PivotFunction, PivotHierarchy, PivotHierarchyAxis, PivotItemOlapFlags,
        PivotItemType, PivotLayoutLine, PivotPageItemOlapExt, PivotPageSelection, PivotQueryTag,
        PivotSourceType, PivotTable, PivotViewDef, PivotViewEx9, PivotViewExtension,
        PivotViewField, PivotViewFieldExtension, PivotViewItem, PivotViewOlapHeader, PlotGrowth,
        PrintComments, PrintErrors, PrintOrder, PrintOrientation, PrintRowCol, PrintSetup,
        PrinterDriverData, QueryParameter, QueryParameterType, QuerySource, QueryTable,
        REVISION_LOG_STREAM_NAME, ReadingOrder, RecipName, ReferenceMode, Result, Revision,
        RevisionCellContent, RevisionCellLocation, RevisionCellRange, RevisionChange,
        RevisionHeader, RevisionLog, RevisionRecordHeader, RevisionType, RichTextStream,
        RoutingDelivery, Row, RowBlock, RowBlockIndex, RrInsertSh, RrTabId, RrdChgCell,
        RrdChgCellRevision, RrdConflict, RrdHead, RrdInfo, RrdInsDel, RrdInsDelRevision, RrdMove,
        RrdMoveRevision, RrdRenSheet, RrdUserView, SXViewLink, Scenario, ScenarioCell,
        ScenarioManager, ScenarioRange, Schema, SchemaId, Scl, SerAuxErrBar, SerAuxTrend, Shape,
        ShapeColor, ShapeFill, ShapeKind, ShapeLine, ShapePropsStream, ShapeText, ShapeTextRun,
        ShapeWrite, SharedStringBucket, SharedStringDefect, SharedStringFormatRun,
        SharedStringIndex, SharedStringProperties, Sheet, SheetAnchor, SheetCustomView,
        SheetCustomViewBegin, SheetCustomViewEnd, SheetDefect, SheetExt, SheetExtOptional,
        SheetKind, SheetMetadata, SheetNameDefect, SheetReference, SheetVisibility, ShortDtr,
        SourceBackedCell, SourceBackedError, SourceBackedLimits, SourceBackedOptions,
        SourceBackedWorkbook, SourceBackedWorksheet, SourceBackedWorksheetDescriptor, SourceLimits,
        SourceLimitsBuilder, StyleCategory, StyleExt, StyleTables, SupportingBook,
        TableAutoFilter12, TableStyle, TableStyleElement, TableStyleRegion, TableStyles,
        TextCodePage, TextDelimiter, TextField, TextFieldFormat, TextPropsStream, TextQuery,
        TextRotation, Theme, ThemeColor, ToleranceReport, ToleratedDefect, Toolbar, ToolbarSet,
        TrendlineKind, USER_NAMES_STREAM_NAME, UserCheck, UserEntry, UserGuid, UserNames,
        UserNamesLimits, UsesElfs, UsrExcl, UsrInfo, ValueMatrix, VbaMetadata, VbaProjectStorage,
        VerticalAlignment, Visibility, VisualData, WeakEncryptionPolicy, WebColumnType,
        WebDefaultValue, WebEditMode, WebFieldInfo, WebInvalidCell, WebPageType, WebPub,
        WebPubRange, WebReadingOrder, WebSourceType, WebTableField, WebTableMetadata, Workbook,
        WorkbookCalculation, WorkbookCustomView, WorkbookDefect, WorkbookEnvironment, WorkbookView,
        WorkbookWindow, Worksheet, WorksheetCalculation, WorksheetDefect, WorksheetIndexRecord,
        Wrapper, WriteAccess, WriteAccessEncoding, XPath, XfBorder, XfColor, XfColorSource, XfExt,
        XfFontScheme, XfFontWeight, XfGradient, XfGradientStop, XfProperties, XfProperty,
        XmlColumnMapping, XmlDataType, XmlTableField, XmlTableMetadata, autofilter, biff4, biff5,
        builder, cell_style, cell_values, chart, comments, compatibility, drawing_metadata,
        formula_expr, formula_metadata, hyperlinks, layout, mdx_metadata, merged_cells, ole_object,
        package, picture_compression, pivot_table, pivot_view, protection, raw, real_time_data,
        records, revision_log, revision_records, shapes, shared_formula, sheet_features,
        sheet_name, sheet_visibility, source_backed, source_limits, toolbar, user_names,
        validation, view, workbook, worksheet, writer, xml_map,
    };
}

/// Shared DrawingML chart and diagram vocabulary.
///
/// This is the concise, host-neutral facade for drawing types shared by OOXML
/// documents, presentations, and workbooks.
///
/// **Note**: This requires the `drawingml` feature to be enabled.
#[cfg(feature = "drawingml")]
pub mod drawing {
    pub use litchi_drawingml::*;
}

/// WordprocessingML (`.docx`) package and semantic APIs.
#[cfg(feature = "docx")]
pub mod docx {
    #[cfg(feature = "encryption")]
    pub use litchi_docx::encryption;
    pub use litchi_docx::{
        ActiveContent, ActiveContentKind, Advance, AdvanceAdjustment, AdvanceOperation, Art,
        AutoNumber, AutoNumberKind, AutoText, AutoTextKind, AutoTextList, AutoTextListOption,
        Barcode, Bibliography, BibliographyFieldSpec, BibliographyFilter, BibliographySource,
        BibliographySourceStore, BibliographySourceValue, BidiOutline, Block, BlockContentControl,
        BlockKind, Blocks, Border, Borders, Builder, Cell, CellProperties, CellRevisionKind,
        ChapterSep, Checksum, Citation, CitationFieldSpec, CitationSource, Collapsed, Collection,
        Color, ColorScheme, ColorSchemeIndex, ColorSchemeMapping, ColorSchemeSlot, Comment,
        Compare, CompatFlag, CompatibilityOption, CompatibilitySetting, ConflictKind, Conformance,
        ContentControlDefect, ContentControlType, Context, ContextKind, CountryInclusion,
        DataBinding, DataSourceObject, DataType, Database, Date, DateError, Dde, DdeFormat,
        DdeKind, Defect, Definition, Destination, Display, Document, DrawingDefect, Effect,
        Effects, Element, Embed, Emu, EndnotePos, Endnotes, Equation, Error, Extended, Extension,
        ExtensionList, Field, FieldDefect, FieldMap, FieldMappingType, FootnotePos, Footnotes,
        Format, FormattingAllowed, Formula, GoToButton, GridType, Hyperlink, IdMapping, If,
        ImageFormat, ImageWatermark, ImageWatermarkAnchor, ImageWatermarkPart, Include,
        IncludeKind, IncludeOption, Index, IndexEntry, IndexOrder, IndexedBlock, Info, Information,
        InformationKind, Inline, InlineHyperlink, InlineKind, Instance,
        LEGACY_WORD_BIBLIOGRAPHY_NAMESPACE, LegacyForm, LegacyFormKind, Leniency, Level,
        LineNumberRestart, LineSpacing, Link, LinkFormat, LinkResult, ListNumber, ListType,
        MAX_BIBLIOGRAPHY_DEPTH, MAX_BIBLIOGRAPHY_SOURCES, MAX_BIBLIOGRAPHY_TEXT_BYTES,
        MAX_BIBLIOGRAPHY_VALUES, MAX_BIBLIOGRAPHY_XML_BYTES, MAX_DATE_BYTES,
        MAX_LANGUAGE_TAG_LENGTH, MAX_OLE_PAYLOAD_BYTES, MAX_SETTINGS_XML_BYTES,
        MAX_SETTINGS_XML_DEPTH, MAX_SETTINGS_XML_NODES, MAX_SMART_ARTS, MAX_SMART_TAG_NAME_CHARS,
        MAX_SMART_TAG_NAMESPACE_URI_CHARS, MAX_SMART_TAG_URL_CHARS, MAX_WATERMARK_IMAGE_BYTES,
        MacroButton, MainDocumentType, Margins, Merge, MergeControl, MergeControlKind,
        MergeCounter, MergeCounterKind, MergeData, MergeNext, Metadata, MultiLevel, Note,
        NoteNumberFormat, NoteNumberRestart, NoteNumberingProperties, NoteNumberingRestart,
        NotePosition, NumberingDefect, OOXML_BIBLIOGRAPHY_NAMESPACE, OfficeMath,
        OfficeMathParagraph, OffsetFrom, OpaqueBlock, OpaqueExtension, OpaqueInline,
        OpaqueRunContent, OpenOptions, OpenPolicy, Override, Package, PageNumberFormat,
        PageOrientation, PageSize, Paragraph, ParagraphAlignment, ParseCompatFlagError,
        ParseFormatError, ParseMultiLevelError, ParseNoteNumberFormatError, ParseNotePositionError,
        PartLocation, Person, PictureBullet, Presence, Print, Private, Prompt, PromptKind,
        ProofState, ProofingState, Property, Protection, ProtectionType, Quote,
        RECIPIENT_CONTENT_TYPE, Reaction, ReactionInfo, ReactionUser, Recipient, RecipientKind,
        Recipients, Reference, ReferenceKind, ReferenceOption, RelationshipId, RelationshipIds,
        Restart, Result, RevisionContentControl, RevisionDefect, RevisionKind, RevisionMetadata,
        Row, RowRevisionKind, Run, RunBreak, RunBreakClear, RunBreakType, RunContent,
        RunProperties, RunUnderline, RunUnderlineColor, STRICT_OOXML_BIBLIOGRAPHY_NAMESPACE,
        Section, SectionColumn, SectionColumns, SectionDefect, SectionDocumentGrid,
        SectionHeaderFooterPart, SectionHeaderFooterReference, SectionLineNumbering,
        SectionPageNumbering, SectionPaperSource, SectionProperties, SectionTextDirection,
        SectionVerticalAlignment, Sections, SemanticLimits, Sequence, Set, Settings,
        SettingsDefect, Shape, SmartTagType, Source, SourceCacheLimits, SourceLimitKind,
        SourceLimits, SourceReadPolicy, Statistics, StreamingDocumentError,
        StreamingDocumentErrorSource, StreamingDocumentLimits, StreamingDocumentWriter, Style,
        StyleDefect, StyleOption, StyleReference, SubDocument, Suffix, Switch, Symbol, Table,
        TableBorder, TableBorderStyle, TableBorders, TableCellMergeRevisionState, TableOfContents,
        Target, TextDefect, TextPiece, ThemeFontLanguages, Toa, ToaEntry, Toc, TocEntry,
        TocLevelRange, ToleranceReport, ToleratedDefect, UnderlineStyle, UserIdentity,
        UserIdentityFormat, UserIdentityKind, VMergeState, Variable, Variables, View, VmlShapeKind,
        VmlShapePosition, Watermark, WatermarkLayout, ZOrder, alt, attached_template, bibliography,
        bookmark, builder, chart, color, comment, compose, content_control, count_characters,
        count_characters_no_spaces, count_words, custom_xml, document, document_variables, drawing,
        estimate_line_count, estimate_page_count, field, font, footnote, format,
        generate_styles_xml, glossary, header_footer, hyperlink, image, ink,
        is_bibliography_namespace, is_bibliography_node, is_bibliography_root, leniency, list,
        load_modern_comment_metadata, mail_merge, math, metadata, modern_comments, numbering,
        object, opc, package, paragraph, parse_bibliography_source_store, parse_comments_extended,
        parse_comments_extensible, parse_comments_ids, parse_numbering, parse_people,
        parse_settings_mail_merge, parse_variables, parts, properties, redact, revision, ribbon,
        run_effects, run_symbols, sanitize, section, settings, smart_tag, smartart, source_backed,
        statistics, store_modern_comment_metadata, story_hyperlinks, streaming, styles, table,
        task_panes, template, textbox, theme, validate_smart_tag_type, validation, variables, web,
        web_extensions, write_comments_extended, write_comments_extensible, write_comments_ids,
        write_people,
    };
    #[cfg(feature = "vba-inspection")]
    pub use litchi_docx::{vba, vba_project};
}

/// PresentationML (`.pptx`) package and semantic APIs.
#[cfg(feature = "pptx")]
pub mod pptx {
    pub use litchi_pptx::{
        Action, Anchor, AnchorKind, Assign, AuthorPart, Authors, Change, ChangeCommand, Changes,
        Commit, CommonTimeNode, ConditionEvent, ConditionTarget, Details, Diagnostics,
        DiagramBuild, DiagramBuildType, Direction, Duration, Edit, Effect, EffectInstance, Entry,
        Event, EventFilter, Fill, Graph, GraphicBuild, GraphicBuildMode, GraphicChartBuildType,
        GraphicDiagramBuildType, GroupId, History, Instance, MAX_TIMING_MILLISECONDS, Metadata,
        MotionFraction, NamespaceDeclaration, NextAction, NormalizedTime, OleChartBuild,
        OleChartBuildType, OpaqueXml, ParagraphBuild, ParagraphBuildType, ParagraphTemplate, Part,
        Patch, Payload, Position, PresetClass, PresetTimeNode, PreviousAction, Progress, Reaction,
        Repeat, Reply, Restart, RuntimeTrigger, Schedule, Sequence, SequenceContext, Speed, Status,
        SyncBehavior, TemplateTimeNode, TimeCondition, TimeFilter, TimeNodeType, TimePoint,
        TimingChild, TimingNode, TimingNodeKind, TimingTree, Title, Undo, User, authoring,
        find_modern_comment, find_modern_comment_author, find_modern_comment_reply,
        load_modern_comment_authors, load_modern_comment_changes, load_modern_comment_extensions,
        load_modern_comment_graph, load_modern_comment_reply_extensions, load_modern_comments,
        parse_package_slide, parse_package_slide_with_tolerance,
        validate_modern_comment_author_references,
    };
    pub use litchi_pptx::{
        Author, AuthorPresenceSnapshot, AuthoredSlideLayout, AuthoredSlideMaster, Bookmark,
        BrowserSupport, Chart, ChartDefect, ChartInfo, ChartSeries, ChartType, CodecLimitKind,
        Color, ColorKind, Comment, CommentDefect, CommentThreadingSnapshot, Comments,
        CommonSlideView, CommonView, Conformance, Data, Defect, DurablePatchFormat, Error,
        Extension, ExtensionList, Fade, GradientStop, GradientType, GridSpacing, Guide,
        GuideOrientation, HtmlPublish, HtmlTarget, Hyperlink, ImageFormat, Jump, Kind, Leniency,
        LimitKind, List, MAX_SHAPE_PROPERTIES_REPLACEMENTS, MAX_SHAPE_TEXT_REPLACEMENTS,
        MAX_SOURCE_BACKED_SLIDE_BATCH, MIN_MASTER_OR_LAYOUT_ID, MarkupDefect, NormalView,
        OpaqueExtension, OpenOptions, OpenPolicy, OutlineSlide, OutlineView,
        PLACEHOLDER_TYPE_EXTENSION_URI, Package, ParentComment, PatternType, Picture, PictureStyle,
        PlaceholderKind, PlaceholderSpec, PlaceholderTypeExtension, Point, Poster, PresenceInfo,
        Presentation, PresentationDefect, Print, PrintColorMode, PrintOutput, Properties, Ratio,
        Resource, RestoredPane, Result, Setting, ShapeDefect, ShapePropertiesReplacement,
        ShapeTextReplacement, ShapeTransferRefusal, Show, ShowExtension, ShowMode, SimpleView,
        Slide, SlideBackground, SlideCopyRefusal, SlideLayout, SlideLayoutKind, SlideLikeView,
        SlideMaster, SlideOrderRefusal, SlideRemovalRefusal, SlideSelection, SorterView,
        SourceBackedPresentation, SourceImage, SourceImageDescriptor, SourceImageTarget,
        SourceLimitKind, SourceLimits, SourceSlide, SourceSvgDescriptor, SourceSvgImage,
        SplitterState, StreamingPresentationLimits, StreamingPresentationOptions,
        StreamingPresentationScratchLimits, StreamingPresentationWriter, StreamingSlideWriter,
        Target, TextBoxSpec, TextFormat, ThreadingInfo, TimingDefect, ToleranceReport,
        ToleratedDefect, Transform, TransitionDefect, Trigger, Trim, ViewDefect, ViewKind,
        ViewProperties, Web, WebColor, WebScreenSize, actions, animations, backgrounds, builder,
        change_tracking, chart, comments, cross_slide_copy, custom, diagnostics,
        find_presentation_comment, find_presentation_comment_author, font, format, hyperlinks,
        ink_actions, laser, leniency, load_presence, load_presence_snapshot,
        load_presentation_comments, load_presentation_comments_strict,
        load_presentation_comments_with_tolerance, load_presentation_properties,
        load_presentation_properties_with_tolerance, load_threading, load_threading_snapshot,
        load_view_properties, load_view_properties_with_tolerance, master_layout, media_parts,
        metadata, model3d, modern_comments, notes, opc, opened, package, parse_comment_authors,
        parse_slide_comments, parse_slide_comments_strict, parse_slide_comments_with_tolerance,
        parts, presentation, presentation_properties, shape, slide, slide_copy, slide_removal,
        source, table, tag, time, transition, validation, view_properties, web,
        write_comment_authors, write_slide_comments, writer,
    };
    #[cfg(feature = "encryption")]
    pub use litchi_pptx::{
        EncryptionLimits, EncryptionMode, EncryptionPassword, EncryptionPolicyError,
        PackageEncryption, encryption,
    };
}

/// SpreadsheetML (`.xlsx`) package and semantic APIs.
#[cfg(feature = "xlsx")]
pub mod xlsx {
    #[cfg(feature = "encryption")]
    pub use litchi_xlsx::encryption;
    #[cfg(feature = "equation")]
    pub use litchi_xlsx::equation_objects;
    pub use litchi_xlsx::{
        ActiveTab, Address, AlternateUrl, AlternateUrls, Area, Aspect, Association, At, Axis,
        Binary, Calendar, CatalogDefect, Cell, CellDefect, CellReference, CellType,
        CellWatchConformance, CellWatchReference, CellWatches, Cells, Change, Collection, Color,
        ColorRole, ColorScale, Column, ColumnAt, ColumnEditBlock, ColumnIndex, Columns, Comment,
        Comments, CommentsPart, Commit, Component, Condition, Conflict, ConflictSet, Conformance,
        Content, ContentPartSelector, Control, ControlProperties, ControlSet, Controls, Copies,
        Custom, CustomData, CustomDataLimits, CustomDataPart, CustomDataSnapshot, Customs, DataBar,
        DataConsolidation, DataModel, DataModelDefinition, DataModelEditOptions, DataModelLimits,
        DataModelOpaqueXml, DataModelPayload, DataModelRelationship, DataModelSnapshot,
        DataModelTable, Date, DateGroup, DateSystem, Dde, DdeItem, DdeValue, DdeValueType,
        DdeValues, DefaultsEditBlock, Defect, DefinedName, Definition, Descriptor, Differential,
        DifferentialRef, Direction, Dpi, DurablePatch, Dynamic, DynamicType, Edit, EditBlock,
        EditOptions, Entry, Error, ErrorMode, ErrorValue, ExtensionList, Extents, FirstPage, Fit,
        Flavor, Font, FontChange, Formatting, Formula, Function, FutureMetadata, Graph, Grouping,
        Height, HeightAt, History, HistoryLimits, Hyperlink, HyperlinkReference, IconSet,
        IconSet14, Icons, IgnoredError, IgnoredErrorRangeReference, IgnoredErrorType,
        IgnoredErrors, IgnoredErrorsExtension, IndexedCells, InputCell, Item, ItemSource,
        JoinError, JoinFailure, JoinNormalization, Kind, Leniency, LexicalError, LimitKind, Link,
        ListSource, LoadedControl, LocalStyle, Margins, Marker, Measure, Mention, MergeChoice,
        MergeEditBlock, MergeLimits, Metadata, MetadataBehavior, MetadataBlock, MetadataRecord,
        MetadataType, Mode, Name, NameError, NamedColor, NewSheet, Number, NumberFormat,
        ObjectAnchor, Ole, OleItem, OleObject, OleObjectAnchor, OleObjectConformance,
        OleObjectMarker, OleObjectProperties, OleObjectRelationshipKind, OleObjectResource,
        OleObjectTarget, OleObjectUpdate, OleObjects, OpaqueMetadataExtension, OpenOptions,
        Operator, OptionalPageSetupDefect, Order, Orientation, Outline, OutlineAt,
        OutlineProperties, Package, PackageChange, PageMargin, Paper, ParseRgbError, Patch,
        Payload, People, PeoplePart, Period, Persistence, Person, PhoneticAlignment,
        PhoneticProperties, PhoneticType, Picture, PivotCellAddress, PivotCellType, PivotRowView,
        PivotTableDataDiagnostic, PivotTableDataView, PivotTableSelector, PivotTableServerFormats,
        PivotTableView, PivotValueCellExtraView, PivotValueCellView, PreviewImage, PrintOptions,
        Properties, Property, PropertyObject, ProtectedRange, ProtectedRangeCollection,
        ProtectedRangeSource, Protection, ProtectionPasswordVerifier, ProtectionRangeReference,
        ProtectionRangeReferenceKind, ProtectionRangeSqref, QUERY_TABLE_CONTENT_TYPE,
        QUERY_TABLE_RELATIONSHIP_TYPE, REFRESH_INTERVALS_NAMESPACE, Range, RangeError,
        RangeReference, RecordIndex, Rect, Reference, ReferenceMode, ReferenceSource, References,
        RefreshInterval, RefreshIntervals, RelId, RemoveBlock, RenameBlock, Result,
        RevisionAttribute, RevisionAttributeNamespace, RevisionConformance, RevisionHeader,
        RevisionHeaderProperties, RevisionHeaders, RevisionLog, RevisionLogPart, RevisionRecord,
        RevisionRecordKind, RevisionUser, RevisionUsers, RevisionXmlElement, Revisions, Rgb,
        RichRun, RichText, Row, RowAt, RowEditBlock, RowIndex, Rows, Rule,
        SHOW_DATA_TYPE_ICONS_NAMESPACE, STRICT_QUERY_TABLE_RELATIONSHIP_TYPE, Scale, Scenario,
        SealedPatch, SectionKind, Selector, SemanticLimits, ServerFormat, Settings, Setup,
        SharedStringKey, SharedStringsDefect, SheetData, ShowDataTypeIcons, SortBy, SortCondition,
        SortMethod, SortState, Source, SourceBackedWorkbook, SourceCacheDiagnostics,
        SourceCacheLimitError, SourceCacheLimits, SourceCell, SourceCellView, SourceLimitKind,
        SourceLimits, SourceWorksheet, Sqref, State, StreamingCell, StreamingCellValue,
        StreamingWorkbookLimits, StreamingWorkbookWriter, StrongProtectionPasswordVerifier, Style,
        StyleKey, StyleState, Styles, StylesIter, Survey, SurveyBinding, SurveyElementProperties,
        SurveyGuid, SurveyId, SurveyPosition, SurveyQuestion, SurveyQuestionFormat,
        SurveyQuestionType, SurveyQuestions, TabEditBlock, Table, TableColumn, TableFormula,
        TableStyleInfo, TableType, Target, Text, ThemeDefect, ThreeWayPlan, TokenError,
        ToleranceLocation, ToleranceReport, ToleratedDefect, Top10, TotalsRowFunction,
        TypeRefreshIntervals, Unit, UnknownAttribute, UnknownElement, Validation,
        ValidationErrorStyle, ValidationImeMode, ValidationOperator, ValidationType, Value,
        ValueKind, Values, Visibility, Width, WidthAt, Workbook, Worksheet, WorksheetContentPart,
        WorksheetContentPartOutboundRelationship, WorksheetContentPartPayload,
        WorksheetContentPartRelationship, WorksheetDefect, WorksheetKind, XML_ATTRIBUTE_CEILING,
        active_x, authoring, auto_filter, build_external_link_part,
        build_external_link_part_with_conformance, builder, calculation_properties, cell,
        cell_values, cell_watches, chain, chart, chart_sheet, color, column,
        conditional_formatting, connections, custom, custom_data, data_consolidation,
        data_type_icons, data_validation, defined_names, drawing, edit, external_links,
        find_worksheet_query_table, form_control, formula, header_footer, hyperlinks,
        ignored_errors, is_query_table_relationship_type, layout, leniency, load_data_model,
        load_external_link, load_from_worksheet, load_ole_objects, load_rich_value_refresh,
        load_rich_values, load_workbook_revisions, load_worksheet_named_sheet_views,
        load_worksheet_query_tables, merge, metadata, named_sheet_view, ole_objects, opc,
        outline_properties, package, page_breaks, page_margins, page_setup, parse_auto_filter,
        parse_auto_filter_fragment, parse_cell_watches, parse_chartsheet, parse_comments,
        parse_conditional_formattings, parse_data_model, parse_data_validation_collections,
        parse_differential_formats, parse_feature_property_bags, parse_named_sheet_views,
        parse_ole_objects, parse_outline_properties, parse_page_margins, parse_persons,
        parse_phonetic_properties, parse_print_options, parse_properties, parse_protection,
        parse_query_table, parse_refresh_intervals, parse_revision_headers, parse_revision_log,
        parse_revision_users, parse_table_xml, parse_worksheet_data_consolidation,
        parse_worksheet_header_footer, parse_worksheet_ignored_errors, parse_worksheet_page_setup,
        parse_worksheet_page_setup_relationship_id, parse_worksheet_page_setup_tolerant,
        parse_worksheet_scenarios, parse_worksheet_views, phonetic_properties, pivot,
        print_options, query_table, raw, replace_controls_xml, replace_data_validation_collections,
        replace_page_margins, replace_protection, revisions, rich_values, row, row_visibility,
        scenarios, semantic_limits, serialize_table, shapes, sheet, sheet_calculation_properties,
        sheet_protection, sheet_view, slicer, smart_tags, sort, streaming, style, survey,
        tab_state, table, task_panes, threaded_comments, timeline, validate_chartsheet,
        validate_comments, validate_data_validation_collections, validate_graph, validate_guid,
        validate_metadata, validate_people, validate_table, validate_timestamp,
        validate_workbook_root, volatile_dependencies, web, workbook, workbook_metadata,
        write_auto_filter_fragment, write_cell_watches, write_chartsheet, write_comments,
        write_core, write_data_model, write_data_validation_collections,
        write_data_validation_core, write_data_validation_extensions, write_extensions,
        write_feature_property_bags, write_named_sheet_views, write_ole_objects,
        write_page_margins, write_persons, write_properties, write_protection, write_query_table,
        write_refresh_intervals, write_revision_headers, write_revision_log, write_revision_users,
        write_table_xml, write_worksheet_data_consolidation, write_worksheet_scenarios, writer,
        xml_maps,
    };
}

/// Binary SpreadsheetML (`.xlsb`) package and semantic APIs.
#[cfg(feature = "xlsb")]
pub mod xlsb {
    #[cfg(feature = "vba-inspection")]
    pub use litchi_xlsb::vba;
    pub use litchi_xlsb::{
        ArrayValue, BinaryOperator, Builder, CachedNumberDefect, Cell, Compiler, Defect, Error,
        ExternalTableReference, FormulaBinary, FormulaError, FormulaOpacityReason,
        FormulaResolutionStatus, FormulaResult, Group, GroupKind, LayoutDefect, Leniency,
        MAX_CELL_FORMULA_BYTES, Margins, MemoryKind, OpenOptions, OpenPolicy, Package, PageSetup,
        ParsedFormula, Parser, Part, Range, RecordKind, ReservedFieldDefect, Resolution, Result,
        SemanticLimits, Settings, SourceBackedExternalLink, SourceBackedIndexedWorksheet,
        SourceBackedWorkbook, SourceBackedWorksheet, SourceCacheDiagnostics, SourceCacheLimits,
        SourceLimitKind, SourceLimits, TableColumns, TableDataType, TableNamedColumns,
        TableReference, TableRowType, Token, ToleranceReport, ToleratedDefect, UnaryOperator,
        Validation, ValueEncodingDefect, Workbook, Worksheet, auto_filter, binary_index, builder,
        calc, calculation_chain, cell_values, cell_watches, chart, comments,
        conditional_formatting, custom_data, data_model, data_validation, date_utils, drawing,
        external_link, formula, hyperlinks, leniency, merged_cells, metadata, named_ranges, opc,
        package, page_breaks, page_setup, pivot_view, ptg_types, raw, ribbon, scenarios, shapes,
        shared_workbook, sheet, slicer, sparkline, styles, task_panes, theme, timeline,
        volatile_dependencies, workbook, xml_maps,
    };
}

/// Open Packaging Conventions package graph used by the standalone OOXML owners.
#[cfg(feature = "opc")]
pub mod opc {
    pub use litchi_opc::*;
}

/// Shared OOXML vocabulary and package services.
#[cfg(feature = "ooxml-common")]
pub mod ooxml_common {
    #[cfg(feature = "encryption")]
    pub use litchi_ooxml_common::package_encryption;
    #[cfg(feature = "vba-inspection")]
    pub use litchi_ooxml_common::vba;
    pub use litchi_ooxml_common::{
        Error, Result, XmlError, custom, custom_xml, embedded, external_link, leniency, mce,
        properties, relationships, ribbon, spreadsheet_xml_maps, web, xml, xml_name,
    };
}

/// Runtime-neutral Microsoft Office cryptography.
///
/// The concrete format packages retain responsibility for locating encrypted
/// records; this facade exposes the canonical bounded cryptographic codecs and
/// OOXML encrypted-package service without a CFB type in their APIs.
#[cfg(feature = "encryption")]
pub mod crypto {
    pub use litchi_crypto::*;
}

/// Trust-neutral Office signature authoring and verification.
///
/// The concise facade re-exports the canonical types without aliases. Format
/// packages provide the container-specific `signatures`, `sign`, `resign`, and
/// `unsign` operations.
#[cfg(feature = "sign")]
pub mod sign {
    pub use litchi_sign::*;
}

/// Math equations: conversion between OMML, MTEF, MathML and LaTeX.
///
/// **Note**: This requires the `equation` feature to be enabled.
#[cfg(feature = "equation")]
pub mod equation {
    pub use litchi_equation::*;
}

/// Apple Pages package and semantic APIs.
#[cfg(feature = "pages")]
pub mod pages {
    pub use litchi_pages::{
        Body, BodyChartSelector, BodyDrawableHandle, BodyDrawableSelector, BodyTableSelector,
        ChartArrangement, ChartData, ChartMetadata, DEFAULT_MAX_TEXT_BYTES, Document,
        DocumentStats, DrawableLayerMove, DrawableSelector, Error, HeaderFooter,
        HeaderFooterSelector, ImageAdjustment, ImageAdjustments, ImageEnhancement, Kind, LimitKind,
        MAX_BODY_STORAGES, MAX_DOCUMENT_PROPERTIES_BYTES, MAX_OBJECTS, MAX_SECTIONS, MergeReader,
        OpenOptions, Package, PackageError, PackageResult, Position, Region, Result, Root,
        SaveError, Section, SectionSelector, SectionType, SelectorError, SelectorResult,
        SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder, SourceLimitKind, SourceLimits,
        SourceLimitsBuilder, Stats, Template, TextPosition, TextSpan, WriteError,
    };
    pub use litchi_pages::{
        audio, body, bookmark, builder, chart, date_time, document_options, document_settings,
        drawable, footnote, header_footer, image, metadata, movie, number_attachment, page_layout,
        section, selector, table,
    };

    /// Immutable Pages values: the read-only `Document` projection and its
    /// sections, with the ingress limit profiles.
    ///
    /// No native archive, generated message, or compatibility projection is
    /// re-exported here.
    ///
    /// The namespace holds types only; it has no reader of its own. Open a
    /// Pages file with [`crate::open`] (a `File::Pages`), or with
    /// [`crate::pages::Package`] and its `document()` projection for
    /// format-specific work.
    pub mod semantic {
        pub use litchi_pages::{
            Body, Document, DocumentStats, Error, LimitKind, OpenOptions, PackageError, Position,
            Result, Root, Section, SectionSelector, SectionType, SelectorError, SelectorResult,
            SemanticLimitKind, SemanticLimits, SourceLimitKind, SourceLimits, TextPosition,
            TextSpan,
        };
    }
}

/// Apple Keynote package and semantic APIs.
#[cfg(feature = "keynote")]
pub mod keynote {
    pub use litchi_keynote::{
        Angle, AnimationType, At, AtError, Background, Build, Builder, ChartArrangement,
        ChartCatalog, ChartData, ChartDescriptor, ChartSelector, ChartSelectorError, Comment,
        CommentAuthor, CommentTimestamp, DecimalPlaces, DrawableKind, DrawableSelector, Error,
        FixedDecimalPlaces, Gradient, Identity, ImageSelector, KEYNOTE_PHYSICAL_SORT_OWNER_ACTIVE,
        Kind, LimitKind, MediaProperties, MovieInfo, MovieKind, MovieSelector, NegativeStyle,
        Number, NumberError, OpenOptions, Package, PayloadLimitKind, Position, ReadError, Region,
        Reply, ReplySelector, Result, SaveError, Seconds, SemanticLimitKind, SemanticLimits,
        SemanticLimitsBuilder, SemanticPath, Slide, SlideSelector, SlideSelectorError,
        SlideSelectorResult, SourceLimitKind, SourceLimits, SourceLimitsBuilder, Stats, Stop,
        TableSelector, TextPosition, TextSpan, ThousandsSeparator, Transition, WriteError,
    };
    pub use litchi_keynote::{
        background, build, builder, chart, edit, identity, limits, presentation, show, slide,
        soundtrack, transition,
    };

    /// Archive-free, immutable Keynote values.
    ///
    /// This namespace intentionally excludes the package adapter and its
    /// editing transactions. Use [`crate::keynote::Package`] when exact package
    /// preservation or editing is required. The source and semantic limit
    /// profiles, selector errors, and immutable value errors are available
    /// here as well, so no package-layer type is needed to configure a read.
    ///
    /// The namespace holds types only; it has no reader of its own. Open a
    /// Keynote file with [`crate::open`] (a `File::Keynote`), or with
    /// [`crate::keynote::semantic::Presentation::open`] for format-specific work.
    pub mod semantic {
        pub use litchi_keynote::presentation;
        pub use litchi_keynote::show::{Mode, Settings, Show, Size};
        pub use litchi_keynote::{
            Build, Error, LimitKind, OpenOptions, Position, Presentation, Result, Seconds,
            SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder, Slide, SlideSelector,
            SlideSelectorError, SlideSelectorResult, SourceLimitKind, SourceLimits,
            SourceLimitsBuilder, TextPosition, TextSpan, Transition,
        };
    }
}

/// Apple Numbers package and semantic APIs.
#[cfg(feature = "numbers")]
pub mod numbers {
    // Keep the format facade explicit: a leaf-package glob would silently
    // publish any future package, generated, or physical helper module.
    // The package owner, its read-only `Workbook` projection, the ingress
    // profiles and the focused transaction modules keep their canonical
    // short names.
    pub use litchi_numbers::{
        AddressError, Area, At, Builder, Cell, ColumnDeletion, CoordinateError, Dimension,
        Dimensions, Error, Grid, GridBudget, Identity, InsertError, InsertResult, LimitKind,
        MAX_MATERIALIZED_CELLS, MAX_OBJECTS, MAX_REFERENCES, MAX_SHEETS, MAX_TABLES,
        MAX_TEXT_BYTES, MergeReader, OpenOptions, Package, PayloadLimitKind, Points, ResourceError,
        Result, RowDeletion, SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder,
        SemanticPath, Sheet, SheetBuilder, SheetSelector, Size, SourceLimitKind, SourceLimits,
        SourceLimitsBuilder, Table, TableBuilder, TableError, TableSelector, TableSelectorError,
        View, Workbook, WriteError, compatibility_tables_from_bytes,
        compatibility_tables_from_bytes_with_options,
    };
    pub use litchi_numbers::{
        cell, create, formula, limits, names, package, selector, sheet, table, workbook,
    };

    /// Archive-free, immutable Numbers values.
    ///
    /// This namespace intentionally excludes the package adapter and the
    /// global compatibility-table projection. Use [`crate::numbers`] when exact
    /// package preservation or editing is required via [`crate::numbers::Package`].
    /// The checked source and semantic limit profiles and their errors remain
    /// in this namespace for a complete immutable-reader boundary.
    ///
    /// The namespace holds types only; it has no reader of its own. Open a
    /// Numbers file with [`crate::open`] (a `File::Numbers`), or with
    /// [`crate::numbers::Workbook::open`] for format-specific work.
    pub mod semantic {
        /// Archive-free typed Numbers cell values.
        ///
        /// These values describe what a caller can observe or stage at a
        /// semantic cell boundary. They contain no package objects, native
        /// identifiers, protobuf messages, or wire payloads.
        pub mod cell {
            pub use litchi_numbers::cell::{FiniteF64, FiniteF64Error, Type, Value};
        }

        /// Archive-free, dependency-free Numbers formula vocabulary.
        ///
        /// These are the small typed building blocks that do not retain a
        /// package snapshot. Formula expressions and source-bound formula
        /// handles remain in the focused package API.
        pub mod formula {
            pub use litchi_numbers::formula::{
                AxisReference, BinaryOperator, CachedValue, CellReference, Error,
            };
        }

        /// Archive-free Numbers table coordinates and cell presence values.
        ///
        /// The nested `cells` module mirrors the focused format crate so a
        /// caller can use typed A1 coordinates and presence-preserving values
        /// without importing the package adapter.
        pub mod table {
            pub use litchi_numbers::{AddressError, Area, At, CoordinateError, Dimensions, View};

            pub mod cells {
                pub use litchi_numbers::table::cells::{State, Storage};
            }
        }

        pub use litchi_numbers::workbook::{Error, ReadError, ReadLimitKind, Result, Stats};
        pub use litchi_numbers::{
            OpenOptions, SemanticLimitKind, SemanticLimits, Sheet, SheetSelector, SourceLimitKind,
            SourceLimits, Table, TableSelector, TableSelectorError, Workbook,
        };
    }
}

/// OpenDocument Presentation (`.odp`) package and semantic APIs.
#[cfg(feature = "odp")]
pub mod odp {
    pub use litchi_odp::{
        Builder, Error, LimitKind, MasterPage, OpenOptions, Package, PlainSlide, Presentation,
        PublicationError, PublicationFailureKind, SemanticLimitKind, SemanticLimits,
        SemanticLimitsBuilder, Shape, Slide, SlideCatalogEntry, SlideStreamReport,
        SourceBackedPresentation, SourceBackedPresentationCatalog, SourceLimitKind, SourceLimits,
        SourceLimitsBuilder, StreamingError, StreamingLimits, XmlAuditLimits,
    };
    pub use litchi_odp::{
        annotation, authoring, charts, codec, constants, content, core, datatype, drawing, edit,
        embedded, facade, flat, handout_master, image, layer, layout, master, metadata, model,
        namespace, package, page, rdf, scene, show, slide, stream_plain_slides_to, streaming,
        tail_append, try_stream_plain_slides_to,
    };
}

/// OpenDocument Spreadsheet (`.ods`) package and semantic APIs.
#[cfg(feature = "ods")]
pub mod ods {
    pub use litchi_ods::{
        Actuate, Builder, Cell, CellRange, CellSelector, CellValue, CellView, Chart, Drawing,
        DrawingKind, EditOptions, Error, FormulaChange, Frame, HyperlinkChange, HyperlinkOperation,
        Image, Iteration, IterationStatus, Kind, LimitKind, Link, MAX_CELL_SELECTORS, Merge,
        Metadata, NullDate, Object, OpenOptions, Package, Parameter, Part, PublicationError,
        PublicationFailureKind, Root, Row, ScalarStreamReport, SemanticLimitKind, SemanticLimits,
        SemanticLimitsBuilder, Settings, Sheet, SheetCatalogEntry, Show, SourceBackedSpreadsheet,
        SourceBackedSpreadsheetCatalog, SourceFeatureLimits, SourceFeatures, SourceHyperlink,
        SourceLimitKind, SourceLimits, SourceLimitsBuilder, SourceReadMetrics, SourceSheet,
        StreamingCell, StreamingError, StreamingLimits, Workbook, XmlAuditLimits,
    };
    pub use litchi_ods::{
        advanced, annotations, authoring, builder, charts, codec, content_validation, data_pilot,
        data_style, database_range, dde, definitions, document, drawing, embedded, facade, flat,
        media, metadata, metadata_graphs, model, names, protection, rdf, scenario, settings,
        sheet_metadata, source_backed, source_features, stream_scalar_rows_to, streaming, styles,
        tracked_changes, worksheet,
    };
}

/// OpenDocument Drawing (`.odg`) object-tree APIs.
///
/// This module re-exports the typed `litchi-odg` leaf surface.
///
/// ```no_run
/// let package = litchi::odg::Package::open("drawing.odg")?;
/// let _drawing = package.drawing();
/// # Ok::<(), litchi::odg::Error>(())
/// ```
#[cfg(feature = "odg")]
pub mod odg {
    pub use litchi_odg::{
        Builder, CanonicalizationAlgorithm, Contour, ContourKind, DigitalSignature,
        DigitalSignatures, DocumentSigner, Drawing, DrawingAttribute, DrawingAttributeNamespace,
        EncryptionProfile, EnhancedGeometry, EnhancedGeometryChild, EnhancedGeometryChildKind,
        Error, FormControl, GluePoint, ImageMap, ImageMapArea, ImageMapAreaShape, LimitKind,
        OpenOptions, Package, SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder,
        SignatureAlgorithm, SignatureValidity, SignatureVerification, SourceLimitKind,
        SourceLimits, SourceLimitsBuilder, Transition, TransitionSound,
    };
    pub use litchi_odg::{
        auxiliary, edit, enhanced, flat, form, group, layer, metadata, page, resource, shape,
        style, style_resource, transition,
    };
}

/// OpenDocument Chart (`.odc`) package and semantic APIs.
#[cfg(feature = "odc")]
pub mod odc {
    pub use litchi_odc::{
        AxisChange, AxisSpec, AxisUpdate, Builder, CachedCell, CachedRow, CachedTable, CachedValue,
        Chart, ChartClass, ChartClassKind, ChartErrorCategory, ChartPackageKind,
        ChartRegressionMovingType, ChartRegressionType, ChartStyleProperty,
        ChartStylePropertyChange, ChartStyleValue, ChartSymbolName, ChartSymbolType, Commit,
        Conflict, DataLabelSpec, DataPointSpec, Definition, Diagnostics, DomainSpec, Edit,
        EquationSpec, Error, ExactAttribute, ExactChange, ExactTarget, ExtensionAttribute,
        ExtensionElement, Extensions, GridSpec, History, LegendSpec, LimitKind, OpenOptions,
        Package, PackageMerge, Patch, PlotAreaSpec, RegressionSpec, Resource, ResourceChange,
        SemanticLimitKind, SemanticLimits, SeriesSpec, SourceLimitKind, SourceLimits, StyleElement,
        StyleTarget, StylesChange, Text, chart, validate_formula, validate_range_list,
    };
    pub use litchi_odc::{
        authoring, definition, flat, metadata, serialize_axis_fragment, serialize_content,
        serialize_series_fragment,
    };
}

/// OpenDocument Image (`.odi`) package and semantic APIs.
#[cfg(feature = "odi")]
pub mod odi {
    pub use litchi_odi::{
        ArtifactKind, Builder, CapabilityState, Commit, CommittedTransition, Conflict,
        ConflictKind, Diagnostics, Edit, Error, FrameChange, FrameEditor, FrameProperty, History,
        HistoryArtifact, Image, LimitKind, MetadataChange, MetadataEditor, MetadataFields,
        MetadataProperty, OpenOptions, OperationKey, Package, Patch, ProtectionDisposition,
        ProtectionInventory, PublicationState, ResourceChange, ResourceValue, RewriteBlocker,
        RewriteCapability, SecurityCapabilities, SecurityPolicy, SemanticLimitKind, SemanticLimits,
        SemanticLimitsBuilder, SemanticOperation, SemanticPatch, SemanticPlan, SemanticValue,
        SourceLimitKind, SourceLimits, SourceLimitsBuilder, StyleChange, StyleDependencyState,
        Surface, SurfaceDisposition, SurfaceKind, SurfaceLocation,
    };
    pub use litchi_odi::{active, flat, frame, map, metadata, resource, security, source, surface};
}

/// OpenDocument Database (`.odb`) package and semantic APIs.
#[cfg(feature = "odb")]
pub mod odb {
    pub use litchi_odb::{
        ActiveContentDisposition, ActiveContentEntry, ActiveContentInventory, ActiveContentKind,
        ApplicationConnectionSettings, AutoIncrementSettings, BooleanComparisonMode, Builder,
        Catalog, Change, ChangeAction, ChangeKind, CharacterSetSettings, Column, Commit, Component,
        ComponentDependency, ComponentDependencyInventory, ComponentDependencyKind, ComponentKind,
        ComponentLinkKind, ComponentTransferRefusal, ComponentTransferSupport, CompositionLimits,
        Connection, DataSourceSetting, DataSourceSettingType, DataType, Database, DatabaseSettings,
        DelimiterSettings, DependencyDisposition, Diagnostics, DigitalSignature, DigitalSignatures,
        DriverSettings, DurablePatch, Edit, EditPolicy, EncryptionCapability, EncryptionPolicy,
        Error, FileDatabaseTarget, History, HistoryLimits, Index, IndexColumn, JoinError,
        JoinedEdits, Key, KeyColumn, KeyKind, LimitKind, Limits, Lineage, LoginSettings,
        MergeChoice, MergePlan, MergePlanError, OpenOptions, OwnedCatalog, Package, Patch,
        PreparedPackage, ProducerExtension, ProtectionCapabilities, ProtectionDecision,
        ProtectionOperation, ProtectionRefusal, ProtectionStatus, ProtectionSupport,
        ProtectionTransition, Query, QueryChange, QueryCommandInventory, QueryCommandSemantics,
        QueryDependencyReason, QueryDependencySupport, QueryJoin, QueryJoinKind, QueryParameter,
        QueryParameterKind, QueryRelation, QueryRelationRole, QueryStatementKind,
        QueryUpdateTarget, ReferentialAction, Relation, RelationResolution, SealedPatch,
        SemanticLimitKind, SemanticLimits, ServerDatabaseAddress, ServerDatabaseTarget, Settings,
        SignatureCapability, SignaturePolicy, SignatureValidity, SignatureVerification,
        SourceLimitKind, SourceLimits, SubEdit, Table, TableFilter, TableKind, TableSetting,
        TableTypeFilter,
    };
    pub use litchi_odb::{connection, metadata, query};
}

/// OpenDocument Master (`.odm`) package and semantic APIs.
#[cfg(feature = "odm")]
pub mod odm {
    pub use litchi_odm::{Builder, Document, Error, LimitKind, OpenOptions, Package};
    pub use litchi_odm::{
        link, metadata, resource, section, security, structure, style, subdocument, title,
        transaction,
    };
}

/// OpenDocument HTML template (`.oth`) package and semantic APIs.
#[cfg(feature = "oth")]
pub mod oth {
    pub use litchi_oth::{
        Block, Builder, CapabilityState, Commit, ContentBlock, Diagnostics, Document, Edit, Error,
        FormsChange, HeadingChange, History, InlineBlock, InlineChange, JoinError, JoinFailure,
        LimitKind, ListChange, MergeConflict, MergePlan, OpenOptions, Package, ParagraphChange,
        Patch, ResourceChange, ResourceMember, ResourcePayloadChange, SecurityCapabilities,
        SecurityPolicy, SecurityReport, SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder,
        SourceLimitKind, SourceLimits, SourceLimitsBuilder, StructureChange, StructureKind,
        StructureLifecycleChange, StructureSelector, TextBody, TransferPlan, TransferPolicy,
        TransferSelector, ValidationCapabilities,
    };
    pub use litchi_oth::{
        annotation, block, bookmark, change, field, form, formatting, frame, heading, index,
        inline, link, list, metadata, note, paragraph, resource, ruby, section, style, table,
    };
}

/// OpenDocument Text (`.odt`) package and semantic APIs.
#[cfg(feature = "odt")]
pub mod odt {
    pub use litchi_odt::{
        Bind, Builder, ContentMetadata, Document, Error, Instance, Key, LimitKind,
        MetadataAttribute, MetadataPart, NumberLabel, OpenOptions, Package, Policy, RdfaAttributes,
        RdfaHost, RdfaOccurrence, ScriptResource, ScriptResourceKind, ScriptResourceSpec,
        SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder, SoftPageBreak,
        SourceBackedDocument, SourceBackedDocumentCatalog, SourceLimitKind, SourceLimits,
        SourceLimitsBuilder, Submission, SubmissionMethod, SubmissionReplace,
        TextBlockCatalogEntry, TextMeta, XFormsAttribute, XFormsExtension, XFormsModel,
        XFormsModelChild, XFormsNamespaceBinding,
    };
    pub use litchi_odt::{CellValue, constants, coordinates, core, datatype, namespace, rdf};
    pub use litchi_odt::{
        auto_mark_file, bibliography_configuration, body, chart_properties, content_metadata,
        content_validation, dde_connection, detect, document_scripts, drawing,
        drawing_page_properties, elements, embedded, flat, font_face, footnote_separator, form,
        frame, generic, graphic_properties, header_footer, image_map, index, index_mark,
        insert_database_field_xml, insert_dynamic_text_field_xml, line_numbering,
        list_label_alignment, list_style, master_page, media, metadata, note, notes_configuration,
        odc, outline_style, package, page_layout, page_sequence, parser, protection,
        reference_mark, remove_database_field_xml, remove_dynamic_text_field_xml,
        replace_database_field_xml, replace_dynamic_text_field_xml, ruby, ruby_family, section,
        section_properties, settings, streaming, style, tracked_changes, transaction,
        variable_declaration, xforms,
    };
}

/// Shared OpenDocument vocabulary and detection services.
#[cfg(feature = "odf-common")]
pub mod odf_common {
    pub use litchi_odf_common::*;
}

/// RTF (Rich Text Format) Support
///
/// Provides high-performance parsing of RTF documents with support for RTF 1.9.1.
/// [`open`] reads RTF files as [`File::Rtf`]; this module is the RTF format
/// crate, for format-specific reading and writing.
///
/// **Note**: This requires the `rtf` feature to be enabled.
#[cfg(feature = "rtf")]
pub mod rtf {
    pub use litchi_rtf::{
        AbstractNumberingCleanupStatus, ActiveContentField, ActiveContentFieldKind,
        AddressBlockCountryInclusion, AdvanceField, AdvanceFieldAdjustment, AdvanceFieldOperation,
        Alignment, AnimatedTextEffect, Annotation, AnnotationType, AssociatedCharacterBaseline,
        AssociatedCharacterFormatting, AssociatedUnderlineStyle, AutoNumberField,
        AutoNumberFieldKind, AutoTextField, AutoTextFieldKind, AutoTextListField,
        AutoTextListOption, BarcodeDisplayField, BarcodeDisplayFieldKind, BarcodeField,
        BibliographyField, BibliographyOption, BidiOutlineField, BodyStoryEvent, Bookmark,
        BookmarkTable, Border, BorderStyle, Borders, Builder, Cell, CellNestedTable, CellParagraph,
        CellRevision, CellRevisionKind, CellStoryEvent, CellStoryReference, CharacterBaseline,
        CharacterBorder, CharacterBorderStyle, CharacterExpansion, CharacterGrid,
        CharacterPositioning, CharacterShading, CharacterType, Charset, CitationField,
        CitationOption, Color, ColorRef, ColorTable, ColumnBreak, CompareField, CompressionLimits,
        CustomXmlAttribute, CustomXmlTag, DEFAULT_MAX_COMPRESSED_RTF_BYTES,
        DEFAULT_MAX_DECOMPRESSED_RTF_BYTES, DEFAULT_TAB_WIDTH_TWIPS, DatabaseField, DdeField,
        DdeFieldKind, DdeRepresentation, DecompressionLimits, DefaultCharacterProperties,
        DefaultFormattingDestination, DefaultParagraphProperties, DefaultTabWidthPolicy, Document,
        DocumentAsianGridCompatibility, DocumentAutoFormatType, DocumentBookletPrinting,
        DocumentCompatibilityPolicy, DocumentContextField, DocumentContextFieldKind,
        DocumentDataStore, DocumentDefaultFonts, DocumentDefaultFormatting, DocumentDrawingGrid,
        DocumentEastAsianCompatibility, DocumentElement, DocumentEmbeddingPolicies,
        DocumentEventMask, DocumentExternalReferences, DocumentFeatureThrottle,
        DocumentFileSettings, DocumentGenerator, DocumentHyphenation, DocumentInfo,
        DocumentInformationField, DocumentInformationFieldKind, DocumentJustificationMode,
        DocumentKinsoku, DocumentLanguageDefaults, DocumentLegacyLayoutCompatibility,
        DocumentLineSpacingCompatibility, DocumentMathProperties, DocumentOrigin,
        DocumentOriginMetadata, DocumentOutputSettings, DocumentPrintLayoutSettings,
        DocumentPrivacyPolicies, DocumentProcessingSettings, DocumentPropertyField,
        DocumentProtection, DocumentReadOnlyRecommendation, DocumentRenderingOrientation,
        DocumentRenderingSettings, DocumentReviewDisplay, DocumentRevisionPolicies,
        DocumentSavePreferences, DocumentStyleListFilter, DocumentStylePolicies,
        DocumentStyleRestrictions, DocumentStyleSortMethod, DocumentTableLayoutCompatibility,
        DocumentTheme, DocumentThemeLanguages, DocumentThumbnailPreference, DocumentVariable,
        DocumentVariableField, DocumentView, DocumentViewKind, DocumentWindowCaption,
        DocumentWord2003Compatibility, DocumentWriteReservations, DocumentXmlPolicies,
        DocumentXslTransform, DocumentXslTransformUsage, DocumentZoomKind, DrawingGridLineInterval,
        DrawingGridSpacing, DurableTailAppendPatch, EditOptions, EditableRegion, EmbedField,
        EmbeddedFont, EmbeddedFontFormat, EmbeddedObject, EmphasisMark, EndnoteRestart,
        EquationAlignment, EquationArray, EquationBox, EquationBracket, EquationDisplace,
        EquationField, EquationGroup, EquationIntegral, EquationIntegralSymbol, EquationModel,
        EquationOverstrike, EquationScript, EquationSegment, EquationSpacing, EquationSwitch,
        Error, ExternalIncludeField, ExternalIncludeOption, Field, FieldCodeError, FieldCodeToken,
        FieldOwner, FieldStatus, FieldSwitch, FieldType, FileLocation, FileSystemValidity,
        FileTable, FileTableEntry, Fill, FillType, FitText, FloatingTablePosition, Font,
        FontCharset, FontFamily, FontPage, FontPitch, FontRef, FontTable, FontTheme,
        FootnoteRestart, FormField, FormFieldType, FormTextType, Formatting, FormulaField,
        GeneratedListMarker, GeneratedListMarkerKind, GoToButtonField, GradientDirection,
        HeaderFooter, HeaderFooterParagraph, HeaderFooterType, HtmlEmailVersion, HyperlinkCode,
        HyperlinkField, IfField, ImageType, IncludeFieldKind, Indentation, IndexEntry,
        IndexEntryField, IndexEntryOption, IndexField, IndexOption, IndexPageReference, InfoField,
        LanguageId, LatentStyleException, LatentStyles, LegacyCallout, LegacyCalloutAttachment,
        LegacyCalloutType, LegacyDrawing, LegacyDrawingArrow, LegacyDrawingArrowFill,
        LegacyDrawingArrowSize, LegacyDrawingColor, LegacyDrawingFill, LegacyDrawingFillPattern,
        LegacyDrawingGeometry, LegacyDrawingLine, LegacyDrawingLineStyle, LegacyDrawingPoint,
        LegacyDrawingPrimitive, LegacyDrawingProperties, LegacyDrawingShadow, LegacyFormField,
        LegacyFormFieldKind, LegacyHorizontalAnchor, LegacyNumberingAlignment,
        LegacyNumberingFormat, LegacyParagraphNumbering, LegacyParagraphNumberingAlignment,
        LegacyParagraphNumberingBidi, LegacyParagraphNumberingFormat,
        LegacyParagraphNumberingLevel, LegacyParagraphNumberingRevision,
        LegacyParagraphNumberingUnderline, LegacySectionNumbering, LegacySectionNumberingLevel,
        LegacyTextBox, LegacyTextDirection, LegacyVerticalAnchor, LegacyWriteReservation,
        LinkField, LinkFormatting, LinkResultOption, List, ListFollow, ListJustification,
        ListLevel, ListLevelType, ListNumberField, ListOverride, ListOverrideLevel,
        ListOverrideTable, ListTable, MAX_CHARACTER_BASELINE_HALF_POINTS, MAX_CHARACTER_EXPANSION,
        MAX_CHARACTER_KERNING_HALF_POINTS, MAX_CHARACTER_SCALE_PERCENT,
        MAX_DEFAULT_TAB_WIDTH_TWIPS, MAX_DOCUMENT_EXTERNAL_REFERENCE_BYTES,
        MAX_DOCUMENT_EXTERNAL_REFERENCE_TOTAL_BYTES, MAX_DOCUMENT_GUTTER_TWIPS,
        MAX_DOCUMENT_VIEW_SCALE_PERCENT, MAX_DOCUMENT_XSL_TRANSFORM_LOCATION_BYTES,
        MAX_EMBEDDED_OBJECTS, MAX_FLOATING_TABLE_DISTANCE_TWIPS, MAX_HYPHENATION_CONSECUTIVE_LINES,
        MAX_HYPHENATION_HOT_ZONE_TWIPS, MAX_LEGACY_DRAWING_DEPTH, MAX_LEGACY_DRAWING_POINTS,
        MAX_LEGACY_DRAWING_PRIMITIVES, MAX_LEGACY_DRAWING_TOTAL_POINTS, MAX_LEGACY_DRAWINGS,
        MAX_LEGACY_PARAGRAPH_NUMBERING_RECORDS, MAX_LEGACY_PARAGRAPH_NUMBERING_TEXT_BYTES,
        MAX_MAIL_MERGE_FIELD_MAPPINGS, MAX_MAIL_MERGE_NESTING_DEPTH, MAX_MAIL_MERGE_RECIPIENT_DATA,
        MAX_MAIL_MERGE_STRING_BYTES, MAX_MAIL_MERGE_TOTAL_BYTES, MAX_OBJECT_DATA_BYTES,
        MAX_OBJECT_METADATA_BYTES, MAX_PAGE_NUMBER_HEADING_LEVEL, MAX_PARAGRAPH_DROP_CAP_LINES,
        MAX_PARAGRAPH_FRAME_TWIPS, MAX_PARAGRAPH_TAB_STOPS, MAX_PASSWORD_HASH_BYTES,
        MAX_PICTURE_COMPATIBILITY_RECORDS, MAX_PICTURE_SHAPE_PROPERTIES,
        MAX_PICTURE_SHAPE_PROPERTY_BYTES, MAX_PICTURES, MAX_PROTECTION_USER_BYTES,
        MAX_PROTECTION_USER_TOTAL_BYTES, MAX_PROTECTION_USERS, MAX_SECTION_COLUMN_TWIPS,
        MAX_SECTION_COLUMNS, MAX_SECTION_LINE_DISTANCE, MAX_SECTION_LINE_GRID_TWIPS,
        MAX_SECTION_LINE_INCREMENT, MAX_SECTION_LINE_START, MAX_SHAPE_PROPERTY_BINARY_BYTES,
        MAX_TABLE_CELLS_PER_ROW, MAX_TABLE_DISTANCE_TWIPS, MAX_TABLE_GEOMETRY_TWIPS,
        MAX_TABLE_NESTING_DEPTH, MAX_TABLE_ROW_INDEX, MAX_TABLE_WIDTH_PERCENT,
        MAX_WINDOW_CAPTION_BYTES, MAX_WRITE_RESERVATION_BYTES, MacroButtonField, MailMerge,
        MailMergeColumnIndex, MailMergeConditionalControlField, MailMergeConditionalControlKind,
        MailMergeCounterField, MailMergeCounterKind, MailMergeDataField, MailMergeDataSourceObject,
        MailMergeDataSourceType, MailMergeDestination, MailMergeFieldMapping, MailMergeInputType,
        MailMergeMainType, MailMergeNextField, MailMergeRecipientField,
        MailMergeRecipientFieldKind, MathBinaryOperatorBreak, MathBinarySubtractionBreak,
        MathElement, MathElementRole, MathFlag, MathJustification, MathLimitPlacement,
        MathMatrixColumn, MathMatrixRow, MathObject, MathProperties, MathPropertiesKind,
        MathProperty, MathPropertyName, MathRun, MathStructure, MathStructureChild,
        MathStructureKind, MathZone, MathZoneKind, MergeField, MoveBookmark, MoveBookmarkKind,
        NavigationEntry, Note, NoteNumberingStyle, NoteOptions, NotePlacement, NoteSeparator,
        NoteSeparatorElement, NoteSeparatorKind, NoteSeparatorTable, ObjectKind, ObjectResultKind,
        OfficeArtColor, OfficeArtOpacity, OleObjectHeader, OpenOptions, Package, PageBorder,
        PageBorderAppliesTo, PageBorderDepth, PageBorderOffset, PageBorderSide, PageBorderStyle,
        PageBorders, PageBreak, PageNumberFormat, PageNumberHeadingSeparator, PageNumberRestart,
        PageOrientation, Paragraph, ParagraphContent, ParagraphDropCap, ParagraphDropCapKind,
        ParagraphFontAlignment, ParagraphFrame, ParagraphFrameHorizontalPosition,
        ParagraphFrameHorizontalReference, ParagraphFrameTextFlow, ParagraphFrameVerticalPosition,
        ParagraphFrameVerticalReference, ParagraphFrameWrap, ParagraphGroupProperty,
        ParagraphGroupPropertyTable, ParagraphLineBreaking, ParagraphLogicalIndentation,
        ParagraphSpacingPolicy, ParagraphWrapping, ParsedFieldCode, PasswordHash, Picture,
        PictureBitmapMetadata, PictureCompatibilityKind, PictureCompatibilityRecord, PictureCrop,
        PictureIdentity, PictureShapeProperties, PlainParagraph, PlainRun, PresentNoteKinds,
        PrintField, PrivateField, PromptField, PromptFieldKind, ProtectionLevel, ProtectionRange,
        ProtectionType, ProtectionUser, ProtectionUserTable, QuoteField, ReferenceCode,
        ReferenceField, ReferenceFieldKind, ReferencedDocumentField, Result, Revision,
        RevisionAuthor, RevisionMetadata, RevisionSaveMetadata, RevisionType, Row, Run, Section,
        SectionBreak, SectionBreakType, SectionColumn, SectionColumns, SectionDocumentGrid,
        SectionDocumentGridType, SectionFootnotePlacement, SectionLineNumberRestart,
        SectionLineNumbering, SectionNoteOptions, SectionPageNumberHeading, SectionProperties,
        SectionRendering, SemanticLimitKind, SemanticLimits, SemanticLimitsBuilder, SequenceField,
        SetField, Shading, ShadingPattern, Shape, ShapeField, ShapeGeometry, ShapeGroup,
        ShapeGroupChild, ShapeGroupInfo, ShapeHorizontalAnchor, ShapeHyperlink, ShapeLine,
        ShapeProperty, ShapeResult, ShapeRotationDegrees, ShapeThemeColor, ShapeThemeValue,
        ShapeTwips, ShapeType, ShapeVerticalAnchor, ShapeWrapSide, ShapeWrapStyle, ShapeZOrder,
        SmartTag, SmartTagAttribute, SoftBreak, SoftBreakKind, SourceLimitKind, SourceLimits,
        SourceLimitsBuilder, Spacing, StoryDrawing, StoryEvent, StoryField, Style, StyleBlock,
        StyleReferenceField, StyleReferenceFieldOption, StyleSheet, StyleType, SymbolField,
        TabAlignment, TabLeader, TabStop, TabStops, Table, TableAutoformatFlag,
        TableAutoformatFlags, TableCellBorderSide, TableCellBorders, TableCellCoordinate,
        TableCellLayout, TableCellMergeAxis, TableCellMergeRole, TableCellMergeState,
        TableCellPath, TableCellTextFlow, TableCellVerticalAlignment, TableDistanceKind,
        TableDistanceScope, TableDistanceTarget, TableDistanceUnit, TableEdge, TableEdgeDistances,
        TableHorizontalPosition, TableHorizontalReference, TableIndent, TableIndentUnit,
        TableOfAuthoritiesEntryField, TableOfAuthoritiesEntryOption, TableOfAuthoritiesField,
        TableOfAuthoritiesOption, TableOfContentsEntry, TableOfContentsEntryField,
        TableOfContentsEntryOption, TableOfContentsField, TableOfContentsOption,
        TablePreferredWidth, TablePreferredWidthUnit, TableRowAlignment, TableRowBandIndex,
        TableRowBanding, TableRowBorderSide, TableRowBorders, TableRowCellDefaults,
        TableRowGeometry, TableRowHeight, TableRowLayout, TableShading, TableSideDistance,
        TableStyleBorderSide, TableStyleConditionalFormatting, TableStyleDefaultBorders,
        TableVerticalPosition, TableVerticalReference, TableWrapDistances,
        TailAppendOutputProgress, TailAppendPublicationError, TailAppendPublicationLimits,
        TailAppendPublicationPlan, TailAppendPublicationReport, TailSelector, TextDirection,
        UnderlineStyle, UserIdentityField, UserIdentityFieldKind, UserIdentityFormatting,
        UserProperty, UserPropertyDateTime, UserPropertyType, UserPropertyValue, ValidationCheck,
        ValidationCounts, ValidationDependency, ValidationLimits, ValidationReport,
        ValidationStatus, VerticalAlignment, WrapMode, WriteReservationHash, XmlNamespace, builder,
        color, compress, decompress, detect_image_type, edit, field, font, is_compressed_rtf,
        leniency, list, math, metadata, opaque, picture, raw, read, redact, review, save, section,
        shape, source_backed, streaming, style, table, tail_append, text, transport, validation,
        write,
    };
}

/// Shared font embedding and subsetting module
///
/// Provides functionality for font discovery, loading, and subsetting
/// to reduce the size of embedded fonts in documents.
///
/// **Note**: This requires the `fonts` feature to be enabled.
#[cfg(feature = "fonts")]
pub mod fonts {
    pub use litchi_fonts::*;
}

/// Spreadsheet formula evaluation primitives.
#[cfg(feature = "eval")]
pub mod eval {
    pub use litchi_eval::*;
}

/// Unified formula evaluation over [`File`]: `File::evaluate` and
/// `File::recalculate`.
#[cfg(all(
    feature = "eval",
    any(feature = "xls", feature = "xlsx", feature = "xlsb")
))]
pub use litchi_ops::calc;

// The unified operations API (`litchi-ops`): `open` and `File`
// are the entry point. The openers wrap the `litchi-ops` ones with the
// facade's iWork classifier.
#[cfg(litchi_unified)]
mod unified;

#[cfg(feature = "doc")]
pub use litchi_ops::DocOptions;
#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "rtf",
    feature = "odt",
    feature = "pages"
))]
pub use litchi_ops::DocumentView;
#[cfg(all(feature = "encryption", litchi_unified))]
pub use litchi_ops::Password;
#[cfg(any(
    feature = "ppt",
    feature = "pptx",
    feature = "odp",
    feature = "keynote"
))]
pub use litchi_ops::PresentationView;
#[cfg(any(
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "ods",
    feature = "numbers"
))]
pub use litchi_ops::WorkbookView;
#[cfg(feature = "conversion")]
pub use litchi_ops::conversion::{
    Converted, Exported, Limits as ConversionLimits, OnLoss as ConversionOnLoss,
    Options as ConversionOptions,
};
#[cfg(litchi_unified)]
pub use litchi_ops::{
    Added, Applied, Assign, BatchCommit, BatchItem, BatchMode, Code, Conformance, CreateOptions,
    EditOptions, ElementKind, EncryptionKind, Error, Family, File, Flavor, IntoNode, IntoPlacement,
    IntoProps, IntoTarget, ItemResult, Key, Locked, NewNode, OpenOptions, Overwrite, Placement,
    PropKey, PropValue, Props, Result, SaveOptions, SaveTo, Saved, SignatureOrigin, Signed,
    SourceMode, TargetArg, batch, capabilities, create, create_with, error, extraction, format,
    import, keys, merge, new_node, node, path, placement, props, query, raw, refresh, schema,
    target, tokens, transaction, value, view, vocab, wire_props,
};
#[cfg(all(
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
    any(unix, windows)
))]
pub use litchi_ops::{open_prepared, open_prepared_with};
#[cfg(litchi_unified)]
pub use unified::{open, open_bytes, open_bytes_with, open_with};

// One entry of `format::pptx::Pptx::slide_catalog`, also named at the root.
#[cfg(feature = "pptx")]
pub use litchi_ops::format::pptx::SlideDescriptor;

#[cfg(litchi_unified)]
pub use tolerance::ToleranceReport;

// Re-export commonly used types
pub use common::{FileFormat, Length, PlaceholderType, RGBColor, ShapeType};

#[cfg(litchi_unified)]
pub use common::{detect_file_format, detect_file_format_from_bytes};

#[cfg(all(
    any(feature = "docx", feature = "pptx", feature = "xlsx", feature = "xlsb"),
    any(unix, windows)
))]
pub use common::detection::{PreparedDetection, detect_and_prepare};

#[cfg(all(
    test,
    feature = "docx",
    feature = "pptx",
    feature = "xlsx",
    feature = "xlsb",
    feature = "opc",
    feature = "ooxml-common"
))]
mod standalone_ooxml_facade_tests {
    #[test]
    fn exposes_each_standalone_owner_without_an_outer_namespace() {
        let _: Option<super::docx::Package> = None;
        let _: Option<super::pptx::Package> = None;
        let _: Option<super::xlsx::Workbook> = None;
        let _: Option<super::xlsb::Workbook> = None;
        let _: Option<super::docx::SourceLimits> = None;
        let _: Option<super::pptx::SourceLimits> = None;
        let _: Option<super::xlsx::SourceLimits> = None;
        let _: Option<super::xlsb::SourceLimits> = None;
        let _: Option<super::opc::OpcPackage> = None;
        let _: Option<super::ooxml_common::custom::Props> = None;
    }
}

#[cfg(all(
    test,
    feature = "odp",
    feature = "ods",
    feature = "odt",
    feature = "odf-common"
))]
mod standalone_odf_facade_tests {
    #[test]
    fn exposes_each_standalone_owner_without_an_outer_namespace() {
        let _: Option<super::odp::Presentation> = None;
        let _: Option<super::ods::Workbook> = None;
        let _: Option<super::odt::Package> = None;
        let _: Option<super::ods::Package> = None;
        let _: Option<super::odp::Package> = None;
        let _: Option<super::odt::Document> = None;
        let _: Option<super::odf_common::detect::Format> = None;
    }
}

#[cfg(all(
    test,
    feature = "odg",
    feature = "odc",
    feature = "odi",
    feature = "odb",
    feature = "odm",
    feature = "oth"
))]
mod standalone_odf_object_facade_tests {
    #[test]
    fn exposes_the_format_named_object_and_template_modules() {
        let _: Option<super::odg::Package> = None;
        let _: Option<super::odg::Drawing> = None;
        let _: Option<super::odc::Package> = None;
        let _: Option<super::odc::Chart> = None;
        let _: Option<super::odi::Package> = None;
        let _: Option<super::odi::Image> = None;
        let _: Option<super::odb::Package> = None;
        let _: Option<super::odb::Database> = None;
        let _: Option<super::odm::Package> = None;
        let _: Option<super::odm::Document> = None;
        let _: Option<super::oth::Package> = None;
        let _: Option<super::oth::Document> = None;
    }

    #[allow(dead_code)]
    fn format_specific_openers(path: &std::path::Path) {
        let _ = super::odg::Package::open(path);
        let _ = super::odc::Package::open(path);
        let _ = super::odi::Package::open(path);
        let _ = super::odb::Package::open(path);
        let _ = super::odm::Package::open(path);
        let _ = super::oth::Package::open(path);
    }
}

/// The user guide under `docs/`: `cargo test --doc --all-features` compiles
/// (and, where they need no input file, runs) every Rust example in it.
#[cfg(all(doctest, feature = "all"))]
mod user_guide {
    #[doc = include_str!("../../../docs/getting-started.md")]
    mod getting_started {}
    #[doc = include_str!("../../../docs/guide/reading.md")]
    mod reading {}
    #[doc = include_str!("../../../docs/guide/editing.md")]
    mod editing {}
    #[doc = include_str!("../../../docs/guide/saving.md")]
    mod saving {}
    #[doc = include_str!("../../../docs/guide/converting.md")]
    mod converting {}
    #[doc = include_str!("../../../docs/guide/raw-parts.md")]
    mod raw_parts {}
    #[doc = include_str!("../../../docs/guide/spreadsheets.md")]
    mod spreadsheets {}
    #[doc = include_str!("../../../docs/guide/presentations.md")]
    mod presentations {}
    #[doc = include_str!("../../../docs/guide/word-documents.md")]
    mod word_documents {}
    #[doc = include_str!("../../../docs/guide/iwork.md")]
    mod iwork {}
    #[doc = include_str!("../../../docs/guide/odf.md")]
    mod odf {}
    #[doc = include_str!("../../../docs/guide/errors-and-limits.md")]
    mod errors_and_limits {}
    #[doc = include_str!("../../../docs/guide/security.md")]
    mod security {}
}

#[cfg(test)]
#[path = "../build/format_features.rs"]
mod format_features;

/// The build script derives `cfg(litchi_unified)` from the format features
/// in `Cargo.toml`; these tests pin what it derives.
#[cfg(test)]
mod format_feature_tests {
    use super::format_features::format_features;

    /// The 21 claimed formats of `docs/FEATURE_MATRIX.md`, by facade feature.
    const FORMATS: [&str; 21] = [
        "doc",
        "docx",
        "ppt",
        "pptx",
        "xls",
        "xlsx",
        "xlsb",
        "rtf",
        "odt",
        "ods",
        "odp",
        "oth",
        "odm",
        "odg",
        "odc",
        "odi",
        "odb",
        "odf-formula",
        "pages",
        "keynote",
        "numbers",
    ];

    #[test]
    fn every_claimed_format_feature_gates_the_unified_entry_point() {
        let mut derived = format_features(include_str!("../Cargo.toml"));
        derived.sort_unstable();
        let mut expected = FORMATS.map(str::to_owned).to_vec();
        expected.sort_unstable();
        assert_eq!(
            derived, expected,
            "each format feature must enable \"litchi-ops/<format>\"; a feature that does not \
             builds a facade without `litchi::open`"
        );
    }

    #[test]
    fn every_format_feature_names_a_litchi_ops_feature() {
        let ops = include_str!("../../litchi-ops/Cargo.toml");
        let declared = |name: &str| {
            ops.lines().any(|line| {
                line.strip_prefix(name)
                    .is_some_and(|rest| rest.trim_start().starts_with('='))
            })
        };
        for feature in FORMATS {
            assert!(declared(feature), "litchi-ops has no `{feature}` feature");
        }
    }

    #[test]
    fn parser_reads_multi_line_arrays_and_skips_weak_items_and_comments() {
        let manifest = r#"
[package]
name = "x" # "litchi-ops/not-a-feature"

[features]
default = []
# odd = ["litchi-ops/commented"]
one = ["dep:a", "litchi-ops/one"]
two = [
    "dep:b",
    # "litchi-ops/ignored",
    "litchi-ops/two",
]
weak = ["litchi-ops?/encryption"]
aggregate = ["one", "two"]

[dependencies]
three = ["litchi-ops/three"]
"#;
        assert_eq!(format_features(manifest), ["one", "two"]);
    }

    #[cfg(litchi_unified)]
    #[test]
    fn the_unified_entry_point_is_present() {
        let error = crate::open("/nonexistent/litchi-missing.docx").unwrap_err();
        assert_eq!(error.code(), crate::Code::FileNotFound);
    }
}
