use super::{
    BookmarkEntry, CommentEntry, DocumentAssociatedStrings, FormattedNote, FormattingRevision,
    GlossaryMetadata, HeaderAnchor, HeaderFooterBlockData, NumberingWriter, ProofingTables,
    SavedByTable, SectionHeaderFooter, SmartTagEntry, SmartTagRecognizerRange, WritableParagraph,
    WritableTable, WriterPicture, WriterShape,
};
use crate::encryption::EncryptionProfile;
use zeroize::Zeroizing;

/// DOC file writer
///
/// Provides methods to create and modify DOC files.
pub struct Builder {
    pub(in crate::writer::core) template: bool,
    pub(in crate::writer::core) font_definitions: std::collections::BTreeMap<String, Vec<u8>>,
    pub(in crate::writer::core) equations: Vec<(u32, crate::EquationContent)>,
    /// Paragraphs in the document
    pub(in crate::writer::core) paragraphs: Vec<WritableParagraph>,
    /// Tables in the document
    pub(in crate::writer::core) tables: Vec<WritableTable>,
    /// Tables placed in the paragraph flow: (paragraphs before the table,
    /// table index).
    pub(in crate::writer::core) flow_tables: Vec<(usize, usize)>,
    /// Header/footer paragraphs (`None` means the story is not set).
    /// Indices map to plcfHdd entries (following Apache POI `HeaderStories` indexing):
    /// 0..5: footnote/endnote separators (unused here)
    /// 6: even header, 7: odd header, 10: first header
    /// 8: even footer, 9: odd footer, 11: first footer
    pub(in crate::writer::core) header_even: Option<Vec<HeaderFooterBlockData>>,
    pub(in crate::writer::core) header_odd: Option<Vec<HeaderFooterBlockData>>,
    pub(in crate::writer::core) header_first: Option<Vec<HeaderFooterBlockData>>,
    pub(in crate::writer::core) footer_even: Option<Vec<HeaderFooterBlockData>>,
    pub(in crate::writer::core) footer_odd: Option<Vec<HeaderFooterBlockData>>,
    pub(in crate::writer::core) footer_first: Option<Vec<HeaderFooterBlockData>>,
    /// An explicit document setting can keep even slots inactive or empty.
    pub(in crate::writer::core) facing_pages: Option<bool>,
    /// Section-specific header/footer stories.
    pub(in crate::writer::core) section_header_footers: Vec<SectionHeaderFooter>,
    /// Footnote entries
    pub(in crate::writer::core) footnotes: Vec<FormattedNote>,
    /// Endnote entries
    pub(in crate::writer::core) endnotes: Vec<FormattedNote>,
    /// Comments
    pub(in crate::writer::core) comments:
        Vec<(CommentEntry, Option<crate::writer::footnotes::MarkFormat>)>,
    /// Standard bookmarks
    pub(in crate::writer::core) bookmarks: Vec<BookmarkEntry>,
    /// Embedded smart-tag bookmarks and property bags.
    pub(in crate::writer::core) smart_tags: Vec<SmartTagEntry>,
    /// Smart-tag recognizer processing-state ranges.
    pub(in crate::writer::core) smart_tag_recognizer_ranges: Vec<SmartTagRecognizerRange>,
    /// Optional spelling and grammar proofing-state PLCFs.
    pub(in crate::writer::core) proofing_tables: ProofingTables,
    /// Mandatory fixed associated-document string table.
    pub(in crate::writer::core) associated_strings: DocumentAssociatedStrings,
    /// Optional Word 97/2000 save-history table.
    pub(in crate::writer::core) saved_by_table: Option<SavedByTable>,
    /// Optional glossary-only `AutoText` metadata over the main story.
    pub(in crate::writer::core) glossary_metadata: Option<GlossaryMetadata>,
    /// Optional distinct AutoText-only document attached to this template.
    pub(in crate::writer::core) attached_glossary: Option<Box<Builder>>,
    /// Property revision metadata for the writer's single document section
    pub(in crate::writer::core) section_formatting_revision: Option<FormattingRevision>,
    /// Explicit column geometry for the writer's single document section.
    pub(in crate::writer::core) section_columns: Option<crate::section::columns::Layout>,
    /// Explicit column geometry for sections written through the initial SEPX.
    pub(in crate::writer::core) section_column_layouts:
        Vec<Option<crate::section::columns::Layout>>,
    /// Whether section columns are populated from right to left.
    pub(in crate::writer::core) section_right_to_left: bool,
    /// Section-wide glyph and line flow.
    pub(in crate::writer::core) section_text_flow: crate::TextFlow,
    /// Explicit page-border edges and placement for the single section.
    pub(in crate::writer::core) section_page_borders: Option<crate::section::borders::Borders>,
    /// Page geometry and numbering supplied by the converter in section order.
    pub(in crate::writer::core) page_setup: Vec<Vec<crate::body_text::SectionValue>>,
    /// Main-story CPs at which a new section starts.
    pub(in crate::writer::core) section_breaks: Vec<u32>,
    /// Numbering writer for list tables
    pub(in crate::writer::core) numbering: NumberingWriter,
    /// User-defined styles appended after the fifteen fixed style slots
    pub(in crate::writer::core) styles: Vec<crate::writer::stylesheet::StyleDefinition>,
    /// Inline pictures embedded via [`Builder::insert_picture`]
    pub(in crate::writer::core) pictures: Vec<WriterPicture>,
    /// Primitive drawing shapes embedded via [`Builder::insert_floating_shape`]
    pub(in crate::writer::core) shapes: Vec<WriterShape>,
    /// Text boxes anchored in the header story, in insertion order.
    pub(in crate::writer::core) header_shapes: Vec<WriterShape>,
    /// Pictures anchored in the header story, in insertion order.
    pub(in crate::writer::core) header_pictures: Vec<WriterPicture>,
    /// Anchor paragraphs appended to header paragraph lists, in insertion
    /// order (one per header floating item).
    pub(in crate::writer::core) header_anchors: Vec<HeaderAnchor>,
    /// Next shape id to allocate (shared by pictures and drawing shapes).
    pub(in crate::writer::core) next_shape_id: u32,
    /// Password-to-open settings. The password is wiped when replaced, cleared, or dropped.
    pub(in crate::writer::core) encryption: Option<WriterEncryption>,
    /// Complete inert MS-OVBA project written under the MS-DOC `Macros` storage.
    pub(in crate::writer::core) vba_project: Option<litchi_vba::Payload>,
    /// Document properties for the `\x05SummaryInformation` and
    /// `\x05DocumentSummaryInformation` streams, which name litchi as the
    /// application unless one is set.
    pub(in crate::writer::core) properties: litchi_ole_common::property_set::SummaryProperties,
    /// Typed document-editing protection flags written to the DOP.
    pub(in crate::writer::core) protection:
        Option<crate::parts::document_properties::ProtectionSettings>,
}

pub(in crate::writer::core) struct WriterEncryption {
    pub(in crate::writer::core) profile: EncryptionProfile,
    pub(in crate::writer::core) password: Zeroizing<String>,
}

impl Builder {
    /// Mark the main document as a Word template (.dot).
    pub fn set_template(&mut self, template: bool) {
        self.template = template;
    }
}

impl Builder {
    /// Supply the page settings of the next section in document order.
    #[doc(hidden)]
    pub fn push_page_setup(&mut self, values: Vec<crate::body_text::SectionValue>) {
        self.page_setup.push(values);
    }
}
