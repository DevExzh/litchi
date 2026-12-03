//! Word 6.0 and Word 95 (`.doc`) documents.
//!
//! Word 6.0 (1993) and Word 95 (Word 7.0) wrote the compound-file binary
//! format that MS-DOC later extended. They keep every table that Word 97
//! moved into the `0Table`/`1Table` stream inside `WordDocument`, store text
//! as 8-bit characters in the document's code page, and encode property
//! modifiers with one-byte opcodes.
//!
//! [`crate::Package`] opens such a file directly: the reader parses the
//! Word 6.0/95 structures and presents them through the same
//! [`crate::Document`] model as a Word 97 document, so paragraphs, runs,
//! tables, fields, notes, headers, sections and styles read the same way.
//! [`crate::Document::word_version`] names the release that wrote the file.
//!
//! Style indexes are those of the Word 97 stylesheet the reader builds, not
//! the file's own: Normal, the nine headings and Default Paragraph Font keep
//! the fixed indexes Word 97 gives them, and the other styles take the
//! indexes from 15 on in their stored order, without the stored
//! stylesheet's empty slots. Every style keeps its name.
//!
//! The 8-bit table strings decode in the table character set
//! (`chseTables`: Mac Roman for a Macintosh file, otherwise normally the
//! Windows code page of the document language), with one exception taken
//! from LibreOffice's Word 6/95 reader: Word 6.0/95 style names and comment
//! authors and initials are Windows-1252. Word for Windows 2.0 and Word for
//! Macintosh 4/5 style names and comment authors use the table character
//! set.
//!
//! The associated strings (`SttbfAssoc`) read as
//! [`crate::Document::associated_strings`]. A Word 6.0/95 file usually also
//! stores its summary properties in a `\u{5}SummaryInformation` property
//! set, which takes precedence in [`crate::Package::metadata`]: a field the
//! property set leaves absent or empty, or every field when the file has no
//! property set, comes from the associated strings (template, title,
//! subject, keywords, comments as the description, author and last author).
//! When the property-set stream is in the container but unreadable,
//! [`crate::Package::metadata`] still fails, and
//! [`crate::Package::readable_metadata`] carries the associated strings.
//!
//! The format is read-only. Everything the reader cannot carry into the
//! document model is listed, never dropped silently: each entry appears in
//! [`crate::Document::tolerance_report`] as a [`crate::Defect::Word6`] entry
//! with the [`Defect`] class and the original `WordDocument` location, and
//! [`crate::Document::word6_omissions`] lists the omitted feature kinds.
//!
//! Word for Windows 2.0 wrote the same kind of document as one flat file,
//! without a compound file, with a smaller FIB, character properties stored
//! as a fixed structure rather than SPRMs, and other opcodes. The reader
//! translates such a file into the Word 6.0/95 structures and reads it the
//! same way: [`crate::Document::word_version`] returns
//! [`crate::word6::Version::Word2`], its omissions are listed the same way,
//! and what is particular to Word 2.0 is recorded as a
//! [`crate::Defect::Word2`] entry with a [`crate::word6::Word2Defect`]
//! class. Word for Macintosh 4/5 wrote the Word 2.0 structures big-endian,
//! with its own FIB layout, a font table that names Macintosh font numbers
//! and its own character property layout; it is read through the same
//! translation and reported as [`crate::word6::Version::MacWord`]. Word for
//! Windows 1.x files are not read; Word for DOS files are read through
//! [`crate::write`].
//!
//! Far East (double-byte) Word 6.0/95 documents and those that store 16-bit
//! characters are refused with [`crate::Error::UnsupportedLegacyDocument`].
//! An edit of any of these packages returns [`crate::Error::ReadOnly`].

mod fib;
mod fkp;
mod lower;
mod sprm;
mod strings;
mod styles;
mod text;
mod word2;

pub use fib::Fib;
pub(crate) use lower::{Lowered, lower};
pub(crate) use word2::{lower as lower_word2, lower_mac as lower_mac_word};

impl crate::Package {
    /// The Word for Windows 2.0 or Word 6.0/95 release that wrote this
    /// package's document, or `None` for a Word 97 or later document; see
    /// [`crate::Document::word_version`].
    #[must_use]
    pub fn word_version(&self) -> Option<Version> {
        self.document().word_version()
    }

    /// Refuse a change to a package older than Word 97 (Word for Windows
    /// 2.0, Word 6.0/95 or Word for MS-DOS), which is read-only.
    pub(crate) fn refuse_read_only(&self) -> crate::Result<()> {
        match self.document().legacy_version() {
            Some(version) => Err(crate::Error::ReadOnly(version)),
            None => Ok(()),
        }
    }
}

/// The Word release that wrote a Word 6.0/95 or Word for Windows 2.0
/// document.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Version {
    /// Word for Windows 2.0 (`wIdent` 0xA5DB, `nFib` 0x002D), a file
    /// stored without a compound file.
    Word2,
    /// Word for Macintosh 4.0 or 5.x (`wIdent` 0xFE37, `nFib` 0x0023,
    /// big-endian), a file stored without a compound file. The files do not
    /// say which of the two releases wrote them.
    MacWord,
    /// Word 6.0 for Windows or the Macintosh (`nFib` 0x0065 through 0x0067).
    Word6,
    /// Word 95, also called Word 7.0 (`nFib` 0x0068 and 0x0069).
    Word95,
}

impl Version {
    /// The Word 6.0/95 release for an `nFib` value, or `None` outside
    /// 0x0065..=0x0069. A Word for Windows 2.0 file is recognised by its
    /// `wIdent`, not by `nFib`.
    #[must_use]
    pub const fn from_nfib(nfib: u16) -> Option<Self> {
        match nfib {
            0x0065..=0x0067 => Some(Self::Word6),
            0x0068 | 0x0069 => Some(Self::Word95),
            _ => None,
        }
    }

    /// The release's name, as Word's own documentation spells it.
    #[must_use]
    pub const fn name(self) -> &'static str {
        match self {
            Self::Word2 => "Word for Windows 2.0",
            Self::MacWord => "Word for Macintosh 4/5",
            Self::Word6 => "Word 6.0",
            Self::Word95 => "Word 95",
        }
    }
}

impl std::fmt::Display for Version {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(self.name())
    }
}

/// A Word 6.0/95 feature the document model does not carry.
///
/// The text of every omitted feature stays in the document; what is lost is
/// the feature's own structure, as each variant says.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
#[non_exhaustive]
pub enum Omission {
    /// Paragraph auto-numbering (`ANLD`, `sprmPAnld`, `sprmPNLvlAnm`) and
    /// section outline numbering (`OLST`, `sprmSOlstAnm`). The paragraphs
    /// keep their text and formatting but have no place in the Word 97 list
    /// model (list tables and `iLfo`), so a conversion does not carry their
    /// numbering. In a Word 6.0/95 document the numbering itself is read:
    /// see [`crate::parts::pap::ParagraphProperties::legacy_numbering`] and
    /// [`crate::section::Section::outline_numbering`]; the list labels it
    /// shows come from [`crate::Document::list_label_resolver`].
    AutoNumbering,
    /// Drawing-layer objects (`PlcfdoaMom`/`PlcfdoaHdr`): lines, shapes and
    /// the frames of text boxes. A text box's text stays in its story.
    DrawingObjects,
    /// An inline picture whose stored form is not a Windows metafile, such
    /// as an embedded bitmap or a linked file. The run keeps its character.
    Picture,
    /// WordBasic macros and the macro story of a template.
    Macros,
    /// The ranges comments cover (`PlcfAtnbkf`/`PlcfAtnbkl`). Each comment
    /// keeps its text, author and reference position.
    CommentRanges,
    /// Glossary (AutoText) entries of a template.
    Glossary,
    /// Keyboard, menu and toolbar customizations (`Cmds`).
    Customizations,
    /// A text box story's positioning table (`PlcftxbxTxt`). The text box
    /// text stays in the document text.
    TextBoxes,
}

impl Omission {
    /// A short, stable description of what is not carried.
    #[must_use]
    pub const fn description(self) -> &'static str {
        match self {
            Self::AutoNumbering => "auto-numbered paragraphs carry no list numbering",
            Self::DrawingObjects => "drawing-layer objects are not read",
            Self::Picture => "a picture that is not a Windows metafile is not read",
            Self::Macros => "WordBasic macros are not read",
            Self::CommentRanges => "comment ranges are not read; comments keep their position",
            Self::Glossary => "glossary (AutoText) entries are not read",
            Self::Customizations => "keyboard, menu and toolbar customizations are not read",
            Self::TextBoxes => "text box positions are not read; their text is kept",
        }
    }
}

/// The class of a Word 6.0/95 deviation the reader repaired, or of a feature
/// it omitted.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what reading a Word 6.0/95 document may change. Every variant is applied
/// under every [`crate::Leniency`] variant and recorded as a
/// [`crate::Defect::Word6`] entry. The recorded
/// [`crate::ToleratedDefect::context`] is the byte offset in the original
/// `WordDocument` stream (for a Word for Windows 2.0 document, in the file)
/// of the structure concerned, or the one-byte Word 6 SPRM opcode for the
/// SPRM classes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// A feature the document model does not carry; see [`Omission`]. The
    /// context is the offset of the feature's table, or 0.
    Omitted(Omission),
    /// A SPRM opcode Word 6.0/95 does not define. As in LibreOffice, it is
    /// read as a variable-length SPRM with a length byte and skipped.
    UnknownSprm,
    /// A Word 6.0/95 property with no Word 97 counterpart in the document
    /// model (for example a relative font-size change). The SPRM is skipped;
    /// its run or paragraph keeps every other property. Recorded once per
    /// opcode.
    UnmappedSprm,
    /// A paragraph or section Boolean byte, or a line-spacing multiple flag
    /// (`LSPD.fMultLinespace`), was neither 0 nor 1. It is lowered as the
    /// value LibreOffice's Word 6 reader gives it: the low bit for keep
    /// lines, keep with next, page break before and widow control; true only
    /// for 1 for the row end and the multiple flag; true for any nonzero
    /// value for line numbering, hyphenation and the section flags.
    /// Recorded once per opcode.
    BooleanOperand,
    /// A section's column SPRMs named columns the section does not have, or
    /// described unequal columns without every width and spacing. The extra
    /// entries are dropped and such a section has evenly spaced columns.
    SectionColumns,
    /// A table row's cell boundaries decreased. Each boundary below the one
    /// before it is raised to it, leaving a zero-width cell.
    TableBoundary,
    /// A tab-stop change (`sprmPChgTabsPapx`) listed its positions out of
    /// order or more than once. The positions are sorted, as Word 97
    /// requires, and a repeated position keeps its last definition.
    /// Recorded once per document.
    TabStops,
    /// Fast-saved pieces shared their bytes so often that confining the
    /// table properties of a piece modifier to its row ends would split the
    /// piece table past one split per piece and paragraph. The remaining
    /// pieces keep their whole modifier. Recorded once per document.
    PieceSplit,
    /// A property group ended inside a SPRM. The incomplete SPRM is dropped;
    /// the SPRMs before it are kept.
    TruncatedSprm,
    /// The `PlcfBteChpx` or `PlcfBtePapx` listed fewer pages than the FIB's
    /// `cpnBte` count, as Word 6.0 writes when it runs short of memory. The
    /// missing entries are completed from `pnChpFirst`/`pnPapFirst` with
    /// consecutive pages, as Word and LibreOffice do.
    IncompleteBinTable,
    /// A formatted disk page (`FKP`) or bin-table entry outside the stream,
    /// or with an unreadable layout. Its runs read with default properties.
    FormattedDiskPage,
    /// A style property Word 97 does not allow in a style definition. The
    /// property is dropped from the style; the context is the style index.
    StyleProperty,
    /// A user-defined style without a name. It is named "Style" followed by
    /// its Word 97 style index, so every style stays addressable by name.
    StyleName,
    /// A style whose base or next style index names no style. The link reads
    /// as absent (base) or as the style itself (next).
    StyleLink,
    /// A font that names a double-byte character set in a document that is
    /// not a Far East document. Its text is decoded with the document code
    /// page, as LibreOffice falls back to.
    FontCharacterSet,
    /// A comment story started with the page-number heading field Word 6
    /// prints above a comment. The story starts at its U+0005 reference
    /// mark instead, as in Word 97; the heading stays in the document text.
    /// Recorded once per document.
    CommentHeading,
    /// A header or footer story the section flags call for but the
    /// `PlcfHdd` does not list, or the reverse. The story reads as empty, or
    /// the unlisted story is ignored.
    HeaderStory,
    /// A section, note or field table whose character positions or entries
    /// are inconsistent. The table reads as absent.
    Table,
    /// An auto-numbering property (`sprmPAnld`, `sprmPNLvlAnm` or
    /// `sprmSOlstAnm`) that LibreOffice's Word 6 reader reads past: a
    /// descriptor shorter than an `ANLD` or `OLST`, or a level above 12, is
    /// dropped; an undefined number format reads as decimal; a color index
    /// above 16 as automatic color; an indent or spacing beyond 22 inches
    /// is clamped; a flag byte other than 0 or 1 reads as true; text longer
    /// than the descriptor holds is dropped. The context is the property
    /// group's offset, or the Word 6 opcode for a repaired field, recorded
    /// once per opcode.
    AutoNumbering,
}

impl Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::Omitted(omission) => omission.description(),
            Self::UnknownSprm => "skipped an undefined Word 6 SPRM as a variable-length SPRM",
            Self::UnmappedSprm => "skipped a Word 6 property that has no Word 97 counterpart",
            Self::BooleanOperand => "read the non-0/1 Boolean operand as Word 6 readers do",
            Self::SectionColumns => "dropped the inconsistent column entries of the section",
            Self::TableBoundary => "raised each decreasing cell boundary to the one before it",
            Self::TabStops => "sorted the tab-stop positions and dropped repeated ones",
            Self::PieceSplit => "applied the piece modifiers unsplit past the split limit",
            Self::TruncatedSprm => "dropped a SPRM that its property group truncates",
            Self::IncompleteBinTable => {
                "completed the bin table with consecutive formatted disk pages"
            },
            Self::FormattedDiskPage => "read an unreadable formatted disk page as unformatted",
            Self::StyleProperty => "dropped a property Word 97 does not allow in a style",
            Self::StyleName => "named an unnamed user-defined style after its index",
            Self::StyleLink => "read a style link that names no style as absent",
            Self::FontCharacterSet => {
                "decoded a double-byte font's text with the document code page"
            },
            Self::CommentHeading => {
                "started each comment at its reference mark, after its heading field"
            },
            Self::HeaderStory => "reconciled the header stories with the section flags",
            Self::Table => "read an inconsistent table as absent",
            Self::AutoNumbering => {
                "read the auto-numbering property the way Word 6 readers read past it"
            },
        }
    }
}

/// The class of a Word for Windows 2.0 or Word for Macintosh 4/5 deviation
/// the reader repaired while translating the document into the Word 6.0/95
/// structures.
///
/// Everything else the reading of such a document repairs or omits is
/// recorded as for Word 6.0/95, as a [`crate::Defect::Word6`] entry; then a
/// SPRM opcode in the context is the Word 6 opcode of the translated
/// property. This enumeration is closed by design. Every variant is applied
/// under every [`crate::Leniency`] variant and recorded as a
/// [`crate::Defect::Word2`] entry whose context each variant names.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Word2Defect {
    /// A SPRM opcode Word for Windows 2.0 does not define. As in
    /// LibreOffice, it is read as a variable-length SPRM with a length byte
    /// and skipped; in a Word for Macintosh group, whose undefined opcodes
    /// have other framings, it ends the group. The context is the opcode.
    /// Recorded once per opcode.
    UnknownSprm,
    /// A Word 2.0 property with no counterpart in the document model, such
    /// as a right-to-left property or the facing-columns flag. It is
    /// skipped; the run, paragraph or section keeps every other property.
    /// The context is the Word 2.0 SPRM opcode, for a character property the
    /// opcode LibreOffice gives it. Recorded once per opcode.
    UnmappedSprm,
    /// A character flag the document model does not carry: a Word 2.0
    /// system-vanish flag, or a Word for Macintosh flag or
    /// colour value whose meaning is not known. The context is the file
    /// offset of the character property group. Recorded once per document.
    CharacterFlag,
    /// An unresolved sequence-numbering property or a WinWord 2 numbered-run
    /// flag (`fNumRun`). The flagged run keeps its stored text even when
    /// [`crate::Document::list_label_resolver`] supplies a paragraph label.
    /// The context is the first affected property group's file offset.
    UnresolvedSequenceNumbering,
    /// Revision-marked (deleted or inserted) text. Word 2.0 records no
    /// revision author, so the marks are not carried: the text reads as
    /// ordinary text, as LibreOffice shows it. The context is the file
    /// offset of the property group. Recorded once per document.
    RevisionMark,
    /// A Word for Macintosh table whose content the reader does not
    /// interpret, such as a page or paragraph-height cache, the stylesheet
    /// as first saved, or the document properties after the gutter (the
    /// default tab width among them). It is not read; the context is its
    /// file offset.
    UnreadTable,
    /// A Word for Macintosh character names a font number that the file's
    /// font table does not name. Macintosh font numbers differ between
    /// systems (the corpus reassigns even the standard ones), so the number
    /// is not resolved; the character keeps its style's font. The context is
    /// the font number. Recorded once per number.
    UnknownFont,
    /// A Word for Macintosh property whose stored layout this reader does
    /// not know for certain: borders, shading, frame positions and the
    /// table and character properties other than those read. It is skipped;
    /// the context is its Word 2.0 SPRM opcode, recorded once per opcode.
    /// A fast-saved piece's property group is skipped whole; the context is
    /// the group's file offset, recorded once per group.
    UnverifiedProperty,
}

impl Word2Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnknownSprm => "skipped an undefined Word 2.0 SPRM as a variable-length SPRM",
            Self::UnmappedSprm => "skipped a Word 2.0 property that has no Word 97 counterpart",
            Self::UnresolvedSequenceNumbering => {
                "kept the stored text for unresolved sequence numbering"
            },
            Self::CharacterFlag => "dropped a character flag the document model does not carry",
            Self::RevisionMark => "read Word 2.0 revision-marked text as ordinary text",
            Self::UnreadTable => "did not read a Word for Macintosh table it does not interpret",
            Self::UnknownFont => "kept the style's font for a font number the file does not name",
            Self::UnverifiedProperty => {
                "skipped a Word for Macintosh property whose layout is not known"
            },
        }
    }
}
