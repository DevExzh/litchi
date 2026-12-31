//! Repair reporting for non-structural defects in RTF documents.
//!
//! Two kinds of repair can happen while a document is read, and both are
//! *recorded*, so a caller can enumerate exactly what changed through
//! [`ToleranceReport`]. Nothing is swallowed silently, and nothing outside the
//! closed defect enumerations changes: resource limits, group-nesting depth,
//! allocation failures, and the root `{\rtf` framing remain hard errors under
//! every [`Leniency`] variant.
//!
//! **Word-compatible repairs** are applied under every [`Leniency`] variant,
//! including the default [`Leniency::Strict`]. They cover syntax RTF 1.9.1
//! leaves without reader behavior but real producers emit anyway — syntax
//! Word and LibreOffice read past without complaint, so rejecting it would
//! cost the caller the entire document. Each substitutes the interpretation
//! documented on the corresponding [`SyntaxDefect`], [`ParameterDefect`], or
//! [`UnicodeDefect`] variant.
//!
//! **Opt-in repairs** involve a judgment call — the deviation can hide real
//! corruption — and stay gated by named [`Leniency`] variants.
//!
//! This mirrors the contract `litchi-doc` and `litchi-xls` provide for legacy
//! binary documents so every reader behaves the same way.

/// Upper bound on individually recorded defects.
///
/// A hostile or merely enormous document must not be able to make the report
/// grow without limit. Defects beyond this bound are counted, not stored; see
/// [`ToleranceReport::unrecorded`].
pub const MAX_RECORDED_DEFECTS: usize = 1024;

/// How the reader treats non-structural document defects.
///
/// Structural defects — exceeded resource limits, excessive group nesting,
/// allocation failure, or a missing `{\rtf` root — are hard errors under every
/// variant. The Word-compatible repairs are applied and recorded under every
/// variant, including [`Leniency::Strict`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum Leniency {
    /// Reject every defect whose repair requires opting in.
    ///
    /// This is the default: Word-compatible repairs are still applied and
    /// recorded in the [`ToleranceReport`].
    #[default]
    Strict,
    /// Also close groups still open at end of input (see
    /// [`SyntaxDefect::UnclosedGroup`]).
    ///
    /// Word closes the open groups of a truncated document; LibreOffice
    /// rejects it. A missing closing brace can mean the file lost its tail,
    /// so the repair is opt-in.
    TolerateUnclosedGroups,
    /// Also decode malformed `\'hh` escapes (see
    /// [`SyntaxDefect::MalformedHexEscape`]).
    ///
    /// A malformed escape can hide corrupted text, so the repair is opt-in.
    TolerateMalformedHexEscapes,
    /// Apply every opt-in syntax repair: both
    /// [`Self::TolerateUnclosedGroups`] and
    /// [`Self::TolerateMalformedHexEscapes`].
    TolerateSyntaxDefects,
}

impl Leniency {
    /// Whether groups still open at end of input are closed implicitly
    /// rather than rejected.
    #[inline]
    #[must_use]
    pub const fn tolerates_unclosed_groups(self) -> bool {
        matches!(
            self,
            Self::TolerateUnclosedGroups | Self::TolerateSyntaxDefects
        )
    }

    /// Whether malformed `\'hh` escapes are decoded rather than rejected.
    #[inline]
    #[must_use]
    pub const fn tolerates_malformed_hex_escapes(self) -> bool {
        matches!(
            self,
            Self::TolerateMalformedHexEscapes | Self::TolerateSyntaxDefects
        )
    }
}

/// A lexical or group-structure defect.
///
/// This enumeration is closed by design: together with [`ParameterDefect`]
/// and [`UnicodeDefect`] it is the exhaustive contract of what a read may
/// change about a document. The recorded [`ToleratedDefect::offset`] is the
/// byte offset of the offending syntax.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SyntaxDefect {
    /// A backslash was followed by a non-alphabetic character RTF 1.9.1 does
    /// not define as a control symbol (for example `\!` or `\;`).
    ///
    /// RTF 1.9.1 tells readers to ignore control symbols they do not
    /// recognize, and Word and LibreOffice do. The symbol is retained as an
    /// inert opaque control, exactly like an unknown control word, and is not
    /// interpreted as text. Repaired under every [`Leniency`] variant.
    UnknownControlSymbol,
    /// Content followed the root group's closing brace.
    ///
    /// Word and LibreOffice stop reading at the root group's closing brace
    /// (LibreOffice's tokenizer returns as soon as the group count reaches
    /// zero). The trailing tokens are ignored. Repaired under every
    /// [`Leniency`] variant.
    TrailingContentAfterRoot,
    /// A group was still open at end of input.
    ///
    /// Word closes every open group when a truncated document ends, keeping
    /// the content read so far. One defect is recorded per group closed, at
    /// the end-of-input offset. Repaired only under
    /// [`Leniency::TolerateUnclosedGroups`].
    UnclosedGroup,
    /// A `\'hh` escape did not carry two hexadecimal digits (`\'g1`, or
    /// `\'4` cut off by a brace or end of input).
    ///
    /// LibreOffice reads the two characters after `\'`, keeps the hex
    /// digits among them, and ignores the rest ("`\'<number><junk>` means
    /// `\'0<number>`"); Word recovers likewise. The escape yields the byte
    /// its valid digits spell, or nothing when it has none. A structural
    /// `\`, `{`, or `}` ends the escape early and is read normally. Repaired
    /// only under [`Leniency::TolerateMalformedHexEscapes`] or
    /// [`Leniency::TolerateSyntaxDefects`].
    MalformedHexEscape,
}

impl SyntaxDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnknownControlSymbol => {
                "ignored the undefined control symbol; it is retained as an inert opaque control"
            },
            Self::TrailingContentAfterRoot => {
                "ignored the content after the root group's closing brace"
            },
            Self::UnclosedGroup => "closed the group left open at end of input",
            Self::MalformedHexEscape => {
                "kept the escape's valid hex digits as one byte and dropped the rest"
            },
        }
    }
}

/// A control-word parameter whose shape the format does not allow.
///
/// This enumeration is closed by design. Each repair applies the
/// interpretation Word and LibreOffice give the same bytes, so a conforming
/// document never changes meaning. The recorded [`ToleratedDefect::offset`]
/// is the byte offset of the control word's backslash.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum ParameterDefect {
    /// A toggle control carried a parameter other than 0 or 1 (`\hyphpar2`).
    ///
    /// RTF toggles are on unless their parameter is zero; LibreOffice passes
    /// the parameter through and treats every nonzero value as on. The
    /// parameter is normalized to 1.
    NonBinaryToggle,
    /// A flag, symbol, or destination control carried a numeric parameter
    /// (`\page2`).
    ///
    /// LibreOffice's tokenizer documents that "flags ignore any parameter by
    /// definition", and Word does the same. The parameter is dropped. The
    /// emphasis-mark (`\acc*`) and associated-underline (`\aul*`) selectors,
    /// which Word and LibreOffice treat as toggles, are turned off by a zero
    /// parameter instead.
    UnexpectedParameter,
    /// A value control that requires a numeric parameter had none (`\fs`).
    ///
    /// LibreOffice substitutes the keyword's default value when the parameter
    /// is absent. The documented default for the control is substituted
    /// (zero unless the control defines another default).
    MissingParameter,
    /// A numeric parameter exceeded the signed 32-bit range but fit an
    /// unsigned 32-bit value (`\listtemplateid4294967295`).
    ///
    /// Word writes 32-bit identifiers such as `\listidN`, `\listtemplateidN`
    /// and `\bliptagN` as unsigned decimals. The value is read as the
    /// two's-complement signed value with the same 32 bits, so identifiers
    /// that refer to each other still match.
    UnsignedParameter,
    /// A numeric parameter did not fit 32 bits at all.
    ///
    /// LibreOffice's tokenizer converts the digits with `o3tl::toInt32`,
    /// which yields zero on overflow, and keeps reading. Zero is
    /// substituted; an overflowing `\uN` (any value beyond the signed
    /// 32-bit range) names no character and reads as U+FFFD. An overflowing
    /// `\binN` length is not repaired: it exceeds the binary payload limit
    /// and is a [`crate::SourceLimitKind::BinaryBytes`] limit error.
    OverflowingParameter,
    /// A value control's parameter lay outside the range the control
    /// defines, or the value had no meaning in its context (a table width
    /// value without its `\...ftsWidthN` unit).
    ///
    /// Word writes such values, and LibreOffice reads past them. Table
    /// preferred and invisible widths (`\trwWidthN`, `\clwWidthN` and their
    /// relatives) are clamped into their unit's range (0 to 5000 fiftieths
    /// of a percent, or 0 to 31680 twips), and a width value without its
    /// unit or with a null or auto unit is dropped. `\blipupiN` outside
    /// 1..=65535, `\ilvlN` outside 0..=8, `\linexN` outside 0..=31680 and a
    /// repeated or negative grouped `\info` statistic (`{\nofpagesN}`) are
    /// ignored, leaving the property at its inherited value.
    OutOfRangeValue,
}

impl ParameterDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::NonBinaryToggle => "treated the nonzero toggle parameter as on",
            Self::UnexpectedParameter => {
                "ignored the parameter the control does not define (a zero turns a toggled selector off)"
            },
            Self::MissingParameter => "substituted the control's default parameter",
            Self::UnsignedParameter => {
                "read the unsigned 32-bit parameter as the signed value with the same bits"
            },
            Self::OverflowingParameter => {
                "substituted zero for the parameter that overflows 32 bits"
            },
            Self::OutOfRangeValue => {
                "clamped the out-of-range value to its nearest bound, or ignored it when it has none"
            },
        }
    }
}

/// A Unicode escape the reader decoded lossily.
///
/// This enumeration is closed by design. The recorded
/// [`ToleratedDefect::offset`] is the byte offset of the escape sequence.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum UnicodeDefect {
    /// A `\uN` sequence contained a UTF-16 surrogate without its partner.
    ///
    /// Word and LibreOffice substitute U+FFFD REPLACEMENT CHARACTER, as the
    /// Unicode lossy-conversion rules prescribe, and keep reading. One defect
    /// is recorded per substituted surrogate.
    UnpairedSurrogate,
}

impl UnicodeDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnpairedSurrogate => "substituted U+FFFD for the unpaired UTF-16 surrogate",
        }
    }
}

/// A font-table charset or code page the reader cannot decode with.
///
/// This enumeration is closed by design. LibreOffice looks a font's
/// `\fcharset` up in a fixed table (`rtfcharsets.cxx`) and, when no row
/// matches, leaves the font without an encoding so its text uses the
/// document's `\ansicpg` code page; Word likewise falls back to the default
/// code page. Each repair applies that fallback, decoding lossily (U+FFFD for
/// bytes the fallback page does not define). The recorded
/// [`ToleratedDefect::offset`] is the byte offset of the font's `\fcharset`
/// or `\cpg` control.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum FontDefect {
    /// `\fcharsetN` named a charset outside the RTF 1.9.1 table (for example
    /// `\fcharset5`). The font is kept without a charset and its text uses
    /// the document code page.
    UnsupportedCharset,
    /// `\cpgN` named a code page the reader has no decoder for. The font
    /// (or embedded font file name) is kept without a code page and falls
    /// back to its charset or the document code page.
    UnsupportedCodePage,
    /// A defined charset with no code-page mapping in this reader (Symbol,
    /// the Macintosh CJK and script charsets, Johab, and the user-defined
    /// Arabic and Hebrew charsets) decoded text. The document code page is
    /// used instead. Recorded once per font, when the fallback is first
    /// used; a font that is declared but never decodes text conforms.
    UnmappedCharset,
    /// `\fprqN` carried a pitch other than the 0, 1, and 2 RTF 1.9.1
    /// ("Font Table") defines (Word writes `\fprq3`). LibreOffice ignores an undefined
    /// pitch; the font keeps the default pitch.
    InvalidPitch,
    /// A font-table name held bytes its code page leaves undefined. Word and
    /// LibreOffice convert font names with substitution; the undefined bytes
    /// become U+FFFD and the font is kept.
    UndecodableName,
}

impl FontDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnsupportedCharset => {
                "dropped the undefined charset; the font's text uses the document code page"
            },
            Self::UnsupportedCodePage => {
                "dropped the undecodable code page; the font falls back to its charset or the document code page"
            },
            Self::UnmappedCharset => {
                "decoded the font's text with the document code page, which its charset has no mapping for"
            },
            Self::InvalidPitch => "kept the default pitch for the undefined pitch value",
            Self::UndecodableName => "substituted U+FFFD for the name's undefined code-page bytes",
        }
    }
}

/// A destination the reader could not interpret as RTF 1.9.1 describes it.
///
/// This enumeration is closed by design. RTF 1.9.1 ("Destinations") tells a
/// reader to skip a
/// `{\*\dest ...}` group it does not support, and Word and LibreOffice also
/// read past destinations whose contents or placement deviate from the
/// grammar. Each variant names the substitute applied; the recorded
/// [`ToleratedDefect::offset`] is the byte offset of the group's opening
/// brace or of the control word the deviation starts at.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum DestinationDefect {
    /// A document property exceeded the decoder or aggregate information
    /// text budget. Its source remains available in the original document.
    OversizedInfoText,
    /// A starred destination held contents or sat in a place its grammar
    /// does not allow.
    ///
    /// RTF 1.9.1 ("Destinations") marks with `\*` the destinations a reader
    /// may skip, and a
    /// reader that does not interpret one ignores the whole group. This
    /// repair covers the destinations whose content the read model can do
    /// without: Word's legacy paragraph and section numbering
    /// (`{\*\pn ...}`, `{\*\pnseclvlN ...}`), which the `\pntext` and
    /// `\listtext` text accompanies, the `{\*\shppict ...}` picture wrapper,
    /// and destinations the reader does not know, as well as navigation
    /// entries' nested starred groups. The group is retained as inert opaque
    /// syntax, exactly like an unknown starred destination, so its bytes
    /// survive a save; its content is not part of the read model. Every
    /// other destination keeps its strict reading.
    UninterpretableDestination,
    /// A section-numbering level (`{\*\pnseclvlN ...}`) was defined again,
    /// or defined for the first time after the body text started.
    ///
    /// RTF 1.9.1 ("Section Formatting") lists `\pnseclvlN` among
    /// the section-formatting properties, and Word repeats the whole level
    /// table after each `\sectd`. The read model holds one document-wide
    /// definition per level, taken from the document header: the first
    /// definition is kept and a repeat is ignored, and a level a later
    /// section defines first has no document-wide default to extend and is
    /// ignored too.
    RepeatedSectionNumberingLevel,
    /// A table-of-contents entry carried its `\tcfN` or `\tclN` after the
    /// entry text or inside a nested formatting group, or more than once.
    ///
    /// The RTF 1.9.1 grammar ("Table of Contents Entries") places both
    /// controls once before the entry
    /// text, but Word writes `{\tc {\b Heading \tcl2}}`. The controls are
    /// applied wherever they occur in the entry; a repeated one replaces the
    /// earlier value, as every later RTF property control does.
    MisplacedEntryControl,
    /// A legacy text box (`\dptxbxtext`) contained a field, object,
    /// picture, or starred destination.
    ///
    /// The text box is read as plain text: a field or object contributes
    /// its result text, and a picture or starred destination is skipped, as
    /// a reader that does not interpret them would.
    LegacyTextBoxNestedDestination,
    /// A legacy drawing primitive carried property controls before its
    /// `\dpxN \dpyN \dpxsizeN \dpysizeN` geometry.
    ///
    /// RTF 1.9.1 ("Drawing Objects") orders a primitive
    /// `<dpsimpledpk> <dphead> <dpprops>`,
    /// while Word writes `\dpline` points, then line properties, then the
    /// geometry. The properties are applied to the primitive either way.
    DrawingPropertiesBeforeGeometry,
    /// A destination carried a control word its grammar does not list
    /// (Word writes `\ilvlN` and `\lsN` inside `{\*\pn ...}`).
    ///
    /// RTF 1.9.1 ("Conventions of an RTF Reader") tells readers to ignore
    /// control words they do not
    /// understand; the control is ignored and the rest of the destination
    /// read.
    IgnoredControl,
    /// A generated list marker (`{\pntext ...}` or `{\listtext ...}`)
    /// fell at the same body position as the previous marker of its kind,
    /// as the markers of paragraphs inside one table row do.
    ///
    /// RTF 1.9.1 ("Bullets and Numbering") tells readers that interpret
    /// paragraph numbering to ignore
    /// these groups. The read model keeps one marker per body position: the
    /// first is kept and the later one ignored; neither is document text.
    CoincidentListMarker,
    /// A `\shppict` or `\nonshppict` wrapper held a `\pict` without
    /// picture data.
    ///
    /// Word writes an empty `\nonshppict` picture when the `\shppict`
    /// beside it holds the same blip. The empty wrapper is retained as inert
    /// opaque syntax and contributes no picture.
    EmptyPictureCompatibility,
    /// A header/footer, note, or shape-text paragraph mixed superscript,
    /// subscript, or raised and lowered runs.
    ///
    /// The read model holds one character baseline per paragraph of these
    /// stories, and none for shape text. The paragraph keeps the baseline of
    /// its first run (shape text keeps none); the text of every run is read,
    /// and the source bytes are kept.
    MixedStoryBaseline,
    /// Markup the read model holds for the main body story only occurred
    /// elsewhere, such as in a table cell or a header: a SmartTag
    /// (`{\*\xmlopen ...}`, `{\*\xmlclose}`, or a close without an open
    /// tag), an embedded `{\object ...}`, or a soft break (`\softline`,
    /// `\softpage`, `\softcol`, `\softlheightN`).
    ///
    /// A SmartTag or object destination is retained as inert opaque syntax:
    /// the text a SmartTag wraps is read normally, and an object contributes
    /// nothing to the read model. A soft break, a layout hint without text,
    /// is ignored.
    UnplacedMarkup,
}

impl DestinationDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::OversizedInfoText => {
                "skipped a document property that exceeded the RTF text limit"
            },
            Self::UninterpretableDestination => {
                "retained the uninterpretable starred destination as inert opaque syntax"
            },
            Self::RepeatedSectionNumberingLevel => {
                "kept the first section-numbering level definition and ignored the repeat"
            },
            Self::MisplacedEntryControl => {
                "applied the misplaced table-of-contents entry control where it occurred"
            },
            Self::LegacyTextBoxNestedDestination => {
                "read the text box's nested field or object result as plain text and skipped other nested destinations"
            },
            Self::DrawingPropertiesBeforeGeometry => {
                "applied the drawing properties that preceded the primitive's geometry"
            },
            Self::IgnoredControl => "ignored the control word the destination does not define",
            Self::CoincidentListMarker => {
                "kept the first generated list marker at its body position and ignored the later one"
            },
            Self::EmptyPictureCompatibility => {
                "retained the picture wrapper without picture data as inert opaque syntax"
            },
            Self::MixedStoryBaseline => {
                "kept the paragraph's first character baseline for its later differing runs"
            },
            Self::UnplacedMarkup => {
                "retained the markup found outside the main body as inert syntax, or ignored a soft break there"
            },
        }
    }
}

/// Tracked-change markup the reader completed with a documented default.
///
/// This enumeration is closed by design. The recorded
/// [`ToleratedDefect::offset`] is the byte offset of the revised text.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum ReviewDefect {
    /// Revised text carried no `\revauthN`, or one the `\revtbl` does not
    /// list.
    ///
    /// RTF 1.9.1 ("Track Changes (Revision Mark) Properties") defines
    /// `\revauthN` as an index into the `\revtbl` and gives no default.
    /// Word 6 and Word 95 write `\revised` without an author, often without
    /// a revision table; LibreOffice imports such a revision with an unknown
    /// author. The revision keeps author index 0 when none was given, and
    /// the name the table lists for its index, or an empty name.
    UnattributedRevision,
    /// A revision group held no text, only a paragraph mark or a break
    /// (`{\revised \par}`).
    ///
    /// The read model holds revisions of text; the group's paragraph mark or
    /// break is read as ordinary content, without a revision.
    RevisionWithoutText,
    /// Several markers or incompatible metadata apply to the same text.
    CombinedRevision,
}

impl ReviewDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnattributedRevision => {
                "kept the revision with author index 0 or an empty author name"
            },
            Self::CombinedRevision => {
                "used the current text and retained the original revision controls"
            },
            Self::RevisionWithoutText => {
                "read the revision's paragraph mark or break as ordinary content"
            },
        }
    }
}

/// One class of defect repaired while a document was read.
///
/// This enumeration is closed by design: it is the exhaustive contract of what
/// a read may change about a document.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// A lexical or group-structure defect.
    Syntax(SyntaxDefect),
    /// A control-word parameter defect.
    Parameter(ParameterDefect),
    /// A lossily decoded Unicode escape.
    Unicode(UnicodeDefect),
    /// A font charset or code page replaced by the document code page.
    Font(FontDefect),
    /// A destination read past or reinterpreted.
    Destination(DestinationDefect),
    /// Tracked-change markup completed with a default.
    Review(ReviewDefect),
}

impl Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::Syntax(defect) => defect.repair(),
            Self::Parameter(defect) => defect.repair(),
            Self::Unicode(defect) => defect.repair(),
            Self::Font(defect) => defect.repair(),
            Self::Destination(defect) => defect.repair(),
            Self::Review(defect) => defect.repair(),
        }
    }
}

impl From<SyntaxDefect> for Defect {
    fn from(defect: SyntaxDefect) -> Self {
        Self::Syntax(defect)
    }
}

impl From<ParameterDefect> for Defect {
    fn from(defect: ParameterDefect) -> Self {
        Self::Parameter(defect)
    }
}

impl From<UnicodeDefect> for Defect {
    fn from(defect: UnicodeDefect) -> Self {
        Self::Unicode(defect)
    }
}

impl From<FontDefect> for Defect {
    fn from(defect: FontDefect) -> Self {
        Self::Font(defect)
    }
}

impl From<DestinationDefect> for Defect {
    fn from(defect: DestinationDefect) -> Self {
        Self::Destination(defect)
    }
}

impl From<ReviewDefect> for Defect {
    fn from(defect: ReviewDefect) -> Self {
        Self::Review(defect)
    }
}

/// One repaired defect, with enough context to locate it in the file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ToleratedDefect {
    /// Which defect class was repaired.
    pub defect: Defect,
    /// Byte offset of the offending syntax in the RTF source.
    ///
    /// For compressed RTF the offset is into the decompressed RTF stream.
    pub offset: u64,
}

/// Everything a read repaired, in the order the defects were found.
///
/// An empty report means the document conformed and no substitution was made.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ToleranceReport {
    defects: Vec<ToleratedDefect>,
    unrecorded: u32,
    oversized_info_text: bool,
}

impl ToleranceReport {
    /// Whether the document parsed without any repair.
    #[inline]
    #[must_use]
    pub fn is_clean(&self) -> bool {
        self.defects.is_empty() && self.unrecorded == 0
    }

    /// The individually recorded defects, in discovery order.
    #[inline]
    #[must_use]
    pub fn defects(&self) -> &[ToleratedDefect] {
        &self.defects
    }

    /// Iterate over the individually recorded defects, in discovery order.
    #[inline]
    pub fn iter(&self) -> std::slice::Iter<'_, ToleratedDefect> {
        self.defects.iter()
    }

    /// Whether the reader skipped any document properties because of a
    /// text limit, even if the individual defect list was already full.
    #[must_use]
    pub const fn skipped_info_text(&self) -> bool {
        self.oversized_info_text
    }

    /// Defects that were repaired but not stored, once the bound was reached.
    #[inline]
    #[must_use]
    pub fn unrecorded(&self) -> u32 {
        self.unrecorded
    }

    /// Total repairs performed, recorded or not.
    #[inline]
    #[must_use]
    pub fn total(&self) -> u64 {
        self.defects.len() as u64 + u64::from(self.unrecorded)
    }

    /// Record one repair, saturating at [`MAX_RECORDED_DEFECTS`] stored entries.
    pub(crate) fn record(&mut self, defect: impl Into<Defect>, offset: usize) {
        self.push(ToleratedDefect {
            defect: defect.into(),
            offset: offset as u64,
        });
    }

    fn push(&mut self, tolerated: ToleratedDefect) {
        self.oversized_info_text |= matches!(
            tolerated.defect,
            Defect::Destination(DestinationDefect::OversizedInfoText)
        );
        if self.defects.len() < MAX_RECORDED_DEFECTS {
            self.defects.push(tolerated);
        } else {
            self.unrecorded = self.unrecorded.saturating_add(1);
        }
    }

    /// Merge another phase's report into this one, keeping discovery order.
    ///
    /// The stored-entry bound applies to the merged report as a whole; entries
    /// that no longer fit join the unrecorded count.
    pub(crate) fn append(&mut self, other: Self) {
        self.oversized_info_text |= other.oversized_info_text;
        for tolerated in other.defects {
            self.push(tolerated);
        }
        self.unrecorded = self.unrecorded.saturating_add(other.unrecorded);
    }

    /// Translate offsets into the parser's one-scalar-per-byte transport view
    /// back into byte offsets of the original transport.
    ///
    /// Non-ASCII RTF bytes are tokenized through a Latin-1 view in which every
    /// byte at or above 0x80 occupies two UTF-8 bytes; the original byte
    /// offset is the number of scalars before the recorded position. The scan
    /// visits the view once regardless of how many defects were recorded.
    pub(crate) fn remap_latin1_offsets(&mut self, view: &str) {
        if self.defects.is_empty() {
            return;
        }
        let mut targets: Vec<u64> = self.defects.iter().map(|d| d.offset).collect();
        targets.sort_unstable();
        targets.dedup();
        let mut mapped = Vec::with_capacity(targets.len());
        let mut pending = targets.iter().copied().peekable();
        let mut scalars = 0u64;
        for (index, _) in view.char_indices() {
            while let Some(target) = pending
                .peek()
                .is_some_and(|&target| target <= index as u64)
                .then(|| pending.next())
                .flatten()
            {
                mapped.push((target, scalars));
            }
            if pending.peek().is_none() {
                break;
            }
            scalars += 1;
        }
        for target in pending {
            mapped.push((target, scalars));
        }
        for tolerated in &mut self.defects {
            if let Ok(found) = mapped.binary_search_by_key(&tolerated.offset, |(from, _)| *from)
                && let Some((_, to)) = mapped.get(found)
            {
                tolerated.offset = *to;
            }
        }
    }
}

impl<'a> IntoIterator for &'a ToleranceReport {
    type Item = &'a ToleratedDefect;
    type IntoIter = std::slice::Iter<'a, ToleratedDefect>;

    fn into_iter(self) -> Self::IntoIter {
        self.iter()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strict_is_the_default() {
        assert_eq!(Leniency::default(), Leniency::Strict);
        assert!(!Leniency::Strict.tolerates_unclosed_groups());
        assert!(Leniency::TolerateUnclosedGroups.tolerates_unclosed_groups());
        assert!(!Leniency::TolerateUnclosedGroups.tolerates_malformed_hex_escapes());
        assert!(!Leniency::Strict.tolerates_malformed_hex_escapes());
        assert!(Leniency::TolerateMalformedHexEscapes.tolerates_malformed_hex_escapes());
        assert!(!Leniency::TolerateMalformedHexEscapes.tolerates_unclosed_groups());
        assert!(Leniency::TolerateSyntaxDefects.tolerates_unclosed_groups());
        assert!(Leniency::TolerateSyntaxDefects.tolerates_malformed_hex_escapes());
    }

    #[test]
    fn a_fresh_report_is_clean() {
        let report = ToleranceReport::default();
        assert!(report.is_clean());
        assert_eq!(report.total(), 0);
        assert!(report.defects().is_empty());
        assert_eq!(report.iter().count(), 0);
    }

    #[test]
    fn recorded_defects_are_returned_in_discovery_order() {
        let mut report = ToleranceReport::default();
        report.record(SyntaxDefect::UnknownControlSymbol, 15);
        report.record(ParameterDefect::NonBinaryToggle, 3);
        report.record(UnicodeDefect::UnpairedSurrogate, 42);

        assert!(!report.is_clean());
        assert_eq!(report.total(), 3);
        assert_eq!(
            (&report)
                .into_iter()
                .map(|d| (d.defect, d.offset))
                .collect::<Vec<_>>(),
            vec![
                (Defect::Syntax(SyntaxDefect::UnknownControlSymbol), 15),
                (Defect::Parameter(ParameterDefect::NonBinaryToggle), 3),
                (Defect::Unicode(UnicodeDefect::UnpairedSurrogate), 42),
            ]
        );
    }

    /// A hostile document must not be able to grow the report without limit.
    #[test]
    fn defects_past_the_bound_are_counted_not_stored() {
        let mut report = ToleranceReport::default();
        for offset in 0..(MAX_RECORDED_DEFECTS + 5) {
            report.record(SyntaxDefect::UnknownControlSymbol, offset);
        }
        for _ in 0..3 {
            report.record(ParameterDefect::MissingParameter, 7);
        }

        assert_eq!(report.defects().len(), MAX_RECORDED_DEFECTS);
        assert_eq!(report.unrecorded(), 8);
        assert_eq!(report.total(), MAX_RECORDED_DEFECTS as u64 + 8);
    }

    #[test]
    fn appended_reports_merge_within_the_bound() {
        let mut base = ToleranceReport::default();
        base.record(SyntaxDefect::UnknownControlSymbol, 7);

        let mut parsed = ToleranceReport::default();
        for offset in 0..MAX_RECORDED_DEFECTS {
            parsed.record(ParameterDefect::UnexpectedParameter, offset);
        }
        assert_eq!(parsed.unrecorded(), 0);

        base.append(parsed);
        assert_eq!(base.defects().len(), MAX_RECORDED_DEFECTS);
        assert_eq!(base.unrecorded(), 1);
        assert_eq!(base.total(), MAX_RECORDED_DEFECTS as u64 + 1);
        assert_eq!(
            base.defects().first(),
            Some(&ToleratedDefect {
                defect: Defect::Syntax(SyntaxDefect::UnknownControlSymbol),
                offset: 7,
            })
        );

        let mut clean = ToleranceReport::default();
        clean.append(ToleranceReport::default());
        assert!(clean.is_clean());
    }

    #[test]
    fn latin1_view_offsets_map_back_to_transport_bytes() {
        // Transport bytes: `a`, 0xE9, `b`, 0xFF, `c`; each high byte occupies
        // two UTF-8 bytes in the view.
        let view = "a\u{e9}b\u{ff}c";
        let mut report = ToleranceReport::default();
        report.record(SyntaxDefect::UnknownControlSymbol, 6); // `c`
        report.record(SyntaxDefect::UnknownControlSymbol, 0); // `a`
        report.record(SyntaxDefect::UnknownControlSymbol, 3); // `b`
        report.record(SyntaxDefect::UnknownControlSymbol, 7); // end of input
        report.remap_latin1_offsets(view);
        assert_eq!(
            report.iter().map(|d| d.offset).collect::<Vec<_>>(),
            vec![4, 0, 2, 5]
        );
    }

    #[test]
    fn every_defect_class_describes_its_repair() {
        let defects = [
            Defect::from(SyntaxDefect::UnknownControlSymbol),
            Defect::from(SyntaxDefect::TrailingContentAfterRoot),
            Defect::from(SyntaxDefect::UnclosedGroup),
            Defect::from(SyntaxDefect::MalformedHexEscape),
            Defect::from(ParameterDefect::NonBinaryToggle),
            Defect::from(ParameterDefect::UnexpectedParameter),
            Defect::from(ParameterDefect::MissingParameter),
            Defect::from(ParameterDefect::UnsignedParameter),
            Defect::from(ParameterDefect::OverflowingParameter),
            Defect::from(ParameterDefect::OutOfRangeValue),
            Defect::from(UnicodeDefect::UnpairedSurrogate),
            Defect::from(FontDefect::UnsupportedCharset),
            Defect::from(FontDefect::UnsupportedCodePage),
            Defect::from(FontDefect::UnmappedCharset),
            Defect::from(FontDefect::InvalidPitch),
            Defect::from(FontDefect::UndecodableName),
            Defect::from(DestinationDefect::OversizedInfoText),
            Defect::from(DestinationDefect::UninterpretableDestination),
            Defect::from(DestinationDefect::RepeatedSectionNumberingLevel),
            Defect::from(DestinationDefect::MisplacedEntryControl),
            Defect::from(DestinationDefect::LegacyTextBoxNestedDestination),
            Defect::from(DestinationDefect::DrawingPropertiesBeforeGeometry),
            Defect::from(DestinationDefect::IgnoredControl),
            Defect::from(DestinationDefect::CoincidentListMarker),
            Defect::from(DestinationDefect::EmptyPictureCompatibility),
            Defect::from(DestinationDefect::MixedStoryBaseline),
            Defect::from(DestinationDefect::UnplacedMarkup),
            Defect::from(ReviewDefect::UnattributedRevision),
            Defect::from(ReviewDefect::RevisionWithoutText),
            Defect::from(ReviewDefect::CombinedRevision),
        ];
        for defect in defects {
            assert!(!defect.repair().is_empty());
        }
        assert_eq!(
            Defect::Syntax(SyntaxDefect::UnknownControlSymbol).repair(),
            SyntaxDefect::UnknownControlSymbol.repair()
        );
        assert_eq!(
            Defect::Parameter(ParameterDefect::MissingParameter).repair(),
            ParameterDefect::MissingParameter.repair()
        );
        assert_eq!(
            Defect::Unicode(UnicodeDefect::UnpairedSurrogate).repair(),
            UnicodeDefect::UnpairedSurrogate.repair()
        );
    }
}
