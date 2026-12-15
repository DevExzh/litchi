//! Repair reporting for non-structural defects in legacy presentations.
//!
//! Two kinds of repair can happen while a presentation is read, and both are
//! *recorded*, so a caller can enumerate exactly what changed through
//! [`ToleranceReport`]. Nothing is swallowed silently, and nothing outside
//! the closed enumerations changes: record framing, the UserEdit/persist
//! chain grammar, container structure, and encryption remain hard errors
//! under every variant.
//!
//! **`PowerPoint`-compatible repairs** are applied under every [`Leniency`]
//! variant, including the default [`Leniency::Strict`]. They cover bytes
//! MS-PPT leaves undefined or reserved but real producers emit anyway —
//! bytes `PowerPoint`, POI, and LibreOffice read past without complaint, so
//! rejecting them would cost the caller the entire presentation over
//! metadata that cannot change what a conforming file means. Each
//! substitutes the value documented on the corresponding [`Defect`] class
//! variant.
//!
//! **Opt-in repairs** trade strict conformance for reach and stay gated by
//! [`Leniency`] variants, selected through
//! [`crate::OpenOptions::leniency`]. The one opt-in class today is breaking
//! a cyclic `UserEdit` chain ([`UserEditChainDefect`]) under
//! [`Leniency::TolerateUserEditChainDefects`].
//!
//! This mirrors the contract `crates/litchi-doc/src/leniency.rs` and
//! `crates/litchi-xls/src/leniency.rs` provide for the other legacy readers
//! so all three behave the same way.
//!
//! # Recorded repairs
//!
//! The following classes record into this report, all
//! `PowerPoint`-compatible (default) repairs unless marked opt-in:
//!
//! - [`TextPropDefect::StyleTextPropCoverage`] — the read path
//!   parses `StyleTextPropAtom` with the clamping POI/LibreOffice posture
//!   (coverage clamped to the text length + 1, parsing stopped at the first
//!   unreadable run, trailing bytes dropped) and records each clamp. The
//!   exact-coverage parser
//!   ([`crate::text_prop::parse_style_text_prop_atom_strict`]) and the
//!   strict [`crate::StyleTextPropAtom`] codec stay in use by the writer and
//!   the text-edit/reparse-verification path, which must not rewrite bytes
//!   it cannot frame exactly.
//! - [`TextPropDefect::ReservedBulletFlagBits`],
//!   [`TextPropDefect::ReservedWrapFlagBits`] — reserved
//!   `BulletFlags`/`PFWrapFlags` bits are masked to the defined set instead
//!   of rejecting the paragraph; the defined bits are still applied.
//! - [`TextPropDefect::UnknownTextAlignment`],
//!   [`TextPropDefect::UnknownFontAlignment`],
//!   [`TextPropDefect::UnknownTextDirection`],
//!   [`TextPropDefect::UnknownTabType`],
//!   [`TextPropDefect::IndentLevelOutOfRange`],
//!   [`TextPropDefect::InvalidColorIndex`] — undefined text enumeration
//!   values leave the property unset (a tab stop keeps its position as a
//!   left tab), indent levels above 4 clamp to 4, and an undefined
//!   `ColorIndexStruct` index reads as an unset color, instead of rejecting
//!   the text box.
//! - [`ShapeDefect`] — shape conversion is isolated per shape:
//!   a shape whose content cannot be read is dropped and recorded
//!   ([`ShapeDefect::UnreadableShape`]) while its siblings are kept, a
//!   duplicated `TextRulerAtom` or round-trip shape atom keeps its first
//!   occurrence, and an undefined round-trip placeholder ID reads as absent.
//!   A shape whose host-record framing is broken still fails the slide.
//!   An outline text reference that selects no readable slide-list text
//!   body leaves its shape with empty text
//!   ([`ShapeDefect::UnresolvedOutlineTextRef`]).
//! - [`SlideListDefect`] — the slide directory degrades per
//!   entry instead of failing the open: a nonconforming `SlidePersistAtom`
//!   header is read by field offset (POI/LibreOffice), a truncated atom or a
//!   null `persistIdRef`/`slideId` drops that entry, a repeated `slideId` or
//!   `persistIdRef` keeps the first entry, and `cTexts` above 8 clamps to 8.
//!   These are open-time repairs.
//! - [`SlideListDefect::StaleSlidePersistRef`] — a slide whose
//!   persist ID the live persist directory does not map, or that maps
//!   outside the document stream or to a record other than a
//!   `SlideContainer`, is skipped as LibreOffice skips it; the presentation
//!   opens with the remaining slides. A `SlideContainer` whose own length
//!   overruns the stream stays fatal.
//! - [`PersistDefect::MissingCurrentUser`],
//!   [`PersistDefect::UnusableCurrentEditOffset`],
//!   [`PersistDefect::UnreadableCurrentUser`] — when the "Current User"
//!   stream is missing or unreadable, or its edit offset does not land on a
//!   well-formed `UserEditAtom`, the live `UserEditAtom` is recovered by
//!   scanning the
//!   document stream's top-level records for the last one, LibreOffice's
//!   algorithm. A recovered atom that names an encryption session is
//!   rejected rather than read as plaintext.
//! - [`PersistDefect::PersistDirectoryRecordType`],
//!   [`PersistDefect::ZeroCountPersistRun`],
//!   [`PersistDefect::DuplicatePersistId`] — persist-directory decoding on
//!   the read path ignores a directory pointer to another record type, skips
//!   zero-count entry headers, and keeps the first offset of a persist ID
//!   repeated within one directory, as LibreOffice does. The public
//!   [`crate::PersistPtrHolder::parse_with_report`] and
//!   [`crate::PersistMapping::build_from_records_with_report`] apply the
//!   same repairs per entry instead of dropping a whole holder. A truncated
//!   or misaligned directory stays an error.
//! - [`PersistDefect::CurrentUserNameLength`],
//!   [`PersistDefect::CurrentUserHeader`], [`PersistDefect::CurrentUserSize`]
//!   — a "Current User" `lenUserName` above 255, or one the stream
//!   truncates, reads as no username (POI's posture), and a nonzero
//!   recVer/recInstance or a `size` other than 20 is ignored, instead of
//!   failing the open. The record type and header token identify the
//!   stream and its encryption state, so they are still validated.
//! - [`SlideListDefect::SlideListVersion`],
//!   [`SlideListDefect::DuplicateSlideList`],
//!   [`SlideListDefect::UnreadableSlideListText`] — the presentation
//!   `SlideListWithTextContainer` is found by record type and instance
//!   whatever its version nibble, a duplicate one is ignored (first wins,
//!   POI), and a slide whose slide-list text interactions or outline
//!   references cannot be read keeps empty ones instead of failing the
//!   open.
//! - [`PersistDefect::UserEditAtomLength`] — the live
//!   `UserEditAtom` may carry any payload of at least 28 bytes, as the
//!   mid-chain walk already allowed; `encryptSessionPersistIdRef` is
//!   consulted only when 32 bytes are present.
//! - [`RecordFramingDefect::UnframedBytes`] — bytes of a record sequence
//!   of the document stream (the top level, or a container's children)
//!   that do not frame as a record are skipped, up to the next offset whose
//!   record header declares a length that fits the rest of the sequence and
//!   frames. Records that start inside the skipped bytes are absent from
//!   the record tree; see the variant for what that does and does not cost.
//! - [`RecordFramingDefect::TruncatedRecord`] — a record whose declared
//!   length overruns its sequence, within the record payload limit, is read
//!   cut short at the end of the sequence.
//! - [`PowerPoint95Defect::MalformedText`] — `PowerPoint` 95 text its
//!   code page cannot decode reads as U+FFFD.
//! - [`PowerPoint40Defect::MalformedText`] — `PowerPoint` 4.0 text its
//!   code page cannot decode reads as U+FFFD.
//! - [`PowerPoint40Defect::UnreadablePage`] — a `PowerPoint` 4.0 slide or
//!   notes page whose drawing or text object does not decode as the
//!   [`crate::powerpoint40`] layout describes it keeps no text; the
//!   presentation and its other pages are still read.
//! - Opt-in: [`UserEditChainDefect::Cycle`] — under
//!   [`Leniency::TolerateUserEditChainDefects`] a `UserEdit` chain that
//!   revisits an edit offset is cut at the repeat, keeping the newer
//!   mappings; under [`Leniency::Strict`] it stays an error.
//!
//! Record framing, the `UserEdit`/persist chain, container structure,
//! encryption, and the configured record/interaction resource limits are not
//! touched by any of these repairs and stay fatal.
//!
//! # Where the report lives
//!
//! Text-style repairs fire during *lazy* parsing, so the report is threaded
//! explicitly (`&mut ToleranceReport`, no interior mutability in the report
//! itself) through the text-box parse and attached to the lazily cached value
//! it describes:
//!
//! - [`crate::Slide::tolerance_report`] and
//!   [`crate::SpeakerNotes::tolerance_report`] return the repairs made while
//!   that slide's or notes page's shapes were materialized. The report is
//!   cached in the same `OnceCell` as the shapes, so it is complete no matter
//!   which accessor (`shapes`, `shapes_with_report`, `tolerance_report`)
//!   triggered the parse.
//! - `shapes_with_report` appends that cached report to a caller-owned one,
//!   on every call, so one report can be threaded across many slides.
//! - [`crate::Presentation::tolerance_report`] is the open-time aggregate:
//!   the repairs made while the `UserEdit`/persist chain was located and
//!   read ([`PersistDefect`]) and while the slide directory was built
//!   ([`SlideListDefect`]), preceded by the compound-file repairs the
//!   container reader applied while the OLE file was opened
//!   ([`Defect::Container`]) and followed by the property-set repairs made
//!   while the standard metadata streams were read
//!   ([`Defect::PropertySet`]). The open path threads one `&mut ToleranceReport`
//!   through each open-time parse that repairs anything.
//! - [`crate::Presentation::collect_tolerance_report`] returns the open-time
//!   aggregate plus the repairs of every slide's and notes page's shapes —
//!   the one-call answer to "what did the reader change about this file?".
//! - Lower-level readers ([`crate::EscherTextboxWrapper::new_with_report`],
//!   [`crate::TextRunExtractor::extract_from_records_with_report`], and the
//!   `Presentation::*_with_report` stream walks) record into a caller-owned
//!   report; their report-less conveniences apply the same repairs without
//!   enumerating them.
//!
//! Every recorded defect carries a [`DefectLocation`]: the persist ID of the
//! slide or notes page and the `OfficeArt` shape ID of the text box, filled
//! in by the layer that knows each one, plus the per-class `context` value.

/// The standard OLE property-set streams carrying the presentation metadata.
pub(crate) const PROPERTY_SET_STREAMS: [&str; 2] = [
    "\u{0005}SummaryInformation",
    "\u{0005}DocumentSummaryInformation",
];

/// Upper bound on individually recorded defects.
///
/// A hostile or merely enormous style atom must not be able to make the
/// report grow without limit. Defects beyond this bound are counted, not
/// stored; see [`ToleranceReport::unrecorded`].
const MAX_RECORDED_DEFECTS: usize = 1024;

/// How the reader treats non-structural presentation defects.
///
/// Structural defects — malformed record framing or container structure, a
/// broken `UserEdit`/persist-chain grammar, or unsupported/absent decryption
/// material — are hard errors under every variant. The
/// `PowerPoint`-compatible repairs listed by [`Defect`] are applied
/// and recorded under every variant, including [`Leniency::Strict`].
///
/// The enumeration is non-exhaustive because opt-in variants arrive with the
/// repairs that need them; new variants are never a breaking
/// change for callers.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum Leniency {
    /// Reject every defect whose repair requires opting in.
    ///
    /// This is the default: the `PowerPoint`-compatible [`Defect`]
    /// repairs are still applied and recorded in the [`ToleranceReport`].
    #[default]
    Strict,
    /// Also repair and record the `UserEdit`-chain defects listed by
    /// [`UserEditChainDefect`].
    TolerateUserEditChainDefects,
}

impl Leniency {
    /// Whether [`UserEditChainDefect`] classes are repaired rather than
    /// rejected.
    #[inline]
    #[must_use]
    pub const fn tolerates_user_edit_chain_defects(self) -> bool {
        matches!(self, Self::TolerateUserEditChainDefects)
    }
}

/// The class of `UserEdit`-chain defect an opted-in read may repair.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what [`Leniency::TolerateUserEditChainDefects`] may change about a
/// presentation. Under [`Leniency::Strict`] each class stays a hard error,
/// because the repair involves a judgment call: which part of a corrupt
/// chain is trustworthy.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum UserEditChainDefect {
    /// The `UserEdit` chain revisits an edit offset (MS-PPT 2.3.3 requires
    /// `offsetLastEdit` to strictly decrease). The walk stops at the
    /// repeated offset and keeps the persist mappings collected so far —
    /// merged newest first, so the live objects are already covered —
    /// as LibreOffice terminates its walk (`svdfppt.cxx`) and POI repairs
    /// the chain (`HSLFSlideShowImpl.java`). The context is the repeated
    /// edit offset. The 4096-edit chain bound stays an error.
    Cycle,
}

impl UserEditChainDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::Cycle => {
                "stopped the UserEdit chain walk at a repeated edit offset and kept the newer persist mappings"
            },
        }
    }
}

/// The class of text-property defect the reader repairs the way `PowerPoint`
/// repairs it.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// the text-property repairs a read applies under every [`Leniency`]
/// variant, including [`Leniency::Strict`]. Each one matches what
/// `PowerPoint`, POI, and LibreOffice do with bytes MS-PPT leaves undefined
/// or reserved, so applying it never changes what a conforming presentation
/// means.
///
/// Each variant is recorded by the text-box read path.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum TextPropDefect {
    /// A `StyleTextPropAtom` run's `charactersCovered` did not tile exactly
    /// the text length plus one, a run was truncated, or the atom had
    /// trailing bytes.
    ///
    /// MS-PPT 2.9.40–2.9.41 require coverage equal to the character count
    /// plus one, but nothing prescribes rejecting the document when a
    /// producer miscounts, and miscounted coverage is one of the most common
    /// .ppt deviations. POI only logs and truncates
    /// (`StyleTextPropAtom.java`), and LibreOffice clamps (`svdfppt.cxx`),
    /// so the reader parses with the clamping
    /// [`crate::text_prop::parse_style_text_prop_atom`] posture on the read
    /// path: coverage is clamped to what remains, parsing stops at the first
    /// unreadable run, and trailing bytes are dropped. The strict parser
    /// ([`crate::text_prop::parse_style_text_prop_atom_strict`]) is retained
    /// for the writer and reparse-verification path.
    StyleTextPropCoverage,
    /// A `TextPFRun`'s two-byte `bulletFlags` carried bits outside the set
    /// MS-PPT 2.9.22 defines.
    ///
    /// MS-PPT 2.9.22 defines bits 0x0001–0x0008 and states the remaining
    /// twelve bits "MUST be zero and MUST be ignored". `PowerPoint`, POI,
    /// and LibreOffice read only the defined bits while third-party
    /// producers routinely leak garbage into the high ones, so the reader
    /// masks `bulletFlags` down to 0x000F and still applies every defined
    /// bit that survives.
    ReservedBulletFlagBits,
    /// A `TextPFRun`'s two-byte `wrapFlags` carried bits outside the set
    /// MS-PPT 2.9.25 defines.
    ///
    /// MS-PPT 2.9.25 defines bits 0x0001–0x0004 and states the remaining
    /// thirteen bits "MUST be zero and MUST be ignored". As with
    /// [`TextPropDefect::ReservedBulletFlagBits`], the reader masks
    /// `wrapFlags` down to 0x0007 and still applies every defined bit that
    /// survives.
    ReservedWrapFlagBits,
    /// A `TextPFRun`'s `textAlignment` was outside `TextAlignmentEnum`
    /// (MS-PPT 2.13, values 0–6); the alignment is left unset, so the
    /// inherited/default alignment applies.
    ///
    /// Newer and non-Microsoft producers emit values PowerPoint does not
    /// define; PowerPoint opens such text with default formatting,
    /// LibreOffice branches only on values it knows (`svdfppt.cxx`), and POI
    /// leaves unknown values uninterpreted. The context is the raw value.
    UnknownTextAlignment,
    /// A `TextPFRun`'s `fontAlign` was outside `TextFontAlignmentEnum`
    /// (MS-PPT 2.13, values 0–3); the property is left unset. The context is the raw value.
    UnknownFontAlignment,
    /// A `TextPFRun`'s `textDirection` was outside `TextDirectionEnum`
    /// (MS-PPT 2.13, values 0–1); the property is left unset. The context is the raw value.
    UnknownTextDirection,
    /// A `TabStop`'s `type` was outside `TextTabTypeEnum` (MS-PPT 2.13,
    /// values 0–3); the tab stop keeps its position with left alignment, the
    /// default tab type. The context is the raw value.
    UnknownTabType,
    /// A `TextPFRun`'s `indentLevel` exceeded the 0–4 range MS-PPT 2.2.13
    /// allows; it is clamped to 4. The context is the raw
    /// level.
    IndentLevelOutOfRange,
    /// A text or bullet `ColorIndexStruct` carried an index other than the
    /// scheme slots 0x00–0x07, RGB (0xFE), or undefined (0xFF) that MS-PPT
    /// defines; the color is treated as unset and the raw value is
    /// kept for round-trip. The context is the raw 32-bit
    /// `ColorIndexStruct`.
    InvalidColorIndex,
}

impl TextPropDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::StyleTextPropCoverage => {
                "clamped StyleTextPropAtom run coverage to the text length + 1, stopped at the first unreadable run, and dropped trailing bytes; surviving runs were still applied"
            },
            Self::ReservedBulletFlagBits => {
                "masked bulletFlags to the bits MS-PPT 2.9.22 defines (0x000F); defined bits were still applied"
            },
            Self::ReservedWrapFlagBits => {
                "masked wrapFlags to the bits MS-PPT 2.9.25 defines (0x0007); defined bits were still applied"
            },
            Self::UnknownTextAlignment => {
                "left an undefined TextAlignmentEnum value unset so the default alignment applies"
            },
            Self::UnknownFontAlignment => "left an undefined TextFontAlignmentEnum value unset",
            Self::UnknownTextDirection => "left an undefined TextDirectionEnum value unset",
            Self::UnknownTabType => {
                "kept a tab stop with an undefined TextTabTypeEnum value as a left tab"
            },
            Self::IndentLevelOutOfRange => "clamped a paragraph indent level above 4 to 4",
            Self::InvalidColorIndex => {
                "treated a ColorIndexStruct with an undefined index as an unset color; the raw value was kept"
            },
        }
    }
}

/// The class of `OfficeArt` shape defect the reader repairs the way
/// `PowerPoint` and LibreOffice repair it.
///
/// This enumeration is closed by design. Every repair is applied under every
/// [`Leniency`] variant, including [`Leniency::Strict`], on the slide and
/// notes shape read paths. Each recorded entry is located by the persist ID
/// of the slide or notes page and the shape ID (`spid`) of the shape.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum ShapeDefect {
    /// The first entry of a repeated OfficeArt property identifier supplies
    /// the value ([MS-ODRAW] 2.2.9). The context is the repeated identifier.
    DuplicateProperty,
    /// One shape could not be converted and was dropped; its siblings, and
    /// the rest of the slide, are still read.
    ///
    /// `PowerPoint` and LibreOffice render the remaining shapes of a slide
    /// when one is unreadable, so a content-level failure while one shape is
    /// converted — malformed text styling, a malformed placeholder or
    /// round-trip atom, an unreadable property — drops that shape only. The
    /// shape's own record framing (its `ClientTextbox`/`ClientData` host
    /// records and their child-record headers), resource limits, and the
    /// shape-tree nesting bound stay fatal for the whole slide. Repairs
    /// recorded while the dropped shape was being converted are discarded
    /// with it. The context is the zero-based index of the shape among its
    /// siblings (top-level shapes of the drawing, or children of a group).
    UnreadableShape,
    /// A `ClientTextbox` carried more than one `TextRulerAtom`; the first is
    /// kept and every later one ignored.
    ///
    /// MS-PPT 2.9.43 defines a single optional ruler, and POI's
    /// `EscherTextboxWrapper` tolerates several. The context is the
    /// one-based ordinal of the ignored ruler (1 for the second ruler).
    DuplicateTextRuler,
    /// A shape's `ClientData` carried a `PowerPoint` 2007 round-trip atom
    /// (`RoundTripHFPlaceholder12Atom`, `RoundTripNewPlaceholderId12Atom`,
    /// `RoundTripShapeId12Atom`, or
    /// `RoundTripShapeCheckSumForCustomLayouts12Atom`) more than once; the
    /// first occurrence is kept.
    ///
    /// Duplicated round-trip atoms are exactly what round-tripping producers
    /// emit, and none of the reference readers reject them. The context is
    /// the record type of the ignored duplicate.
    DuplicateRoundTripAtom,
    /// A round-trip placeholder atom named a placeholder ID outside the set
    /// MS-PPT defines (7–10 for `RoundTripHFPlaceholder12Atom`, 25–26 for
    /// `RoundTripNewPlaceholderId12Atom`); the identity is treated as absent.
    ///
    /// POI never validates these IDs. The context is
    /// `(record type << 16) | placeholder ID`.
    UnknownRoundTripPlaceholderId,
    /// A shape's `ClientTextbox` held an `OutlineTextRefAtom` (MS-PPT
    /// 2.9.78) that selects no readable body of its slide's slide-list text:
    /// the index is negative or past the slide's last body, the slide's
    /// slide-list text could not be read, the atom is not four bytes, or the
    /// selected body's records cannot be traversed. The shape is kept with
    /// empty text, as POI (`HSLFTextParagraph`) and LibreOffice leave it. Notes
    /// and master shapes have no slide-list text, so any reference on them is
    /// recorded too. The context is the atom's index field reinterpreted as
    /// unsigned, or `u32::MAX` for a malformed atom.
    UnresolvedOutlineTextRef,
    /// A shape's text margin (`dxTextLeft`, `dyTextTop`, `dxTextRight` or
    /// `dyTextBottom`) was outside the range MS-ODRAW 2.3.21.2 to 2.3.21.5
    /// allow, 0 to 0x0132F540 EMUs; the margin is treated as absent, so the
    /// MS-ODRAW default applies.
    ///
    /// Producers write small negative margins, which LibreOffice still
    /// renders as written. The context is the property identifier.
    OutOfRangeTextMargin,
    /// A group member's shape atom left its `fChild` flag unset
    /// ([MS-ODRAW] 2.2.40 `OfficeArtFSP`), as `PowerPoint` writes for a group
    /// nested in a group. The container nesting decides membership, as
    /// LibreOffice and POI decide it, so the shape is read as the member it
    /// is. The context is the shape's raw flags.
    MemberWithoutChildFlag,
}

impl ShapeDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::DuplicateProperty => "kept the first value of a repeated OfficeArt property",
            Self::UnreadableShape => {
                "dropped one unreadable shape and kept every other shape on the slide"
            },
            Self::DuplicateTextRuler => {
                "kept the first TextRulerAtom of the text box and ignored the duplicate"
            },
            Self::DuplicateRoundTripAtom => {
                "kept the first round-trip shape atom and ignored the duplicate"
            },
            Self::UnknownRoundTripPlaceholderId => {
                "treated a round-trip placeholder atom with an undefined placeholder ID as absent"
            },
            Self::UnresolvedOutlineTextRef => {
                "kept a shape whose outline text reference selects no readable slide-list text with empty text"
            },
            Self::OutOfRangeTextMargin => {
                "treated a text margin outside the MS-ODRAW range as absent so its default applies"
            },
            Self::MemberWithoutChildFlag => {
                "read a group member whose shape atom does not set the child flag as a member"
            },
        }
    }
}

/// The class of presentation slide-list defect the reader repairs the way
/// LibreOffice and POI repair it.
///
/// These repairs happen while the presentation is opened, so they are
/// recorded in [`crate::Presentation::tolerance_report`]. Each entry's
/// [`DefectLocation::persist_id`] is the offending `SlidePersistAtom`'s
/// `persistIdRef` (when it could be read); the context is documented per
/// variant. Every repair is applied under every [`Leniency`] variant.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SlideListDefect {
    /// A slide names no entry in the notes list ([MS-PPT] 2.5.2).
    /// Its notes are absent. The context is the missing notes identifier.
    MissingNotesId,
    /// A presentation `SlidePersistAtom`'s record header deviated from
    /// recVer 0 / recInstance 0 / recLen 0x14, but the atom still holds the
    /// four fields the reader uses; they are read by offset, as POI
    /// (`SlidePersistAtom.java`) and LibreOffice (`svdfppt.cxx`) read them.
    /// The context is the atom's payload length.
    SlidePersistAtomHeader,
    /// A presentation `SlidePersistAtom` was too short to hold
    /// `persistIdRef`, `cTexts`, and `slideId`; the entry and its text
    /// records are dropped. The context is the atom's payload
    /// length.
    TruncatedSlidePersistAtom,
    /// A presentation `SlidePersistAtom` had a null `persistIdRef` or
    /// `slideId`; the entry and its text records are dropped, as LibreOffice
    /// skips entries whose persist reference is unusable. The
    /// context is the `slideId`.
    NullSlideReference,
    /// A presentation `SlidePersistAtom`'s `cTexts` exceeded 8; it is clamped
    /// to 8 and the slide kept. POI and LibreOffice never
    /// consult the count. The context is the raw `cTexts`.
    TextPlaceholderCount,
    /// A presentation `SlidePersistAtom` repeated an earlier entry's
    /// `slideId`; the first entry wins and the duplicate is dropped with its
    /// text records. The context is the `slideId`.
    DuplicateSlideId,
    /// A presentation `SlidePersistAtom` repeated an earlier entry's
    /// `persistIdRef`; the first entry wins and the duplicate is dropped
    /// with its text records. The context is the `slideId`.
    DuplicateSlidePersistRef,
    /// A presentation `SlidePersistAtom` referenced a persist ID that the
    /// live persist directory does not map, or that maps outside the
    /// document stream or to a record other than a `SlideContainer`; the
    /// slide is skipped, as LibreOffice skips it (`svdfppt.cxx`). Incrementally
    /// saved files carry such stale references. The
    /// context is the `slideId`.
    StaleSlidePersistRef,
    /// The presentation `SlideListWithTextContainer` (instance 0) carried a
    /// record-version nibble other than 0xF; it is still read as the
    /// container its record type names, as POI and LibreOffice dispatch on
    /// the record type alone. The context is the version
    /// nibble.
    SlideListVersion,
    /// The `DocumentContainer` held more than one presentation
    /// `SlideListWithTextContainer` (instance 0); the first is read and each
    /// later one ignored, as POI's `Document.getSlideSlideListWithText`
    /// returns the first. Incrementally saved files can
    /// accrete duplicates. The context is the dropped list's one-based
    /// ordinal among the instance-0 lists (2 for the first duplicate).
    DuplicateSlideList,
    /// The slide-list text of one slide (its text interactions, outline
    /// text references, or text bodies) could not be read; that slide keeps
    /// empty outline interactions and references, or empty text bodies when
    /// only the bodies failed, and every other slide is unaffected, as
    /// LibreOffice ignores slide-list text it cannot map.
    /// A shape that references a body of such a slide keeps empty text
    /// ([`ShapeDefect::UnresolvedOutlineTextRef`]). Resource limits stay
    /// fatal. The context is the `slideId`.
    UnreadableSlideListText,
}

impl SlideListDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::MissingNotesId => {
                "left notes absent for a slide whose notes identifier is missing"
            },
            Self::SlidePersistAtomHeader => {
                "read a SlidePersistAtom with a nonconforming record header by field offset"
            },
            Self::TruncatedSlidePersistAtom => {
                "dropped a truncated SlidePersistAtom and its slide-list text"
            },
            Self::NullSlideReference => {
                "dropped a slide-list entry with a null persistIdRef or slideId"
            },
            Self::TextPlaceholderCount => "clamped a SlidePersistAtom cTexts above 8 to 8",
            Self::DuplicateSlideId => {
                "kept the first slide-list entry for a repeated slideId and dropped the duplicate"
            },
            Self::DuplicateSlidePersistRef => {
                "kept the first slide-list entry for a repeated persistIdRef and dropped the duplicate"
            },
            Self::StaleSlidePersistRef => {
                "skipped a slide whose persist reference does not resolve to a SlideContainer"
            },
            Self::SlideListVersion => {
                "read a presentation SlideListWithTextContainer with a nonconforming record version"
            },
            Self::DuplicateSlideList => {
                "kept the first presentation SlideListWithTextContainer and ignored the duplicate"
            },
            Self::UnreadableSlideListText => {
                "left a slide's unreadable slide-list text interactions, outline references, or text bodies empty"
            },
        }
    }
}

/// The class of `UserEdit`/persist-chain defect the reader repairs the way
/// LibreOffice or POI repairs it.
///
/// These repairs happen while the presentation is opened, so they are
/// recorded in [`crate::Presentation::tolerance_report`]; the context is
/// documented per variant. Every repair is applied under every [`Leniency`]
/// variant. The chain grammar itself — each `UserEditAtom` and persist
/// directory the chain reaches — stays strict, and an encrypted
/// presentation is never opened through a recovered chain.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PersistDefect {
    /// The package has no "Current User" stream; the live `UserEditAtom`
    /// was recovered by scanning the document stream's top-level records
    /// for the last `UserEditAtom`, as LibreOffice does (`pptin.cxx` treats
    /// the stream as optional; `svdfppt.cxx` scans). The
    /// context is the recovered atom's stream offset.
    MissingCurrentUser,
    /// The "Current User" stream's `offsetToCurrentEdit` was zero, pointed
    /// outside the document stream, or did not land on a well-formed
    /// `UserEditAtom`; the live `UserEditAtom` was recovered by the same
    /// scan as [`Self::MissingCurrentUser`]. The context is
    /// the recovered atom's stream offset.
    UnusableCurrentEditOffset,
    /// The "Current User" stream's `lenUserName` exceeded the 255 MS-PPT
    /// 2.3.2 allows, or the stream truncated the username and release
    /// fields; the username is treated as absent, as POI treats it
    /// (`CurrentUserAtom.java`), and LibreOffice never reads it. The context is
    /// the raw `lenUserName`.
    CurrentUserNameLength,
    /// The live `UserEditAtom`'s payload was longer than 28 bytes but not
    /// the 28 or 32 MS-PPT 2.3.3 allows; every field the reader uses lies in
    /// the first 28 bytes, so the atom is read as is. POI
    /// pads short reads without checking the declared length
    /// (`UserEditAtom.java`) and LibreOffice reads the fixed fields without
    /// inspecting it. Shorter atoms stay an error. The context is the
    /// payload length.
    UserEditAtomLength,
    /// A `UserEditAtom`'s `offsetPersistDirectory` pointed at a record other
    /// than a `PersistDirectoryAtom`; that edit contributes no persist
    /// entries and the chain walk continues, as LibreOffice only processes
    /// the directory when the target record is one (`svdfppt.cxx`). The context
    /// is the record type found there.
    PersistDirectoryRecordType,
    /// A `PersistDirectoryEntry` header declared zero offsets; it is skipped
    /// (LibreOffice's read loop simply does not run for it, and POI advances
    /// past it). The context is the entry's base persist ID.
    ZeroCountPersistRun,
    /// A persist ID appeared more than once within one persist directory;
    /// the first offset wins, matching LibreOffice (`svdfppt.cxx`) and the
    /// newest-first merge of the chain. The context is the
    /// persist ID.
    DuplicatePersistId,
    /// The "Current User" atom's packed recVer/recInstance word was not
    /// zero; the atom is read by field offset, as POI's
    /// `CurrentUserAtom.java` reads it without validating the header.
    /// The record type is still checked. The context is the
    /// raw packed word.
    CurrentUserHeader,
    /// The "Current User" atom's `size` field was not 20; the atom is read
    /// by field offset, as POI reads it without consulting the field.
    /// The context is the raw `size`.
    CurrentUserSize,
    /// The "Current User" stream was shorter than the 28-byte
    /// `CurrentUserAtom` (MS-PPT 2.3.2), was not a `CurrentUserAtom`, or
    /// carried an unknown header token; the live `UserEditAtom` was
    /// recovered by the same scan as [`Self::MissingCurrentUser`], as
    /// LibreOffice recovers it (`svdfppt.cxx`). A recovered atom that names
    /// an encryption session is still refused. The context is the recovered
    /// atom's stream offset.
    UnreadableCurrentUser,
}

impl PersistDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::MissingCurrentUser => {
                "recovered the live UserEditAtom by scanning the document stream because the Current User stream is missing"
            },
            Self::UnusableCurrentEditOffset => {
                "recovered the live UserEditAtom by scanning the document stream because the current edit offset is unusable"
            },
            Self::UnreadableCurrentUser => {
                "recovered the live UserEditAtom by scanning the document stream because the Current User stream is unreadable"
            },
            Self::CurrentUserNameLength => {
                "treated a Current User username with an invalid or truncated length as absent"
            },
            Self::UserEditAtomLength => {
                "read a UserEditAtom whose payload exceeds 28 bytes but is not 28 or 32"
            },
            Self::PersistDirectoryRecordType => {
                "ignored a persist-directory pointer to a record that is not a PersistDirectoryAtom"
            },
            Self::ZeroCountPersistRun => "skipped a persist-directory entry with a zero count",
            Self::DuplicatePersistId => {
                "kept the first offset of a persist ID repeated within one persist directory"
            },
            Self::CurrentUserHeader => {
                "read a Current User atom with a nonzero record version or instance by field offset"
            },
            Self::CurrentUserSize => {
                "read a Current User atom whose size field is not 20 by field offset"
            },
        }
    }
}

/// A defect in the framing of one of the document stream's record
/// sequences: the top level, or the children of a container
/// ([MS-PPT] 2.3.1 `RecordHeader`).
///
/// The open reads every top-level record and every container's children,
/// skips forward from the first offset that does not frame as a record to
/// the next offset whose header declares a payload length that fits the
/// rest of the sequence and whose record frames, and records one entry for
/// the skip. Applied under every [`Leniency`] variant; the context is the
/// stream offset where the skip, or the cut-short record, starts. A later
/// read of a record the open already parsed skips the same bytes and does
/// not record them again.
///
/// What is recovered: the records after the skip, and everything the
/// persist directory locates outside the skipped bytes (slides, notes and,
/// when it lies after the skip, the live `DocumentContainer` with its
/// masters, embedded objects and routing slip). What is not: a record that
/// starts inside the skipped bytes is absent from the record tree, so a
/// reader that needs it reports it as missing.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum RecordFramingDefect {
    /// Bytes that do not frame as a record were skipped, including a tail
    /// of fewer than eight bytes after the last record of a sequence.
    UnframedBytes {
        /// The record type of the header at the first skipped offset; 0 for
        /// a tail too short to hold a header.
        record_type: u16,
        /// The payload length that header declares, which may overrun the
        /// sequence; 0 for a tail too short to hold a header.
        declared_length: u32,
        /// The bytes skipped, from the first skipped offset to the next
        /// record that frames, or to the end of the sequence.
        skipped_bytes: u32,
    },
    /// A record whose declared payload length overruns its sequence (the
    /// stream, or its container), but stays within the record payload limit,
    /// was read cut short at the end of the sequence, as the last record of
    /// a truncated stream is. Its payload and children are what the sequence
    /// holds.
    TruncatedRecord {
        /// The record type.
        record_type: u16,
        /// The payload length the header declares.
        declared_length: u32,
        /// The payload bytes the sequence holds and the reader read.
        read_bytes: u32,
    },
}

impl RecordFramingDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnframedBytes { .. } => {
                "skipped document-stream bytes that do not frame as a record"
            },
            Self::TruncatedRecord { .. } => {
                "read a record whose declared length overruns its record sequence cut short"
            },
        }
    }
}

/// A defect of the external-object list (`ExObjListContainer`, [MS-PPT]
/// 2.10.1) the reader repairs the way LibreOffice repairs it: one object's
/// unreadable part is passed over and the rest of the list still reads.
///
/// These repairs are found when the list is read, so they are listed by
/// [`crate::Presentation::collect_tolerance_report`]. The context is
/// documented per variant. Every repair is applied under every
/// [`Leniency`] variant. Edits of the list still refuse these records,
/// since a rewrite cannot carry what the reader did not read.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum ExternalObjectDefect {
    /// An `ExVideoContainer`, `ExMIDIAudioContainer` or
    /// `ExWAVAudioLinkContainer` held a record other than its media atom
    /// and its optional path atom, such as the Macintosh file alias older
    /// Macintosh `PowerPoint` versions write beside, or instead of, the
    /// path. The record is passed over, as LibreOffice passes it over when
    /// it looks for the path. The context is `(object ID << 16) | record
    /// type`, the object ID cut to 16 bits.
    UnknownMediaChild,
    /// An embedded or linked OLE object names a persist ID the persist
    /// directory does not hold. The object's definition still reads; its
    /// storage reads as absent. The context is the object ID; the location's
    /// [`DefectLocation::persist_id`] is the missing persist ID.
    MissingObjectStorage,
    /// A `PowerPoint` 9 hyperlink extension (`ExHyperlink9Container`)
    /// names a hyperlink the external-object list does not define; the
    /// extension is passed over. The context is the hyperlink ID it names.
    UnknownHyperlinkExtension,
}

impl ExternalObjectDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnknownMediaChild => {
                "passed over a record of an external media object that is neither its media nor its path atom"
            },
            Self::MissingObjectStorage => {
                "kept an OLE object whose persist ID has no storage, its storage read as absent"
            },
            Self::UnknownHyperlinkExtension => {
                "passed over a PowerPoint 9 hyperlink extension that names an undefined hyperlink"
            },
        }
    }
}

/// What a reader does with a record it can pass over.
pub(crate) enum Skips<'r> {
    /// Refuse the record: the caller rewrites what it reads and cannot
    /// carry a record it did not read.
    Refuse,
    /// Pass over the record and record the repair.
    Record(&'r mut ToleranceReport),
}

impl Skips<'_> {
    /// Pass over one record with `defect`, or refuse it with `refusal`.
    pub(crate) fn skip(
        &mut self,
        defect: impl Into<Defect>,
        context: u32,
        location: DefectLocation,
        refusal: impl FnOnce() -> crate::package::Error,
    ) -> crate::package::Result<()> {
        match self {
            Self::Refuse => Err(refusal()),
            Self::Record(report) => {
                report.record_at(defect, context, location);
                Ok(())
            },
        }
    }
}

/// A defect of a `PowerPoint` 95 presentation, read by
/// [`crate::powerpoint95::Presentation`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PowerPoint95Defect {
    /// A shape's text held a byte sequence its code page cannot decode;
    /// the sequence reads as U+FFFD (REPLACEMENT CHARACTER), as Windows
    /// decodes it. The context is the code page.
    MalformedText,
}

impl PowerPoint95Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::MalformedText => {
                "read a PowerPoint 95 text byte sequence its code page cannot decode as U+FFFD"
            },
        }
    }
}

/// A defect of a `PowerPoint` 4.0 presentation, read by
/// [`crate::powerpoint40`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PowerPoint40Defect {
    /// A shape's text held a byte sequence its code page cannot decode;
    /// the sequence reads as U+FFFD (REPLACEMENT CHARACTER), as Windows
    /// decodes it. The context is the code page.
    MalformedText,
    /// Historical repair retained for reports from older readers. The reader
    /// now rejects malformed page data as a corruption error.
    /// A slide's or notes page's drawing or text object did not decode as
    /// the documented layout: the drawing object was too short, or a text
    /// block, its run tables or its placeholder offsets did not frame inside
    /// the object. The page keeps no text and its other content is still
    /// counted; nothing is invented in its place. The context is the
    /// object's identifier in the object table.
    UnreadablePage,
}

impl PowerPoint40Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::MalformedText => {
                "read a PowerPoint 4.0 text byte sequence its code page cannot decode as U+FFFD"
            },
            Self::UnreadablePage => {
                "left out the text of a PowerPoint 4.0 page whose drawing or text object did not decode"
            },
        }
    }
}

/// A class of repair recorded while reading or editing a presentation.
///
/// Each variant documents the substitution and its context. Text-edit
/// findings describe a change made by the requested replacement. They are
/// available in the published presentation's tolerance report. Repairs
/// to [`Defect::UserEditChain`] require the corresponding [`Leniency`] opt-in.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// A shape text replacement adjusted an annotation to the remaining UTF-16
    /// range or surviving field marker (MS-PPT 2.9.47–2.9.54, 2.9.59 and
    /// 2.9.79). The context is its
    /// record type and the location identifies its slide and shape.
    EditedTextRange,
    /// A text action and its matching range were removed when neither endpoint
    /// enclosed any surviving character (MS-PPT 2.9.56–2.9.59). The location
    /// identifies the shape, and the context is the range atom type.
    RemovedEmptyTextInteraction,
    /// A click or hover action and its range were removed because both endpoints
    /// lay strictly inside the replaced text (MS-PPT 2.9.56–2.9.59).
    RemovedReplacedTextInteraction,
    /// A changed dual-format file published the PowerPoint 97 presentation
    /// as a standalone file and discarded its PowerPoint 95 representation.
    RemovedPowerPoint95Copy,
    /// A text-property defect repaired the way `PowerPoint` repairs it.
    TextProp(TextPropDefect),
    /// An `OfficeArt` shape defect repaired the way `PowerPoint` repairs it.
    Shape(ShapeDefect),
    /// A slide-list defect repaired at open time the way LibreOffice
    /// repairs it.
    SlideList(SlideListDefect),
    /// A `UserEdit`/persist-chain defect repaired at open time the way
    /// LibreOffice repairs it.
    Persist(PersistDefect),
    /// A `UserEdit`-chain defect repaired only under
    /// [`Leniency::TolerateUserEditChainDefects`].
    UserEditChain(UserEditChainDefect),
    /// A top-level record-framing defect of the document stream, repaired at
    /// open time.
    RecordFraming(RecordFramingDefect),
    /// A defect of a `PowerPoint` 95 presentation, repaired at open time.
    PowerPoint95(PowerPoint95Defect),
    /// A defect of a `PowerPoint` 4.0 presentation, repaired at open time.
    PowerPoint40(PowerPoint40Defect),
    /// An external-object list defect, repaired when the list is read.
    ExternalObject(ExternalObjectDefect),
    /// A compound-file (CFB) repair the container reader applied while the
    /// presentation's OLE file was opened; see [`litchi_cfb::Defect`] for the
    /// closed set of container repairs and their substitutions. Applied under
    /// every [`Leniency`] variant.
    Container(litchi_cfb::Defect),
    /// A property-set repair the metadata reader applied while the
    /// presentation's `\u{5}SummaryInformation` or
    /// `\u{5}DocumentSummaryInformation` stream was read at open; see
    /// [`litchi_ole_common::leniency::Defect`] for the closed set of
    /// property-set repairs and their substitutions. Applied under every
    /// [`Leniency`] variant.
    PropertySet(litchi_ole_common::leniency::Defect),
}

impl Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::RemovedEmptyTextInteraction => {
                "removed a text interaction whose range became empty"
            },
            Self::RemovedReplacedTextInteraction => {
                "removed a text interaction whose linked text was replaced"
            },
            Self::EditedTextRange => "adjusted text annotation coverage to the edited text",
            Self::RemovedPowerPoint95Copy => {
                "published the edited PowerPoint 97 storage and removed the PowerPoint 95 copy"
            },
            Self::TextProp(defect) => defect.repair(),
            Self::Shape(defect) => defect.repair(),
            Self::SlideList(defect) => defect.repair(),
            Self::Persist(defect) => defect.repair(),
            Self::UserEditChain(defect) => defect.repair(),
            Self::RecordFraming(defect) => defect.repair(),
            Self::PowerPoint95(defect) => defect.repair(),
            Self::PowerPoint40(defect) => defect.repair(),
            Self::ExternalObject(defect) => defect.repair(),
            Self::Container(defect) => defect.repair(),
            Self::PropertySet(defect) => defect.repair(),
        }
    }
}

impl From<TextPropDefect> for Defect {
    fn from(defect: TextPropDefect) -> Self {
        Self::TextProp(defect)
    }
}

impl From<UserEditChainDefect> for Defect {
    fn from(defect: UserEditChainDefect) -> Self {
        Self::UserEditChain(defect)
    }
}

impl From<PersistDefect> for Defect {
    fn from(defect: PersistDefect) -> Self {
        Self::Persist(defect)
    }
}

impl From<SlideListDefect> for Defect {
    fn from(defect: SlideListDefect) -> Self {
        Self::SlideList(defect)
    }
}

impl From<ShapeDefect> for Defect {
    fn from(defect: ShapeDefect) -> Self {
        Self::Shape(defect)
    }
}

impl From<PowerPoint95Defect> for Defect {
    fn from(defect: PowerPoint95Defect) -> Self {
        Self::PowerPoint95(defect)
    }
}

impl From<PowerPoint40Defect> for Defect {
    fn from(defect: PowerPoint40Defect) -> Self {
        Self::PowerPoint40(defect)
    }
}

impl From<ExternalObjectDefect> for Defect {
    fn from(defect: ExternalObjectDefect) -> Self {
        Self::ExternalObject(defect)
    }
}

impl From<RecordFramingDefect> for Defect {
    fn from(defect: RecordFramingDefect) -> Self {
        Self::RecordFraming(defect)
    }
}

impl From<litchi_cfb::Defect> for Defect {
    fn from(defect: litchi_cfb::Defect) -> Self {
        Self::Container(defect)
    }
}

impl From<litchi_ole_common::leniency::Defect> for Defect {
    fn from(defect: litchi_ole_common::leniency::Defect) -> Self {
        Self::PropertySet(defect)
    }
}

/// Where in the presentation a repaired defect was found.
///
/// Each field is filled in by the parse layer that knows it; a field stays
/// `None` when the defect was found by a reader that has no such context
/// (for example [`crate::EscherTextboxWrapper::new_with_report`] called on a
/// detached text-box payload, which knows neither its slide nor its shape).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct DefectLocation {
    /// Persist ID of the slide or notes record whose drawing holds the text.
    pub persist_id: Option<u32>,
    /// `OfficeArt` shape ID (`spid`) of the text box holding the text.
    pub shape_id: Option<u32>,
}

/// One repaired defect, with enough context to locate it in the file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ToleratedDefect {
    /// Which defect class was repaired.
    pub defect: Defect,
    /// Class-specific detail. For
    /// [`TextPropDefect::StyleTextPropCoverage`] this is the zero-based index
    /// of the offending run within its `StyleTextPropAtom` (paragraph runs
    /// first, then character runs; a dropped tail records the index where
    /// another run would have started). The reserved-bit classes store the
    /// raw, unmasked 16-bit flags value. For a [`Defect::Container`] it is
    /// the compound-file context (a directory SID, sector index, or header
    /// field value — see [`litchi_cfb::ToleratedDefect::context`]). For a
    /// [`Defect::PropertySet`] it is the property-set context (a property
    /// identifier, stored field value, or section index — see
    /// [`litchi_ole_common::leniency::ToleratedDefect::context`]). Every
    /// other class documents its context on its variant.
    pub context: u32,
    /// The slide/notes page and shape the defect was found in.
    pub location: DefectLocation,
}

/// Everything a read repaired, in the order the defects were found.
///
/// An empty report means the presentation conformed and no substitution was
/// made. After a [`Leniency::Strict`] read the report can still list
/// [`Defect::TextProp`] repairs, which `PowerPoint` itself applies.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ToleranceReport {
    defects: Vec<ToleratedDefect>,
    unrecorded: u32,
}

/// The extent of a [`ToleranceReport`] at one point of a parse.
#[derive(Debug, Clone, Copy)]
pub(crate) struct ReportCheckpoint {
    recorded: usize,
    unrecorded: u32,
}

impl ToleranceReport {
    /// Whether the presentation parsed without any repair.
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
    pub(crate) fn record(&mut self, defect: impl Into<Defect>, context: u32) {
        if self.defects.len() < MAX_RECORDED_DEFECTS {
            self.defects.push(ToleratedDefect {
                defect: defect.into(),
                context,
                location: DefectLocation::default(),
            });
        } else {
            self.unrecorded = self.unrecorded.saturating_add(1);
        }
    }

    /// Record one repair whose location is already known.
    pub(crate) fn record_at(
        &mut self,
        defect: impl Into<Defect>,
        context: u32,
        location: DefectLocation,
    ) {
        let start = self.defects.len();
        self.record(defect, context);
        self.locate_from(start, location);
    }

    /// Capture the report's current extent, so the repairs recorded by a
    /// parse that is later abandoned can be discarded with
    /// [`Self::rollback`].
    pub(crate) fn checkpoint(&self) -> ReportCheckpoint {
        ReportCheckpoint {
            recorded: self.defects.len(),
            unrecorded: self.unrecorded,
        }
    }

    /// Discard every repair recorded since `checkpoint` was taken.
    pub(crate) fn rollback(&mut self, checkpoint: ReportCheckpoint) {
        self.defects.truncate(checkpoint.recorded);
        self.unrecorded = checkpoint.unrecorded;
    }

    /// Merge another parse's report into this one, keeping discovery order
    /// and each entry's location.
    ///
    /// The stored-entry bound applies to the merged report as a whole;
    /// entries that no longer fit join the unrecorded count.
    pub(crate) fn append(&mut self, other: &ToleranceReport) {
        for tolerated in other.defects() {
            if self.defects.len() < MAX_RECORDED_DEFECTS {
                self.defects.push(*tolerated);
            } else {
                self.unrecorded = self.unrecorded.saturating_add(1);
            }
        }
        self.unrecorded = self.unrecorded.saturating_add(other.unrecorded);
    }

    /// Merge the repairs the compound-file reader applied while opening the
    /// presentation's container, as [`Defect::Container`] entries in
    /// discovery order. The container's own overflow count joins this
    /// report's unrecorded count.
    pub(crate) fn append_container(&mut self, container: &litchi_cfb::ToleranceReport) {
        for tolerated in container.defects() {
            self.record(Defect::Container(tolerated.defect), tolerated.context);
        }
        self.unrecorded = self.unrecorded.saturating_add(container.unrecorded());
    }

    /// Merge the repairs the property-set reader applies to the
    /// presentation's metadata streams, as [`Defect::PropertySet`] entries
    /// in discovery order, each stream's overflow count joining this
    /// report's.
    ///
    /// `read` parses one stream by path. A stream that is present but not a
    /// property set at all is recorded as
    /// [`litchi_ole_common::leniency::StreamDefect::UnreadableSummaryInformation`]
    /// or
    /// [`litchi_ole_common::leniency::StreamDefect::UnreadableDocumentSummaryInformation`].
    /// No absent or unreadable stream fails the open: no presentation content
    /// depends on the metadata, and the property-set accessors still report
    /// the failure when the metadata is asked for.
    pub(crate) fn append_property_sets(
        &mut self,
        mut read: impl FnMut(
            &[&str],
        ) -> Result<
            litchi_ole_common::property_set::Stream,
            litchi_ole_common::Error,
        >,
    ) {
        use litchi_ole_common::leniency::StreamDefect;
        for (name, unreadable) in PROPERTY_SET_STREAMS.into_iter().zip([
            StreamDefect::UnreadableSummaryInformation,
            StreamDefect::UnreadableDocumentSummaryInformation,
        ]) {
            let stream = match read(&[name]) {
                Ok(stream) => stream,
                // A stream that is not a property set at all carries no
                // metadata; it is read as absent, and that is recorded.
                Err(litchi_ole_common::Error::Cfb(litchi_cfb::OleError::InvalidFormat(_))) => {
                    self.record(
                        Defect::PropertySet(litchi_ole_common::leniency::Defect::Stream(
                            unreadable,
                        )),
                        0,
                    );
                    continue;
                },
                Err(_) => continue,
            };
            let parsed = stream.tolerance_report();
            for tolerated in parsed.defects() {
                self.record(Defect::PropertySet(tolerated.defect), tolerated.context);
            }
            self.unrecorded = self.unrecorded.saturating_add(parsed.unrecorded());
        }
    }

    /// Fill in location fields that are still unknown on every defect
    /// recorded at or after index `start`.
    ///
    /// Callers capture `start` as `self.defects().len()` before handing the
    /// report to a lower layer and stamp what they know afterwards. Fields a
    /// lower layer already set are kept.
    pub(crate) fn locate_from(&mut self, start: usize, location: DefectLocation) {
        for tolerated in self.defects.iter_mut().skip(start) {
            if tolerated.location.persist_id.is_none() {
                tolerated.location.persist_id = location.persist_id;
            }
            if tolerated.location.shape_id.is_none() {
                tolerated.location.shape_id = location.shape_id;
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strict_is_the_default() {
        assert_eq!(Leniency::default(), Leniency::Strict);
        assert!(!Leniency::Strict.tolerates_user_edit_chain_defects());
        assert!(Leniency::TolerateUserEditChainDefects.tolerates_user_edit_chain_defects());
        assert_eq!(crate::OpenOptions::default().leniency, Leniency::Strict);
    }

    #[test]
    fn a_fresh_report_is_clean() {
        let report = ToleranceReport::default();
        assert!(report.is_clean());
        assert_eq!(report.total(), 0);
        assert!(report.defects().is_empty());
    }

    #[test]
    fn recorded_defects_are_returned_in_discovery_order() {
        let mut report = ToleranceReport::default();
        report.record(TextPropDefect::StyleTextPropCoverage, 3);
        report.record(TextPropDefect::ReservedBulletFlagBits, 0x00F0);
        report.record(TextPropDefect::ReservedWrapFlagBits, 0xFFF8);

        assert!(!report.is_clean());
        assert_eq!(report.total(), 3);
        assert_eq!(
            report
                .defects()
                .iter()
                .map(|d| (d.defect, d.context))
                .collect::<Vec<_>>(),
            vec![
                (Defect::TextProp(TextPropDefect::StyleTextPropCoverage), 3),
                (
                    Defect::TextProp(TextPropDefect::ReservedBulletFlagBits),
                    0x00F0
                ),
                (
                    Defect::TextProp(TextPropDefect::ReservedWrapFlagBits),
                    0xFFF8
                ),
            ]
        );
    }

    /// A hostile style atom must not be able to grow the report without
    /// limit.
    #[test]
    fn defects_past_the_bound_are_counted_not_stored() {
        let mut report = ToleranceReport::default();
        for index in 0..(MAX_RECORDED_DEFECTS + 5) {
            report.record(TextPropDefect::StyleTextPropCoverage, index as u32);
        }
        for _ in 0..3 {
            report.record(TextPropDefect::ReservedBulletFlagBits, 0x00F0);
        }

        assert_eq!(report.defects().len(), MAX_RECORDED_DEFECTS);
        assert_eq!(report.unrecorded(), 8);
        assert_eq!(report.total(), MAX_RECORDED_DEFECTS as u64 + 8);
    }

    #[test]
    fn appended_reports_merge_within_the_bound() {
        let mut base = ToleranceReport::default();
        base.record(TextPropDefect::StyleTextPropCoverage, 7);

        let mut parsed = ToleranceReport::default();
        parsed.record(TextPropDefect::ReservedWrapFlagBits, 0x00F8);
        for _ in 1..MAX_RECORDED_DEFECTS {
            parsed.record(TextPropDefect::ReservedBulletFlagBits, 0x00F0);
        }
        assert_eq!(parsed.unrecorded(), 0);

        base.append(&parsed);
        assert_eq!(base.defects().len(), MAX_RECORDED_DEFECTS);
        assert_eq!(base.unrecorded(), 1);
        assert_eq!(base.total(), MAX_RECORDED_DEFECTS as u64 + 1);
        assert_eq!(
            base.defects()[0],
            ToleratedDefect {
                defect: Defect::TextProp(TextPropDefect::StyleTextPropCoverage),
                context: 7,
                location: DefectLocation::default(),
            }
        );

        let mut clean = ToleranceReport::default();
        clean.append(&ToleranceReport::default());
        assert!(clean.is_clean());
    }

    #[test]
    fn rolling_back_discards_later_repairs_only() {
        let mut report = ToleranceReport::default();
        report.record(TextPropDefect::StyleTextPropCoverage, 0);
        let checkpoint = report.checkpoint();
        for _ in 0..MAX_RECORDED_DEFECTS + 2 {
            report.record(TextPropDefect::ReservedBulletFlagBits, 0x00F1);
        }
        assert_eq!(report.unrecorded(), 3);
        report.rollback(checkpoint);
        assert_eq!(report.total(), 1);
        assert_eq!(
            report.defects()[0].defect,
            Defect::TextProp(TextPropDefect::StyleTextPropCoverage)
        );
    }

    #[test]
    fn locating_fills_only_unknown_fields_of_later_defects() {
        let mut report = ToleranceReport::default();
        report.record(TextPropDefect::StyleTextPropCoverage, 0);
        let start = report.defects().len();
        report.record(TextPropDefect::ReservedBulletFlagBits, 0x00F1);
        report.locate_from(
            start,
            DefectLocation {
                persist_id: None,
                shape_id: Some(1025),
            },
        );
        report.locate_from(
            0,
            DefectLocation {
                persist_id: Some(256),
                shape_id: Some(9999),
            },
        );

        let locations: Vec<_> = report.defects().iter().map(|d| d.location).collect();
        assert_eq!(
            locations,
            vec![
                DefectLocation {
                    persist_id: Some(256),
                    shape_id: Some(9999),
                },
                DefectLocation {
                    persist_id: Some(256),
                    shape_id: Some(1025),
                },
            ]
        );

        // Appending keeps each entry's location.
        let mut merged = ToleranceReport::default();
        merged.append(&report);
        assert_eq!(merged, report);
    }

    #[test]
    fn every_defect_class_describes_its_repair() {
        let defects = [
            Defect::from(TextPropDefect::StyleTextPropCoverage),
            Defect::from(TextPropDefect::ReservedBulletFlagBits),
            Defect::from(TextPropDefect::ReservedWrapFlagBits),
            Defect::from(TextPropDefect::UnknownTextAlignment),
            Defect::from(TextPropDefect::UnknownFontAlignment),
            Defect::from(TextPropDefect::UnknownTextDirection),
            Defect::from(TextPropDefect::UnknownTabType),
            Defect::from(TextPropDefect::IndentLevelOutOfRange),
            Defect::from(TextPropDefect::InvalidColorIndex),
            Defect::from(SlideListDefect::SlidePersistAtomHeader),
            Defect::from(SlideListDefect::TruncatedSlidePersistAtom),
            Defect::from(SlideListDefect::NullSlideReference),
            Defect::from(SlideListDefect::TextPlaceholderCount),
            Defect::from(SlideListDefect::DuplicateSlideId),
            Defect::from(SlideListDefect::DuplicateSlidePersistRef),
            Defect::from(SlideListDefect::StaleSlidePersistRef),
            Defect::from(PersistDefect::MissingCurrentUser),
            Defect::from(PersistDefect::UnusableCurrentEditOffset),
            Defect::from(PersistDefect::CurrentUserNameLength),
            Defect::from(PersistDefect::UserEditAtomLength),
            Defect::from(PersistDefect::PersistDirectoryRecordType),
            Defect::from(PersistDefect::ZeroCountPersistRun),
            Defect::from(PersistDefect::DuplicatePersistId),
            Defect::from(PersistDefect::CurrentUserHeader),
            Defect::from(PersistDefect::CurrentUserSize),
            Defect::from(PersistDefect::UnreadableCurrentUser),
            Defect::from(SlideListDefect::SlideListVersion),
            Defect::from(SlideListDefect::DuplicateSlideList),
            Defect::from(SlideListDefect::UnreadableSlideListText),
            Defect::from(UserEditChainDefect::Cycle),
            Defect::from(ShapeDefect::UnreadableShape),
            Defect::from(ShapeDefect::DuplicateTextRuler),
            Defect::from(ShapeDefect::DuplicateRoundTripAtom),
            Defect::from(ShapeDefect::UnknownRoundTripPlaceholderId),
            Defect::from(ShapeDefect::UnresolvedOutlineTextRef),
            Defect::from(litchi_cfb::Defect::Allocation(
                litchi_cfb::AllocationDefect::ChainLongerThanSize,
            )),
            Defect::from(litchi_ole_common::leniency::Defect::String(
                litchi_ole_common::leniency::StringDefect::LossyDecode,
            )),
        ];
        for defect in defects {
            assert!(!defect.repair().is_empty());
        }
        assert_eq!(
            Defect::TextProp(TextPropDefect::StyleTextPropCoverage).repair(),
            TextPropDefect::StyleTextPropCoverage.repair()
        );
    }

    /// A conformant presentation opens through the default
    /// ([`Leniency::Strict`]) path with an empty report.
    #[test]
    fn a_conformant_presentation_opens_with_a_clean_report() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/ppt/SampleShow.ppt");
        let mut package = crate::raw::Reader::open(path).unwrap();
        let presentation = package.presentation().unwrap();

        let report = presentation.tolerance_report();
        assert!(report.is_clean());
        assert_eq!(report.total(), 0);
        assert!(report.defects().is_empty());

        // Reading every slide's and notes page's text boxes repairs nothing.
        let collected = presentation.collect_tolerance_report().unwrap();
        assert!(collected.is_clean());
        for slide in presentation.slides().unwrap() {
            assert!(slide.tolerance_report().unwrap().is_clean());
        }
    }
}
