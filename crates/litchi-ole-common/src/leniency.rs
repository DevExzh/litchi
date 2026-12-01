//! Repair reporting for non-structural OLE Property Set defects.
//!
//! [MS-OLEPS] states its string, padding, and header constraints as producer
//! requirements without prescribing reader recovery. Windows (ole32 over
//! `MultiByteToWideChar`), Word's property pages, and Apache POI read past a
//! known set of such deviations, so rejecting them would cost the caller all
//! document metadata over a byte that cannot change what a conforming
//! property set means. This module is the contract for the same repairs here.
//!
//! **Reference-compatible repairs are applied by default and recorded.** The
//! parser applies the substitution documented on each [`StringDefect`],
//! [`PropertyDefect`], and [`StreamDefect`] variant under every [`Leniency`]
//! variant, including the default [`Leniency::Strict`], and records it in the
//! [`ToleranceReport`] carried by the parsed stream
//! ([`crate::property_set::Stream::tolerance_report`]). Nothing is swallowed
//! silently: an empty report means the stream conformed, and a conformant
//! stream parses exactly as before.
//!
//! **Opt-in repairs** would trade strictness for reach behind explicit
//! [`Leniency`] variants; [`StreamDefect::UnsupportedVersion`] and
//! [`StreamDefect::SectionCount`] are that class and stay rejected for now,
//! since a future property-set version might need new semantics.
//!
//! **Structural corruption and resource limits stay hard errors**: byte order,
//! descriptor and section framing that leaves the stream, offset arithmetic
//! overflow, and every allocation or size ceiling.
//!
//! The defect enumerations are closed. A variant whose repair is not applied
//! says so in its documentation; the parser rejects that deviation and the
//! variant is never recorded.
//!
//! # Merging into a format crate's report
//!
//! Format crates (`litchi-doc`, `litchi-xls`, `litchi-ppt`) read
//! `SummaryInformation` and `DocumentSummaryInformation` through this crate
//! and own their own closed `Defect` enumerations and bounded reports. To
//! surface property-set repairs, a format crate adds one wrapping variant and
//! copies each parsed stream's report:
//!
//! ```ignore
//! // In the format crate's leniency module:
//! pub enum Defect {
//!     // ...format-specific families...
//!     /// A property-set repair applied while reading document metadata.
//!     PropertySet(litchi_ole_common::leniency::Defect),
//! }
//!
//! // After `Stream::parse` (or a `PropertySetReader` call) succeeds:
//! let parsed = stream.tolerance_report();
//! for tolerated in parsed {
//!     report.record(Defect::PropertySet(tolerated.defect), tolerated.context);
//! }
//! // Carry the stream's overflow count into the format report's own.
//! report.count_unrecorded(parsed.unrecorded());
//! ```
//!
//! The same pattern applies to the compound-file container's
//! `litchi_cfb::ToleranceReport`. Reports from several streams of one file
//! merge directly with [`ToleranceReport::append`], which preserves discovery
//! order and the [`MAX_RECORDED_DEFECTS`] bound.

/// Upper bound on individually recorded defects.
///
/// A hostile or merely enormous property set must not be able to make the
/// report grow without limit. Defects beyond this bound are counted, not
/// stored; see [`ToleranceReport::unrecorded`].
pub const MAX_RECORDED_DEFECTS: usize = 1024;

/// How the parser treats non-structural property-set defects.
///
/// Every variant applies and records the reference-compatible repairs listed
/// by [`Defect`]. Opt-in variants may be added for repairs that involve a
/// judgment call; structural corruption and resource limits are hard errors
/// under every variant.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum Leniency {
    /// Apply only the default, reference-compatible repairs.
    #[default]
    Strict,
}

/// A property-set string deviation (MS-OLEPS 2.5, 2.15).
///
/// The recorded [`ToleratedDefect::context`] is the property identifier
/// whose value (or dictionary entry) carried the string.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum StringDefect {
    /// An ANSI string held a malformed multibyte sequence, or a UTF-16
    /// string an unpaired surrogate.
    ///
    /// The string is decoded with U+FFFD substituted for each malformed
    /// sequence, as `MultiByteToWideChar` and Java's replacing decoders do;
    /// one entry is recorded per affected property (PID 0 for the
    /// dictionary). The original bytes are not retained, so the property-set
    /// editor refuses to rewrite such a stream.
    LossyDecode,
    /// A string was not NUL-terminated within its declared size.
    ///
    /// The declared bytes are decoded up to the first terminator, or whole
    /// when none is present, as POI does; the size field alone bounds the
    /// string, so nothing is lost and a rewrite adds the terminator. One
    /// entry is recorded per affected property (PID 0 for the dictionary).
    MissingTerminator,
    /// PID 1 named a code page outside the supported table.
    ///
    /// The section's strings are decoded as Windows-1252, the default when
    /// PID 1 is absent (LibreOffice likewise keeps its default encoding for
    /// an unknown page). The unrepresentable PID 1 is dropped from the
    /// parsed section, so the property-set editor refuses to rewrite such a
    /// stream. The context is the stored code-page identifier.
    UnsupportedCodePage,
}

impl StringDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::LossyDecode => "decoded the string lossily, substituting U+FFFD",
            Self::MissingTerminator => {
                "decoded the declared bytes; the absent terminator was not required"
            },
            Self::UnsupportedCodePage => "decoded the section's strings as Windows-1252",
        }
    }
}

/// A per-property deviation (MS-OLEPS 2.15, MS-OSHARED composite layouts).
///
/// The recorded [`ToleratedDefect::context`] is the property identifier.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum PropertyDefect {
    /// A nested reserved word or trailing padding was not zero.
    ///
    /// The bytes are ignored, as the parser already did for the top-level
    /// reserved word; the offset table bounds every value, so they carry
    /// nothing and a rewrite zeroes them.
    NonZeroPadding,
    /// One property's value could not be parsed.
    ///
    /// The property (and any dictionary name for it) is dropped so every
    /// other property in the section stays readable, as POI's per-property
    /// resolution and Word's property pages allow. This includes a value
    /// that trips a per-value element-count or nesting guard. Allocation
    /// failures and the section and dictionary count ceilings stay fatal.
    /// The drop loses content, so the property-set editor refuses to
    /// rewrite such a stream.
    MalformedValue,
    /// PID 0, the dictionary identifier, held bytes that do not parse as a
    /// dictionary: some spreadsheet producers store a typed string there,
    /// and a damaged dictionary reads the same way.
    ///
    /// POI retries such a PID 0 as an ordinary typed value and keeps it;
    /// here the bytes are kept opaque and written back unchanged by a
    /// rewrite, so nothing is lost, but no property names are read from
    /// them. (LibreOffice skips PID 0 only in sections that cannot carry a
    /// dictionary.) The bytes stay tied to the code page they were read
    /// with, so an edit that changes the section's code page is refused.
    /// The dictionary-count safety limit stays a hard error. The context is
    /// 0, the property identifier.
    OpaqueDictionary,
    /// A property's offset in the section's property table ([MS-OLEPS]
    /// 2.20) was not a multiple of 4.
    ///
    /// Macintosh Word 6 and other older producers pack values without the
    /// padding the specification asks for. The value is read where the
    /// offset points, as olefile reads it; the offset still has to
    /// lie inside the section past the property table, and a value that
    /// does not parse there is [`Self::MalformedValue`]. Nothing is lost,
    /// and a rewrite places every value at a multiple of 4.
    UnalignedOffset,
}

impl PropertyDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::NonZeroPadding => "ignored the nonzero reserved or padding bytes",
            Self::MalformedValue => {
                "dropped the malformed property; the rest of the section was kept"
            },
            Self::OpaqueDictionary => "kept the unreadable PID 0 bytes opaque and unchanged",
            Self::UnalignedOffset => "read the value at its unaligned offset",
        }
    }
}

/// A property-set stream header or section-framing deviation (MS-OLEPS
/// 2.20, 2.21).
///
/// The recorded [`ToleratedDefect::context`] is the stored field value for
/// [`Self::UnsupportedVersion`] and [`Self::SectionCount`], the section
/// index for [`Self::SectionSizeMismatch`] and [`Self::SectionSizeShort`],
/// the stream length for [`Self::EmptyStream`], the section index for
/// [`Self::ByteSwappedFormatIdentifier`], and 0 for the unreadable stream
/// defects.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum StreamDefect {
    /// The stream version was neither 0 nor 1 (opt-in class).
    ///
    /// Not repaired: the parser rejects this deviation. POI rejects any
    /// nonzero format word outright, and a newer version may carry semantics
    /// this grammar cannot represent, so a repair would be a judgment call
    /// for a future opt-in [`Leniency`] variant.
    UnsupportedVersion,
    /// The section count was above 2 (opt-in class); a count of zero is
    /// [`Self::EmptyStream`].
    ///
    /// Not repaired: the parser rejects this deviation. Skipping sections
    /// beyond the two the model represents would silently lose content, so
    /// it is left to a future opt-in [`Leniency`] variant.
    SectionCount,
    /// A section's size field overran the range its descriptor implies: the
    /// next section's offset, or the stream end.
    ///
    /// Sections are located by offset, as POI and LibreOffice read them; the
    /// size is clamped to the implied range. Duplicate and out-of-range
    /// offsets stay fatal. The context is the section's descriptor index.
    SectionSizeMismatch,
    /// A section's size field ended before its own property table or
    /// property values.
    ///
    /// The section is read over the range its descriptor implies (up to the
    /// next section's offset, or the stream end), as LibreOffice locates
    /// properties by offset alone and POI bounds them by the stream; a
    /// rewrite writes the true size. Offsets beyond the implied range stay
    /// fatal. The context is the section's descriptor index.
    SectionSizeShort,
    /// The stream held no property set: every byte was zero (a placeholder
    /// that was never written), or the header declared no section.
    ///
    /// The stream is read as a property set without sections, so it
    /// carries no property; a rewrite writes a complete stream. A
    /// nonzero stream whose header is not a property-set header stays
    /// fatal. The context is the stream length in bytes.
    EmptyStream,
    /// The `\x05SummaryInformation` stream ([MS-OLEPS] 2.25.1) is not a
    /// readable [MS-OLEPS] 2.21 `PropertySetStream`.
    ///
    /// Recorded by the metadata readers that read past it
    /// ([`crate::property_set::PropertySetReader::metadata_with_report`],
    /// [`crate::property_set::SummaryProperties::from_editor`]): its fields
    /// read as absent, and the metadata editor refuses any change to the
    /// stream, so it is never overwritten. [`crate::property_set::Stream::parse`]
    /// itself still fails on it. The context is 0.
    UnreadableSummaryInformation,
    /// The `\x05DocumentSummaryInformation` stream ([MS-OSHARED] 2.3.3.2.2
    /// and 2.3.3.2.3) is not a readable [MS-OLEPS] 2.21
    /// `PropertySetStream`; as [`Self::UnreadableSummaryInformation`], for
    /// the document-summary and user-defined sections it would hold.
    UnreadableDocumentSummaryInformation,
    /// A section's FMTID was the `SummaryInformation`,
    /// `DocumentSummaryInformation` or user-defined properties FMTID with
    /// its `Data1`, `Data2` and `Data3` fields stored big-endian.
    ///
    /// [MS-OLEPS] 2.21 stores an FMTID in the little-endian [MS-DTYP]
    /// 2.3.4.2 packet form; Macintosh Word 6 wrote the `SummaryInformation`
    /// FMTID in its native byte order. The swapped value is no registered
    /// FMTID, so the section is read as the standard one (olefile reads such
    /// sections by position; LibreOffice and POI match the FMTID exactly and
    /// read none of their properties). A stream that already holds the
    /// standard FMTID is read as stored. Nothing is lost, and a rewrite
    /// stores the FMTID little-endian. The context is the section's
    /// descriptor index.
    ByteSwappedFormatIdentifier,
}

impl StreamDefect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::UnsupportedVersion => "parsed the stream with version 1 semantics",
            Self::SectionCount => "parsed the sections the grammar supports and skipped the rest",
            Self::SectionSizeMismatch => {
                "trusted the descriptor-implied section range, clamped to the stream"
            },
            Self::SectionSizeShort => "extended the short section to its descriptor-implied range",
            Self::EmptyStream => "read the stream as a property set without sections",
            Self::UnreadableSummaryInformation | Self::UnreadableDocumentSummaryInformation => {
                "read past the unreadable stream; its metadata reads as absent"
            },
            Self::ByteSwappedFormatIdentifier => {
                "read the byte-swapped section FMTID as the standard FMTID"
            },
        }
    }
}

/// One class of defect repaired while a property set was parsed.
///
/// This enumeration is closed by design: it is the exhaustive contract of
/// what a parse may change about a property set.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// A string decoding deviation.
    String(StringDefect),
    /// A per-property deviation.
    Property(PropertyDefect),
    /// A stream header or section-framing deviation.
    Stream(StreamDefect),
}

impl Defect {
    /// A short, stable description of what the repair did.
    #[must_use]
    pub const fn repair(self) -> &'static str {
        match self {
            Self::String(defect) => defect.repair(),
            Self::Property(defect) => defect.repair(),
            Self::Stream(defect) => defect.repair(),
        }
    }

    /// Whether the repaired value carries exactly the source's content.
    ///
    /// A content-preserving repair only changes framing a re-serialization
    /// writes canonically anyway. A content-changing one (a lossy decode, a
    /// code-page fallback, a dropped property, a skipped section) must not be
    /// written back as if it were the source; the property-set editor
    /// refuses to rewrite a stream that needed one.
    #[must_use]
    pub const fn preserves_content(self) -> bool {
        match self {
            Self::String(StringDefect::MissingTerminator)
            | Self::Property(
                PropertyDefect::NonZeroPadding
                | PropertyDefect::OpaqueDictionary
                | PropertyDefect::UnalignedOffset,
            )
            | Self::Stream(
                StreamDefect::SectionSizeMismatch
                | StreamDefect::SectionSizeShort
                | StreamDefect::EmptyStream
                | StreamDefect::ByteSwappedFormatIdentifier,
            ) => true,
            Self::String(StringDefect::LossyDecode | StringDefect::UnsupportedCodePage)
            | Self::Property(PropertyDefect::MalformedValue)
            | Self::Stream(
                StreamDefect::UnsupportedVersion
                | StreamDefect::SectionCount
                | StreamDefect::UnreadableSummaryInformation
                | StreamDefect::UnreadableDocumentSummaryInformation,
            ) => false,
        }
    }
}

impl From<StringDefect> for Defect {
    fn from(defect: StringDefect) -> Self {
        Self::String(defect)
    }
}

impl From<PropertyDefect> for Defect {
    fn from(defect: PropertyDefect) -> Self {
        Self::Property(defect)
    }
}

impl From<StreamDefect> for Defect {
    fn from(defect: StreamDefect) -> Self {
        Self::Stream(defect)
    }
}

/// One repaired defect, with enough context to locate it in the stream.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ToleratedDefect {
    /// Which defect class was repaired.
    pub defect: Defect,
    /// Where the defect was found, as documented on each defect family: a
    /// property identifier, a stored field value, or a section index.
    pub context: u32,
}

/// Everything a parse repaired, in the order the defects were found.
///
/// An empty report means the property set conformed and no substitution was
/// made.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ToleranceReport {
    defects: Vec<ToleratedDefect>,
    unrecorded: u32,
}

impl ToleranceReport {
    /// Whether the property set parsed without any repair.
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

    /// Iterates the individually recorded defects, in discovery order.
    #[inline]
    pub fn iter(&self) -> std::slice::Iter<'_, ToleratedDefect> {
        self.defects.iter()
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

    /// Whether every repair kept the source's content (see
    /// [`Defect::preserves_content`]).
    ///
    /// Once defects overflowed the record bound their classes are unknown,
    /// so an overflowed report is conservatively not content-preserving.
    #[must_use]
    pub fn preserves_content(&self) -> bool {
        self.unrecorded == 0
            && self
                .defects
                .iter()
                .all(|tolerated| tolerated.defect.preserves_content())
    }

    /// Whether any recorded defect is of class `defect`.
    #[must_use]
    pub fn contains(&self, defect: impl Into<Defect>) -> bool {
        let defect = defect.into();
        self.defects
            .iter()
            .any(|tolerated| tolerated.defect == defect)
    }

    /// Record one repair, saturating at [`MAX_RECORDED_DEFECTS`] stored
    /// entries.
    pub(crate) fn record(&mut self, defect: impl Into<Defect>, context: u32) {
        if self.defects.len() < MAX_RECORDED_DEFECTS {
            self.defects.push(ToleratedDefect {
                defect: defect.into(),
                context,
            });
        } else {
            self.unrecorded = self.unrecorded.saturating_add(1);
        }
    }

    /// Merge another report into this one, keeping discovery order.
    ///
    /// The stored-entry bound applies to the merged report as a whole;
    /// entries that no longer fit join the unrecorded count.
    pub fn append(&mut self, other: &ToleranceReport) {
        for tolerated in other {
            self.record(tolerated.defect, tolerated.context);
        }
        self.unrecorded = self.unrecorded.saturating_add(other.unrecorded);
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
        report.record(StringDefect::LossyDecode, 2);
        report.record(PropertyDefect::MalformedValue, 0x0d);
        report.record(StreamDefect::SectionSizeMismatch, 1);

        assert!(!report.is_clean());
        assert_eq!(report.total(), 3);
        assert!(report.contains(PropertyDefect::MalformedValue));
        assert!(!report.contains(PropertyDefect::NonZeroPadding));
        assert_eq!(
            (&report)
                .into_iter()
                .map(|d| (d.defect, d.context))
                .collect::<Vec<_>>(),
            vec![
                (Defect::String(StringDefect::LossyDecode), 2),
                (Defect::Property(PropertyDefect::MalformedValue), 0x0d),
                (Defect::Stream(StreamDefect::SectionSizeMismatch), 1),
            ]
        );
    }

    /// A hostile stream must not be able to grow the report without limit.
    #[test]
    fn defects_past_the_bound_are_counted_not_stored() {
        let mut report = ToleranceReport::default();
        for pid in 0..(MAX_RECORDED_DEFECTS + 5) {
            report.record(StringDefect::MissingTerminator, u32::try_from(pid).unwrap());
        }
        assert_eq!(report.defects().len(), MAX_RECORDED_DEFECTS);
        assert_eq!(report.unrecorded(), 5);
        assert_eq!(report.total(), MAX_RECORDED_DEFECTS as u64 + 5);
    }

    #[test]
    fn appended_reports_merge_within_the_bound() {
        let mut base = ToleranceReport::default();
        base.record(StringDefect::UnsupportedCodePage, 28591);

        let mut other = ToleranceReport::default();
        for _ in 0..MAX_RECORDED_DEFECTS {
            other.record(PropertyDefect::NonZeroPadding, 2);
        }
        other.unrecorded = 2;

        base.append(&other);
        assert_eq!(base.defects().len(), MAX_RECORDED_DEFECTS);
        assert_eq!(base.unrecorded(), 3);
        assert_eq!(base.total(), MAX_RECORDED_DEFECTS as u64 + 3);
        assert_eq!(
            base.defects()[0],
            ToleratedDefect {
                defect: Defect::String(StringDefect::UnsupportedCodePage),
                context: 28591,
            }
        );

        let mut clean = ToleranceReport::default();
        clean.append(&ToleranceReport::default());
        assert!(clean.is_clean());
    }

    #[test]
    fn every_defect_class_describes_its_repair() {
        let defects = [
            Defect::from(StringDefect::LossyDecode),
            Defect::from(StringDefect::MissingTerminator),
            Defect::from(StringDefect::UnsupportedCodePage),
            Defect::from(PropertyDefect::NonZeroPadding),
            Defect::from(PropertyDefect::MalformedValue),
            Defect::from(PropertyDefect::OpaqueDictionary),
            Defect::from(PropertyDefect::UnalignedOffset),
            Defect::from(StreamDefect::UnsupportedVersion),
            Defect::from(StreamDefect::SectionCount),
            Defect::from(StreamDefect::SectionSizeMismatch),
            Defect::from(StreamDefect::SectionSizeShort),
            Defect::from(StreamDefect::EmptyStream),
            Defect::from(StreamDefect::UnreadableSummaryInformation),
            Defect::from(StreamDefect::UnreadableDocumentSummaryInformation),
            Defect::from(StreamDefect::ByteSwappedFormatIdentifier),
        ];
        for defect in defects {
            assert!(!defect.repair().is_empty(), "{defect:?}");
        }
        assert_eq!(
            Defect::String(StringDefect::LossyDecode).repair(),
            StringDefect::LossyDecode.repair()
        );
    }
}
