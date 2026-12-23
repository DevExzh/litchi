//! Worksheet print records following the cell table.

use super::{
    Edit, Encoder, Error, Limits, Rank, Records, Result, SheetLayout, kind, record_with_limits,
};
use crate::part_edit::{Unit, splice};
use crate::raw::{Cursor, Kind};
use litchi_sheet::print::Settings;

pub(super) fn one(layout: &SheetLayout, kind: Kind) -> Result<Option<&Unit>> {
    let mut units = layout.units_of(kind);
    let first = units.next();
    if units.next().is_some() {
        return Err(Error::InvalidFormat("duplicate worksheet print settings"));
    }
    Ok(first)
}

// [MS-XLSB] 2.4.90 BrtBeginHeaderFooter.
const DIFFERENT_ODD_EVEN: u16 = 1;
const DIFFERENT_FIRST: u16 = 2;
const SCALE_WITH_DOCUMENT: u16 = 4;
const ALIGN_WITH_MARGINS: u16 = 8;
const DEFAULT_FLAGS: u16 = SCALE_WITH_DOCUMENT | ALIGN_WITH_MARGINS;

/// Worksheet header and footer text and layout, including Excel field codes.
///
/// Start from the default or [stored settings](HeaderFooter::settings).
/// On edit, `None` preserves a field and an empty string clears its text.
/// New records default to repeating odd-page text, scaling with the document
/// and aligning with the margins. Layout switches never erase stored text.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct HeaderFooterSettings<'a> {
    /// Header for odd pages and pages without a separate header.
    pub odd_header: Option<&'a str>,
    /// Footer for odd pages and pages without a separate footer.
    pub odd_footer: Option<&'a str>,
    /// Header used when `different_odd_even` is true.
    pub even_header: Option<&'a str>,
    /// Footer used when `different_odd_even` is true.
    pub even_footer: Option<&'a str>,
    /// Header used when `different_first` is true.
    pub first_header: Option<&'a str>,
    /// Footer used when `different_first` is true.
    pub first_footer: Option<&'a str>,
    /// Use separate text for even pages.
    pub different_odd_even: Option<bool>,
    /// Use separate text for the first page.
    pub different_first: Option<bool>,
    /// Scale the header and footer with the printed worksheet.
    pub scale_with_document: Option<bool>,
    /// Align the header and footer with the page margins.
    pub align_with_margins: Option<bool>,
}

impl<'a> HeaderFooterSettings<'a> {
    fn texts(&self) -> [Option<&'a str>; 6] {
        [
            self.odd_header,
            self.odd_footer,
            self.even_header,
            self.even_footer,
            self.first_header,
            self.first_footer,
        ]
    }

    fn flags(&self, mut flags: u16) -> u16 {
        for (value, bit) in [
            (self.different_odd_even, DIFFERENT_ODD_EVEN),
            (self.different_first, DIFFERENT_FIRST),
            (self.scale_with_document, SCALE_WITH_DOCUMENT),
            (self.align_with_margins, ALIGN_WITH_MARGINS),
        ] {
            if let Some(on) = value {
                flags = if on { flags | bit } else { flags & !bit };
            }
        }
        flags
    }
}

/// Raw BIFF12 print strings and their layout flags.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct HeaderFooter {
    flags: u16,
    values: [Option<String>; 6],
}

impl HeaderFooter {
    /// All stored sections, including inactive text. Null strings read as
    /// `None` and zero-length strings as `Some("")`. All flags are populated.
    pub fn settings(&self) -> HeaderFooterSettings<'_> {
        HeaderFooterSettings {
            odd_header: self.values[0].as_deref(),
            odd_footer: self.values[1].as_deref(),
            even_header: self.values[2].as_deref(),
            even_footer: self.values[3].as_deref(),
            first_header: self.values[4].as_deref(),
            first_footer: self.values[5].as_deref(),
            different_odd_even: Some(self.flags & DIFFERENT_ODD_EVEN != 0),
            different_first: Some(self.flags & DIFFERENT_FIRST != 0),
            scale_with_document: Some(self.flags & SCALE_WITH_DOCUMENT != 0),
            align_with_margins: Some(self.flags & ALIGN_WITH_MARGINS != 0),
        }
    }

    /// Text printed as the odd-page header, including Excel format codes.
    pub fn odd_header(&self) -> Option<&str> {
        self.values[0].as_deref().filter(|s| !s.is_empty())
    }

    /// Text printed as the odd-page footer, including Excel format codes.
    pub fn odd_footer(&self) -> Option<&str> {
        self.values[1].as_deref().filter(|s| !s.is_empty())
    }

    /// Whether repeating the odd-page strings with the default layout
    /// would lose printed information.
    pub fn has_custom_layout(&self) -> bool {
        self.flags & (DIFFERENT_ODD_EVEN | DIFFERENT_FIRST) != 0
            || (self.flags & DEFAULT_FLAGS != DEFAULT_FLAGS
                && (self.odd_header().is_some() || self.odd_footer().is_some()))
    }

    pub(crate) fn authored(settings: &HeaderFooterSettings<'_>) -> Result<Self> {
        let texts = settings.texts();
        if !texts.into_iter().flatten().all(Settings::valid_text) {
            return Err(Error::InvalidFormat("invalid Excel header or footer"));
        }
        Ok(Self {
            flags: settings.flags(DEFAULT_FLAGS),
            values: texts.map(|text| text.map(str::to_owned)),
        })
    }

    fn parse(bytes: &[u8], limits: Limits) -> Result<Self> {
        let mut records = Records::new(bytes, limits);
        let bad = || Error::InvalidFormat("invalid worksheet header/footer collection");
        let begin = records.next().transpose()?.ok_or_else(bad)?;
        let end = records.next().transpose()?.ok_or_else(bad)?;
        if begin.kind() != kind::BEGIN_HEADER_FOOTER
            || end.kind() != kind::END_HEADER_FOOTER
            || !end.payload().is_empty()
            || records.next().transpose()?.is_some()
        {
            return Err(bad());
        }
        let mut cursor = Cursor::new(begin.payload(), "BrtBeginHeaderFooter", limits);
        let flags = cursor.read_u16()?;
        let mut values: [Option<String>; 6] = Default::default();
        // The cursor enforces wire limits. Check the 255-unit authoring
        // limit only on new or changed text so stored values can round trip.
        for section in &mut values {
            *section = cursor.read_nullable_wide_string()?;
        }
        cursor.finish()?;
        Ok(Self { flags, values })
    }

    pub(crate) fn encode(&self, limits: Limits) -> Result<Vec<u8>> {
        let mut payload = Vec::new();
        let mut encoder = Encoder::new(&mut payload, limits);
        encoder.write_u16(self.flags)?;
        for section in &self.values {
            if let Some(text) = section {
                encoder.write_wide_string(text)?;
            } else {
                encoder.write_u32(u32::MAX)?;
            }
        }
        let mut bytes = record_with_limits(kind::BEGIN_HEADER_FOOTER, &payload, limits)?;
        Encoder::new(&mut bytes, limits).write_record(kind::END_HEADER_FOOTER, &[])?;
        Ok(bytes)
    }
}

fn page_payload(bytes: &[u8], limits: Limits) -> Result<&[u8]> {
    let record = Records::new(bytes, limits)
        .next()
        .transpose()?
        .ok_or(Error::InvalidFormat("missing BrtPageSetup"))?;
    Ok(record.payload())
}

/// Direct worksheet print sections and any competing compatibility records.
/// A converter must account for the latter even when there is no direct section.
#[derive(Debug)]
pub struct PrintContent {
    /// The ordinary header/footer collection, if present.
    pub sections: Option<HeaderFooter>,
    /// A compatibility branch supplies its own header or footer.
    pub alternate_sections: bool,
    /// A compatibility branch supplies its own page setup.
    pub alternate_setup: bool,
}

pub(crate) fn alternate(
    bytes: &[u8],
    layout: &SheetLayout,
    limits: Limits,
) -> Result<(bool, bool)> {
    let mut sections = false;
    let mut setup = false;
    for unit in layout
        .units_of(kind::AC_BEGIN)
        .chain(layout.units_of(kind::FRT_BEGIN))
    {
        for record in Records::new(&bytes[unit.span.clone()], limits) {
            let id = record?.kind();
            sections |= id == kind::BEGIN_HEADER_FOOTER;
            setup |= id == kind::PAGE_SETUP;
        }
    }
    Ok((sections, setup))
}

pub(crate) fn sections(
    bytes: &[u8],
    layout: &SheetLayout,
    limits: Limits,
) -> Result<Option<HeaderFooter>> {
    one(layout, kind::BEGIN_HEADER_FOOTER)?
        .map(|unit| HeaderFooter::parse(&bytes[unit.span.clone()], limits))
        .transpose()
}

pub(crate) fn read(bytes: &[u8], limits: Limits) -> Result<Settings> {
    let (landscape, sections) = read_parts(bytes, limits)?;
    let mut settings = Settings::default();
    settings.landscape = landscape;
    if let Some(sections) = sections {
        let [header, footer, ..] = sections.values;
        settings.header = header.filter(|s| !s.is_empty());
        settings.footer = footer.filter(|s| !s.is_empty());
    }
    Ok(settings)
}

fn read_parts(bytes: &[u8], limits: Limits) -> Result<(Option<bool>, Option<HeaderFooter>)> {
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    let landscape = if let Some(unit) = one(&layout, kind::PAGE_SETUP)? {
        let payload = page_payload(&bytes[unit.span.clone()], limits)?;
        crate::page_setup::parse_page_setup(payload)?
            .settings
            .landscape
    } else {
        None
    };
    Ok((landscape, sections(bytes, &layout, limits)?))
}

fn edited(
    bytes: &[u8],
    limits: Limits,
    landscape: Option<bool>,
    change: &HeaderFooterSettings<'_>,
) -> Result<Option<Vec<u8>>> {
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    let (alternate_sections, alternate_setup) = alternate(bytes, &layout, limits)?;
    if alternate_sections || (landscape.is_some() && alternate_setup) {
        return Err(Error::UnsupportedFeature(
            "alternate worksheet print settings",
        ));
    }
    let mut edits = Vec::new();
    if let Some(landscape) = landscape {
        if let Some(unit) = one(&layout, kind::PAGE_SETUP)? {
            let mut payload = page_payload(&bytes[unit.span.clone()], limits)?.to_vec();
            crate::page_setup::parse_page_setup(&payload)?;
            // [MS-XLSB] 2.4.722. Set fLandscape and clear fNoOrient.
            let flags = (payload[32] & !0x42) | (u8::from(landscape) << 1);
            if flags != payload[32] {
                payload[32] = flags;
                edits.push((
                    unit.span.clone(),
                    record_with_limits(kind::PAGE_SETUP, &payload, limits)?,
                ));
            }
        } else {
            let mut out = Vec::new();
            crate::page_setup::PageSetup {
                landscape: Some(landscape),
                // Preserve implicit 1x1 fitting when orientation creates the
                // record. A damaged optional flag need not block this edit.
                fit_to_page: matches!(
                    crate::page_setup::fit_to_page_flag(bytes, limits),
                    Ok(Some(true))
                ),
                ..Default::default()
            }
            .write(&mut Encoder::new(&mut out, limits))?;
            let at = layout.insertion(Rank::PageSetup);
            edits.push((at..at, out));
        }
    }
    let mut expected = None;
    if *change != HeaderFooterSettings::default() {
        let (span, mut sections) = if let Some(unit) = one(&layout, kind::BEGIN_HEADER_FOOTER)? {
            (
                unit.span.clone(),
                HeaderFooter::parse(&bytes[unit.span.clone()], limits)?,
            )
        } else {
            let at = layout.insertion(Rank::HeaderFooter);
            (
                at..at,
                HeaderFooter {
                    flags: DEFAULT_FLAGS,
                    values: Default::default(),
                },
            )
        };
        let flags = change.flags(sections.flags);
        let mut changed = flags != sections.flags;
        sections.flags = flags;
        for (slot, value) in sections.values.iter_mut().zip(change.texts()) {
            let Some(text) = value else { continue };
            if slot.as_deref().unwrap_or_default() == text {
                continue;
            }
            if !Settings::valid_text(text) {
                return Err(Error::InvalidFormat("invalid Excel header or footer"));
            }
            if slot
                .as_ref()
                .is_some_and(|s| Settings::picture_fields(s).next().is_some())
            {
                return Err(Error::UnsupportedFeature(
                    "replacing a header or footer picture",
                ));
            }
            *slot = (!text.is_empty()).then(|| text.to_owned());
            changed = true;
        }
        if changed {
            edits.push((span, sections.encode(limits)?));
            expected = Some(sections);
        }
    }
    if edits.is_empty() {
        return Ok(None);
    }
    if edits.windows(2).any(|pair| pair[0].0.end > pair[1].0.start) {
        return Err(Error::InvalidFormat(
            "out-of-order worksheet print settings",
        ));
    }
    // Apply from the end. Equal insertion positions put page setup first.
    let mut result = std::borrow::Cow::Borrowed(bytes);
    for (span, replacement) in edits.into_iter().rev() {
        result = std::borrow::Cow::Owned(splice(&result, span, &replacement));
    }
    let (orientation, sections) = read_parts(&result, limits)?;
    if (landscape.is_some() && orientation != landscape)
        || (expected.is_some() && sections != expected)
    {
        return Err(Error::InvalidFormat(
            "inconsistent worksheet print settings",
        ));
    }
    Ok(Some(result.into_owned()))
}

impl Edit {
    /// Set print orientation and odd-page text on a worksheet at its catalog position.
    /// Unassigned fields and other worksheet records are preserved.
    pub fn set_print_settings(&mut self, sheet: usize, change: &Settings) -> Result<()> {
        let headers = HeaderFooterSettings {
            odd_header: change.header.as_deref(),
            odd_footer: change.footer.as_deref(),
            ..Default::default()
        };
        self.set_print(sheet, change.landscape, &headers)
    }

    /// Edit assigned header and footer fields at a worksheet's catalog position.
    /// Equal values keep their original bytes, even outside the authoring domain.
    ///
    /// # Errors
    ///
    /// Returns an error for invalid new text, replacing a picture, competing
    /// header/footer collections, a malformed stream or a missing worksheet.
    pub fn set_header_footer_settings(
        &mut self,
        sheet: usize,
        change: &HeaderFooterSettings<'_>,
    ) -> Result<()> {
        self.set_print(sheet, None, change)
    }

    fn set_print(
        &mut self,
        sheet: usize,
        landscape: Option<bool>,
        change: &HeaderFooterSettings<'_>,
    ) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        if let Some(bytes) = edited(
            self.staged.blob(&uri)?,
            self.staged.raw_limits(),
            landscape,
            change,
        )? {
            self.staged.replace_worksheet(&uri, bytes)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn worksheet(sections: &HeaderFooter, duplicate: bool) -> Vec<u8> {
        let limits = Limits::DEFAULT;
        let mut data = Vec::new();
        let mut writer = Encoder::new(&mut data, limits);
        for k in [
            kind::BEGIN_SHEET,
            kind::BEGIN_SHEET_DATA,
            kind::END_SHEET_DATA,
        ] {
            writer.write_record(k, &[]).unwrap();
        }
        let mut payload = vec![0; 38];
        payload[32] = 0x58;
        payload[34..].copy_from_slice(&u32::MAX.to_le_bytes());
        writer.write_record(kind::PAGE_SETUP, &payload).unwrap();
        let sections = sections.encode(limits).unwrap();
        data.extend(&sections);
        if duplicate {
            data.extend(&sections);
        }
        Encoder::new(&mut data, limits)
            .write_record(kind::END_SHEET, &[])
            .unwrap();
        data
    }

    #[test]
    fn preserves_alternate_strings_and_unrelated_flags() {
        let limits = Limits::DEFAULT;
        let sections = HeaderFooter {
            flags: 0x0f,
            values: [
                None,
                Some("odd".into()),
                Some("even".into()),
                None,
                Some("title".into()),
                Some(String::new()),
            ],
        };
        let change = HeaderFooterSettings {
            odd_header: Some("&CCheck"),
            ..Default::default()
        };
        let input = worksheet(&sections, false);
        let result = edited(&input, limits, Some(true), &change)
            .unwrap()
            .unwrap();
        let setup = Records::new(&result, limits).nth(3).unwrap().unwrap();
        assert_eq!(setup.payload()[32], 0x1a);
        let layout = SheetLayout::scan_with_limits(&result, limits).unwrap();
        let span = one(&layout, kind::BEGIN_HEADER_FOOTER)
            .unwrap()
            .unwrap()
            .span
            .clone();
        let after = HeaderFooter::parse(&result[span], limits).unwrap();
        assert_eq!(after.flags, sections.flags);
        assert_eq!(after.values[1..], sections.values[1..]);
        assert!(
            edited(&result, limits, Some(true), &change)
                .unwrap()
                .is_none()
        );
        assert!(edited(&worksheet(&sections, true), limits, Some(true), &change).is_err());
    }
}
