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

// [MS-XLSB] 2.4.90. Preserve all flags and unselected strings, including
// the distinction between a null and a zero-length string.
/// Raw BIFF12 print strings and their layout flags.
#[derive(Clone, Debug)]
pub struct HeaderFooter {
    flags: u16,
    values: [Option<String>; 6],
}

impl HeaderFooter {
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
        self.flags & 3 != 0
            || (self.flags & 12 != 12
                && (self.odd_header().is_some() || self.odd_footer().is_some()))
    }

    pub(crate) fn repeating(header: Option<&str>, footer: Option<&str>) -> Result<Self> {
        if !header.into_iter().chain(footer).all(Settings::valid_text) {
            return Err(Error::InvalidFormat("invalid Excel header or footer"));
        }
        Ok(Self {
            flags: 12,
            values: [
                header.map(str::to_owned),
                footer.map(str::to_owned),
                None,
                None,
                None,
                None,
            ],
        })
    }

    fn parse(bytes: &[u8], limits: Limits) -> Result<Self> {
        let mut records = Records::new(bytes, limits);
        let bad = || Error::InvalidFormat("invalid worksheet header/footer collection");
        let begin = records.next().transpose()?.ok_or_else(bad)?;
        let end = records.next().transpose()?.ok_or_else(bad)?;
        // Two flag bytes and six length-prefixed UTF-16 strings.
        if begin.payload().len() > 2 + 6 * (4 + 2 * 255)
            || begin.kind() != kind::BEGIN_HEADER_FOOTER
            || end.kind() != kind::END_HEADER_FOOTER
            || !end.payload().is_empty()
            || records.next().transpose()?.is_some()
        {
            return Err(bad());
        }
        let mut cursor = Cursor::new(begin.payload(), "BrtBeginHeaderFooter", limits);
        let flags = cursor.read_u16()?;
        let mut values: [Option<String>; 6] = Default::default();
        for section in &mut values {
            *section = cursor.read_nullable_wide_string()?;
            if section
                .as_deref()
                .is_some_and(|s| s.encode_utf16().count() > 255)
            {
                return Err(bad());
            }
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
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    let mut settings = Settings::default();
    if let Some(unit) = one(&layout, kind::PAGE_SETUP)? {
        let payload = page_payload(&bytes[unit.span.clone()], limits)?;
        settings.landscape = crate::page_setup::parse_page_setup(payload)?
            .settings
            .landscape;
    }
    if let Some(sections) = sections(bytes, &layout, limits)? {
        let [header, footer, ..] = sections.values;
        settings.header = header.filter(|s| !s.is_empty());
        settings.footer = footer.filter(|s| !s.is_empty());
    }
    Ok(settings)
}

fn edited(bytes: &[u8], limits: Limits, change: &Settings) -> Result<Option<Vec<u8>>> {
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    if alternate(bytes, &layout, limits)? != (false, false) {
        return Err(Error::UnsupportedFeature(
            "alternate worksheet print settings",
        ));
    }
    let mut edits = Vec::new();
    if let Some(landscape) = change.landscape {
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
                ..Default::default()
            }
            .write(&mut Encoder::new(&mut out, limits))?;
            let at = layout.insertion(Rank::PageSetup);
            edits.push((at..at, out));
        }
    }
    if change.header.is_some() || change.footer.is_some() {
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
                    flags: 0x0c,
                    values: Default::default(),
                },
            )
        };
        let mut changed = false;
        for (slot, value) in sections
            .values
            .iter_mut()
            .zip([&change.header, &change.footer])
        {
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
            *slot = (!text.is_empty()).then(|| text.clone());
            changed = true;
        }
        if changed {
            edits.push((span, sections.encode(limits)?));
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
    let after = read(&result, limits)?;
    if !after.matches_update(change) {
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
        let uri = self.staged.worksheet(sheet)?;
        if let Some(bytes) = edited(self.staged.blob(&uri)?, self.staged.raw_limits(), change)? {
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
        let mut change = Settings::default();
        change.landscape = Some(true);
        change.header = Some("&CCheck".into());
        let input = worksheet(&sections, false);
        let result = edited(&input, limits, &change).unwrap().unwrap();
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
        assert!(edited(&result, limits, &change).unwrap().is_none());
        assert!(edited(&worksheet(&sections, true), limits, &change).is_err());
    }
}
