//! Typed page setup edits of an existing worksheet stream.

use super::print::one;
use super::{Edit, Encoder, Error, Limits, Rank, Records, Result, SheetLayout, kind};
use crate::page_setup::{PageSetup, parse_page_setup, read_layout};
use crate::part_edit::{record_with_limits, splice};
use crate::raw::Kind;
use std::ops::Range;

// [MS-XLSB] 2.4.711 BrtPrintOptions: fHCenter, fVCenter, fPrintHeaders and
// fPrintGrid; the remaining bits are kept.
const PRINT_FLAGS: u16 = 0x000F;
// [MS-XLSB] 2.4.722 BrtPageSetup: fLandscape and fNoOrient in the flags at
// byte 32.
const ORIENTATION_FLAGS: u8 = 0x42;
const PAGE_FLAGS_AT: usize = 32;

type Splice = (Range<usize>, Vec<u8>);

fn payload_of(record: &[u8], limits: Limits) -> Result<&[u8]> {
    Ok(Records::new(record, limits)
        .next()
        .transpose()?
        .ok_or(Error::InvalidFormat("missing worksheet print record"))?
        .payload())
}

/// The records `setup` would author, keyed by kind; validates its domain.
fn fresh(setup: &PageSetup, limits: Limits) -> Result<Vec<(Kind, Vec<u8>)>> {
    let mut bytes = Vec::new();
    setup.write(&mut Encoder::new(&mut bytes, limits))?;
    Records::new(&bytes, limits)
        .map(|record| {
            let record = record?;
            Ok((record.kind(), record.payload().to_vec()))
        })
        .collect()
}

fn fresh_payload(records: &[(Kind, Vec<u8>)], wanted: Kind) -> Option<&[u8]> {
    records
        .iter()
        .find(|(k, _)| *k == wanted)
        .map(|(_, payload)| payload.as_slice())
}

fn print_options(
    bytes: &[u8],
    layout: &SheetLayout,
    limits: Limits,
    setup: &PageSetup,
    edits: &mut Vec<Splice>,
) -> Result<()> {
    let mut wanted = 0u16;
    for (on, bit) in [
        (setup.center_horizontally, 0x0001),
        (setup.center_vertically, 0x0002),
        (setup.print_headings, 0x0004),
        (setup.print_gridlines, 0x0008),
    ] {
        if on {
            wanted |= bit;
        }
    }
    if let Some(unit) = one(layout, kind::PRINT_OPTIONS)? {
        let old = payload_of(&bytes[unit.span.clone()], limits)?;
        let &[low, high] = old else {
            return Err(Error::InvalidLength {
                expected: 2,
                found: old.len(),
            });
        };
        let old = u16::from_le_bytes([low, high]);
        let new = (old & !PRINT_FLAGS) | wanted;
        if new != old {
            let record = record_with_limits(kind::PRINT_OPTIONS, &new.to_le_bytes(), limits)?;
            edits.push((unit.span.clone(), record));
        }
    } else if wanted != 0 {
        let at = layout.insertion(Rank::PrintOptions);
        let record = record_with_limits(kind::PRINT_OPTIONS, &wanted.to_le_bytes(), limits)?;
        edits.push((at..at, record));
    }
    Ok(())
}

fn margins(
    bytes: &[u8],
    layout: &SheetLayout,
    limits: Limits,
    setup: &PageSetup,
    authored: &[(Kind, Vec<u8>)],
    edits: &mut Vec<Splice>,
) -> Result<()> {
    let stored = one(layout, kind::MARGINS)?;
    let (Some(wanted), Some(payload)) = (setup.margins, fresh_payload(authored, kind::MARGINS))
    else {
        return Ok(());
    };
    let record = record_with_limits(kind::MARGINS, payload, limits)?;
    if let Some(unit) = stored {
        let old = payload_of(&bytes[unit.span.clone()], limits)?;
        if crate::page_setup::parse_margins(old)? != wanted {
            edits.push((unit.span.clone(), record));
        }
    } else {
        let at = layout.insertion(Rank::Margins);
        edits.push((at..at, record));
    }
    Ok(())
}

fn page(
    bytes: &[u8],
    layout: &SheetLayout,
    limits: Limits,
    setup: &PageSetup,
    authored: &[(Kind, Vec<u8>)],
    edits: &mut Vec<Splice>,
) -> Result<()> {
    let Some(unit) = one(layout, kind::PAGE_SETUP)? else {
        let assigned = setup.paper_size.is_some()
            || setup.scale.is_some()
            || setup.landscape.is_some()
            || setup.fit_width.is_some()
            || setup.fit_height.is_some();
        if assigned && let Some(payload) = fresh_payload(authored, kind::PAGE_SETUP) {
            let at = layout.insertion(Rank::PageSetup);
            edits.push((
                at..at,
                record_with_limits(kind::PAGE_SETUP, payload, limits)?,
            ));
        }
        return Ok(());
    };
    let old = payload_of(&bytes[unit.span.clone()], limits)?;
    parse_page_setup(old)?;
    // Patch only the assigned fields so printer data, copies, the starting
    // page and the other flags keep their stored bytes.
    let mut payload = old.to_vec();
    for (value, at) in [
        (setup.paper_size, 0),
        (setup.scale, 4),
        (setup.fit_width, 24),
        (setup.fit_height, 28),
    ] {
        if let Some(value) = value {
            payload[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
    }
    if let Some(landscape) = setup.landscape {
        let flags = payload[PAGE_FLAGS_AT];
        payload[PAGE_FLAGS_AT] = (flags & !ORIENTATION_FLAGS) | (u8::from(landscape) << 1);
    }
    if payload != old {
        edits.push((
            unit.span.clone(),
            record_with_limits(kind::PAGE_SETUP, &payload, limits)?,
        ));
    }
    Ok(())
}

// [MS-XLSB] 2.4.825 BrtWsProp: fFitToPage is bit 8 of the leading flags.
// The WORKSHEET grammar allows one BrtWsProp, before the cell table.
fn fit_to_page(bytes: &[u8], limits: Limits, on: bool, edits: &mut Vec<Splice>) -> Result<()> {
    let mut records = Records::new(bytes, limits);
    let mut start = None;
    let mut cells = false;
    let mut found = false;
    while let Some(record) = records.next() {
        let record = record?;
        let span = record.offset()..records.offset();
        match record.kind() {
            kind::BEGIN_SHEET => start = Some(span.end),
            kind::BEGIN_SHEET_DATA => cells = true,
            kind::WS_PROP if found || cells => {
                return Err(Error::InvalidFormat(
                    "duplicate or misplaced worksheet properties",
                ));
            },
            kind::WS_PROP => {
                found = true;
                let mut payload = record.payload().to_vec();
                let found = payload.len();
                let flags = payload
                    .get_mut(1)
                    .ok_or(Error::InvalidLength { expected: 2, found })?;
                let new = (*flags & !1) | u8::from(on);
                if new != *flags {
                    *flags = new;
                    edits.push((span, record_with_limits(kind::WS_PROP, &payload, limits)?));
                }
            },
            _ => {},
        }
    }
    if on && !found {
        let at = start.ok_or(Error::InvalidFormat("worksheet has no start record"))?;
        let mut sheet = crate::builder::Worksheet::new("");
        sheet.set_page_setup(PageSetup {
            fit_to_page: true,
            ..PageSetup::default()
        });
        let mut record = Vec::new();
        sheet.write_ws_properties(&mut Encoder::new(&mut record, limits))?;
        edits.push((at..at, record));
    }
    Ok(())
}

/// Whether a re-read setup holds every assignment of `setup`.
fn applied(after: &PageSetup, setup: &PageSetup) -> bool {
    let fit = |wanted: Option<u32>, found: Option<u32>| {
        !setup.fit_to_page || wanted.is_none_or(|v| found == Some(v))
    };
    setup.paper_size.is_none_or(|v| after.paper_size == Some(v))
        && setup
            .scale
            .is_none_or(|v| after.scale == (v != 0).then_some(v))
        && setup.landscape.is_none_or(|v| after.landscape == Some(v))
        && setup.margins.is_none_or(|v| after.margins == Some(v))
        && fit(setup.fit_width, after.fit_width)
        && fit(setup.fit_height, after.fit_height)
        && after.fit_to_page == setup.fit_to_page
        && after.center_horizontally == setup.center_horizontally
        && after.center_vertically == setup.center_vertically
        && after.print_gridlines == setup.print_gridlines
        && after.print_headings == setup.print_headings
}

pub(super) fn edited(bytes: &[u8], limits: Limits, setup: &PageSetup) -> Result<Option<Vec<u8>>> {
    let authored = fresh(setup, limits)?;
    let layout = SheetLayout::scan_with_limits(bytes, limits)?;
    // A compatibility branch with its own page records would compete with
    // the direct ones; alternate headers and footers are not edited here.
    for wanted in [kind::PRINT_OPTIONS, kind::MARGINS, kind::PAGE_SETUP] {
        if layout.alternate_contains(bytes, limits, wanted)? {
            return Err(Error::UnsupportedFeature(
                "alternate worksheet page settings",
            ));
        }
    }
    let mut edits = Vec::new();
    fit_to_page(bytes, limits, setup.fit_to_page, &mut edits)?;
    print_options(bytes, &layout, limits, setup, &mut edits)?;
    margins(bytes, &layout, limits, setup, &authored, &mut edits)?;
    page(bytes, &layout, limits, setup, &authored, &mut edits)?;
    if edits.is_empty() {
        return Ok(None);
    }
    // Stable: records inserted at one position keep stream order.
    edits.sort_by_key(|(span, _)| span.start);
    if edits.windows(2).any(|pair| pair[0].0.end > pair[1].0.start) {
        return Err(Error::InvalidFormat(
            "out-of-order worksheet print settings",
        ));
    }
    let mut result = bytes.to_vec();
    for (span, replacement) in edits.into_iter().rev() {
        result = splice(&result, span, &replacement);
    }
    let layout = SheetLayout::scan_with_limits(&result, limits)?;
    let after = read_layout(&result, &layout, limits, true)?.unwrap_or_default();
    if !applied(&after.settings, setup) {
        return Err(Error::InvalidFormat("inconsistent worksheet page setup"));
    }
    Ok(Some(result))
}

impl Edit {
    /// Set a worksheet's typed page setup at its catalog position.
    ///
    /// Fields that are `None` keep their stored values, and the flags are
    /// always written, so a setup read from
    /// [`Features::page_setup`](crate::sheet::Features::page_setup) and
    /// changed in place edits only what changed. Printer data, copies, the
    /// starting page number and other worksheet records keep their bytes.
    ///
    /// Fit counts are stored even when `fit_to_page` is false, but reads
    /// report them only while it is true. A scale of `0` is stored as
    /// automatic and reads back as `None`.
    ///
    /// # Errors
    ///
    /// Returns an error for a value outside its BIFF12 domain, a missing or
    /// non-worksheet tab, duplicate, misplaced or malformed print records or
    /// worksheet properties, or page settings stored in a compatibility
    /// branch.
    pub fn set_page_setup(&mut self, sheet: usize, setup: &PageSetup) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        if let Some(bytes) = edited(self.staged.blob(&uri)?, self.staged.raw_limits(), setup)? {
            self.staged.replace_worksheet(&uri, bytes)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sheet(properties: bool) -> Vec<u8> {
        let mut data = Vec::new();
        let mut writer = Encoder::new(&mut data, Limits::DEFAULT);
        writer.write_record(kind::BEGIN_SHEET, &[]).unwrap();
        if properties {
            writer
                .write_record(kind::WS_PROP, &[0xC9, 0x04, 0x02])
                .unwrap();
        }
        for k in [
            kind::BEGIN_SHEET_DATA,
            kind::END_SHEET_DATA,
            kind::END_SHEET,
        ] {
            writer.write_record(k, &[]).unwrap();
        }
        data
    }

    fn kinds(bytes: &[u8]) -> Vec<Kind> {
        Records::new(bytes, Limits::DEFAULT)
            .map(|record| record.unwrap().kind())
            .collect()
    }

    #[test]
    fn fit_to_page_sets_or_adds_the_worksheet_property() {
        let setup = PageSetup {
            fit_to_page: true,
            fit_width: Some(2),
            fit_height: Some(3),
            ..PageSetup::default()
        };
        for properties in [true, false] {
            let input = sheet(properties);
            let output = edited(&input, Limits::DEFAULT, &setup).unwrap().unwrap();
            assert_eq!(
                kinds(&output)[..2],
                [kind::BEGIN_SHEET, kind::WS_PROP],
                "{properties}"
            );
            let layout = SheetLayout::scan_with_limits(&output, Limits::DEFAULT).unwrap();
            let read = read_layout(&output, &layout, Limits::DEFAULT, true)
                .unwrap()
                .unwrap()
                .settings;
            assert_eq!(read.fit_width, Some(2));
            assert_eq!(read.fit_height, Some(3));
            assert!(read.fit_to_page);
            assert!(edited(&output, Limits::DEFAULT, &read).unwrap().is_none());
        }
        // Clearing the flag on a stream without properties adds nothing.
        assert!(
            edited(&sheet(false), Limits::DEFAULT, &PageSetup::default())
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn truncated_worksheet_properties_are_a_typed_error() {
        let mut data = Vec::new();
        let mut writer = Encoder::new(&mut data, Limits::DEFAULT);
        writer.write_record(kind::BEGIN_SHEET, &[]).unwrap();
        writer.write_record(kind::WS_PROP, &[0xC9]).unwrap();
        for k in [
            kind::BEGIN_SHEET_DATA,
            kind::END_SHEET_DATA,
            kind::END_SHEET,
        ] {
            writer.write_record(k, &[]).unwrap();
        }
        assert!(matches!(
            edited(&data, Limits::DEFAULT, &PageSetup::default()),
            Err(Error::InvalidLength { found: 1, .. })
        ));
        let mut twice = sheet(true);
        let end = twice.len() - 3;
        let mut extra = Vec::new();
        Encoder::new(&mut extra, Limits::DEFAULT)
            .write_record(kind::WS_PROP, &[0xC9, 0x04, 0x02])
            .unwrap();
        twice.splice(end..end, extra);
        // Misplaced after the cell table, then duplicated before it.
        let mut before = Vec::new();
        let mut writer = Encoder::new(&mut before, Limits::DEFAULT);
        writer.write_record(kind::BEGIN_SHEET, &[]).unwrap();
        for _ in 0..2 {
            writer
                .write_record(kind::WS_PROP, &[0xC9, 0x04, 0x02])
                .unwrap();
        }
        for k in [
            kind::BEGIN_SHEET_DATA,
            kind::END_SHEET_DATA,
            kind::END_SHEET,
        ] {
            writer.write_record(k, &[]).unwrap();
        }
        for stream in [twice, before] {
            assert_eq!(
                kinds(&stream)
                    .iter()
                    .filter(|k| **k == kind::WS_PROP)
                    .count(),
                2
            );
            assert!(matches!(
                edited(&stream, Limits::DEFAULT, &PageSetup::default()),
                Err(Error::InvalidFormat(_))
            ));
        }
    }
}
