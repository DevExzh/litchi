//! Typed worksheet page and print settings for BIFF12 worksheets.

use crate::package::error::{Error, Result};
use crate::part_edit::SheetLayout;
use crate::raw::{Cursor, Encoder, Kind, Limits, Records, kind};
use std::io::Write;
use std::ops::Range;

/// Worksheet page margins, in inches.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Margins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

/// Typed page and print settings supported by an ordinary XLSB worksheet.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct PageSetup {
    pub paper_size: Option<u32>,
    pub scale: Option<u32>,
    pub fit_width: Option<u32>,
    pub fit_height: Option<u32>,
    pub landscape: Option<bool>,
    pub margins: Option<Margins>,
    pub center_horizontally: bool,
    pub center_vertically: bool,
    pub print_gridlines: bool,
    pub print_headings: bool,
    pub fit_to_page: bool,
}

const PAGE_SETUP_BYTES: usize = 38;
const USE_FIRST_PAGE: u16 = 0x0080;

#[derive(Default)]
pub(crate) struct ParsedSetup {
    pub(crate) settings: PageSetup,
    pub(crate) starting_page_number: Option<i32>,
}

fn record_payload<'a>(
    data: &'a [u8],
    span: Range<usize>,
    wanted: Kind,
    limits: Limits,
) -> Result<Option<&'a [u8]>> {
    let bytes = data.get(span).ok_or(Error::InvalidFormat(
        "worksheet record span is outside the part",
    ))?;
    let mut records = Records::new(bytes, limits);
    let Some(record) = records.next() else {
        return Ok(None);
    };
    let record = record?;
    if record.kind() != wanted {
        return Ok(None);
    }
    Ok(Some(record.payload()))
}

pub(crate) fn parse_margins(payload: &[u8]) -> Result<Margins> {
    if payload.len() != 48 {
        return Err(Error::InvalidLength {
            expected: 48,
            found: payload.len(),
        });
    }
    let mut cursor = Cursor::new(payload, "BrtMargins", Limits::DEFAULT);
    Ok(Margins {
        left: cursor.read_f64()?,
        right: cursor.read_f64()?,
        top: cursor.read_f64()?,
        bottom: cursor.read_f64()?,
        header: cursor.read_f64()?,
        footer: cursor.read_f64()?,
    })
}

pub(crate) fn parse_page_setup(payload: &[u8]) -> Result<ParsedSetup> {
    if payload.len() < PAGE_SETUP_BYTES {
        return Err(Error::InvalidLength {
            expected: PAGE_SETUP_BYTES,
            found: payload.len(),
        });
    }
    let mut cursor = Cursor::new(payload, "BrtPageSetup", Limits::DEFAULT);
    let paper_size = cursor.read_u32()?;
    let scale = cursor.read_u32()?;
    let _horizontal_dpi = cursor.read_u32()?;
    let _vertical_dpi = cursor.read_u32()?;
    let _copies = cursor.read_u32()?;
    let first_page_number = cursor.read_i32()?;
    let fit_width = cursor.read_u32()?;
    let fit_height = cursor.read_u32()?;
    let flags = cursor.read_u16()?;
    let relation_units = cursor.read_u32()?;
    if relation_units != u32::MAX {
        let units = usize::try_from(relation_units).map_err(|error| {
            let _ = error;
            Error::InvalidLength {
                expected: usize::MAX,
                found: usize::MAX,
            }
        })?;
        let bytes = units.checked_mul(2).ok_or(Error::InvalidLength {
            expected: usize::MAX,
            found: units,
        })?;
        cursor.skip(bytes)?;
    }
    Ok(ParsedSetup {
        starting_page_number: (flags & USE_FIRST_PAGE != 0).then_some(first_page_number),
        settings: PageSetup {
            paper_size: Some(paper_size),
            scale: (scale != 0).then_some(scale),
            fit_width: Some(fit_width),
            fit_height: Some(fit_height),
            landscape: (flags & (1 << 6) == 0).then_some(flags & (1 << 1) != 0),
            fit_to_page: false,
            ..PageSetup::default()
        },
    })
}

/// Read the supported page and print settings from a scanned worksheet part.
pub(crate) fn read_layout(
    data: &[u8],
    layout: &SheetLayout,
    limits: Limits,
    select: bool,
) -> Result<Option<ParsedSetup>> {
    if !select {
        return Ok(None);
    }
    let mut setup = None;
    let mut margins = None;
    let mut print_options = None;
    for unit in &layout.units {
        match unit.kind {
            kind::MARGINS => {
                margins = record_payload(data, unit.span.clone(), kind::MARGINS, limits)?
                    .map(parse_margins)
                    .transpose()?;
            },
            kind::PRINT_OPTIONS => {
                if let Some(payload) =
                    record_payload(data, unit.span.clone(), kind::PRINT_OPTIONS, limits)?
                {
                    if payload.len() != 2 {
                        return Err(Error::InvalidLength {
                            expected: 2,
                            found: payload.len(),
                        });
                    }
                    print_options = Some(u16::from_le_bytes([payload[0], payload[1]]));
                }
            },
            kind::PAGE_SETUP => {
                setup = record_payload(data, unit.span.clone(), kind::PAGE_SETUP, limits)?
                    .map(parse_page_setup)
                    .transpose()?;
            },
            _ => {},
        }
    }
    let fit_to_page = fit_to_page_flag(data, limits)?;
    if setup.is_none() && margins.is_none() && print_options.is_none() && fit_to_page != Some(true)
    {
        return Ok(None);
    }
    let mut parsed = setup.unwrap_or_default();
    let setup = &mut parsed.settings;
    setup.margins = margins;
    setup.fit_to_page = fit_to_page.unwrap_or(false);
    if !setup.fit_to_page {
        setup.fit_width = None;
        setup.fit_height = None;
    }
    if let Some(flags) = print_options {
        setup.center_horizontally = flags & 0x0001 != 0;
        setup.center_vertically = flags & 0x0002 != 0;
        setup.print_headings = flags & 0x0004 != 0;
        setup.print_gridlines = flags & 0x0008 != 0;
    }
    Ok(Some(parsed))
}

fn fit_to_page_flag(data: &[u8], limits: Limits) -> Result<Option<bool>> {
    for record in Records::new(data, limits) {
        let record = record?;
        if record.kind() == kind::WS_PROP {
            if record.payload().len() < 2 {
                return Err(Error::InvalidLength {
                    expected: 2,
                    found: record.payload().len(),
                });
            }
            return Ok(Some(record.payload()[1] & 1 != 0));
        }
    }
    Ok(None)
}

impl PageSetup {
    pub(crate) fn write<W: Write>(&self, writer: &mut Encoder<W>) -> Result<()> {
        self.write_with_first_page(writer, None)
    }

    pub(crate) fn write_with_first_page<W: Write>(
        &self,
        writer: &mut Encoder<W>,
        first_page: Option<litchi_sheet::print::PageNumber>,
    ) -> Result<()> {
        if let Some(paper_size) = self.paper_size
            && paper_size >= 2_147_483_647
        {
            return Err(Error::InvalidFormat(
                "worksheet paper size is outside the BIFF12 domain",
            ));
        }
        if let Some(scale) = self.scale
            && scale != 0
            && !(10..=400).contains(&scale)
        {
            return Err(Error::InvalidFormat(
                "worksheet print scale is outside the BIFF12 domain",
            ));
        }
        for value in [self.fit_width, self.fit_height].into_iter().flatten() {
            if value > 32_767 {
                return Err(Error::InvalidFormat(
                    "worksheet fit-to-page count is outside the BIFF12 domain",
                ));
            }
        }
        if let Some(margins) = self.margins {
            for value in [
                margins.left,
                margins.right,
                margins.top,
                margins.bottom,
                margins.header,
                margins.footer,
            ] {
                if !value.is_finite() || !(0.0..49.0).contains(&value) {
                    return Err(Error::InvalidFormat(
                        "worksheet page margin is outside the BIFF12 domain",
                    ));
                }
            }
            let mut payload = Vec::with_capacity(48);
            let mut encoder = Encoder::new(&mut payload, writer.limits());
            for value in [
                margins.left,
                margins.right,
                margins.top,
                margins.bottom,
                margins.header,
                margins.footer,
            ] {
                encoder.write_f64(value)?;
            }
            writer.write_record(kind::MARGINS, &payload)?;
        }
        let mut print_flags = 0u16;
        if self.center_horizontally {
            print_flags |= 0x0001;
        }
        if self.center_vertically {
            print_flags |= 0x0002;
        }
        if self.print_gridlines {
            print_flags |= 0x0008;
        }
        if self.print_headings {
            print_flags |= 0x0004;
        }
        if print_flags != 0 {
            writer.write_record(kind::PRINT_OPTIONS, &print_flags.to_le_bytes())?;
        }
        let mut payload = Vec::with_capacity(PAGE_SETUP_BYTES);
        let mut encoder = Encoder::new(&mut payload, writer.limits());
        encoder.write_u32(self.paper_size.unwrap_or(1))?;
        encoder.write_u32(self.scale.unwrap_or(100))?;
        encoder.write_u32(0)?;
        encoder.write_u32(0)?;
        encoder.write_u32(0)?;
        encoder.write_i32(first_page.map_or(0, |number| i32::from(number.get())))?;
        let fit_width = if self.fit_to_page {
            self.fit_width.unwrap_or(1)
        } else {
            self.fit_width.unwrap_or(0)
        };
        let fit_height = if self.fit_to_page {
            self.fit_height.unwrap_or(1)
        } else {
            self.fit_height.unwrap_or(0)
        };
        encoder.write_u32(fit_width)?;
        encoder.write_u32(fit_height)?;
        let mut flags = match self.landscape {
            Some(landscape) => u16::from(landscape) << 1,
            None => 1 << 6,
        };
        if first_page.is_some() {
            flags |= USE_FIRST_PAGE;
        }
        encoder.write_u16(flags)?;
        encoder.write_u32(u32::MAX)?;
        writer.write_record(kind::PAGE_SETUP, &payload)?;
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_native_page_setup_fields() {
        let payload =
            hex("0100000050000000000000000000000001000000030000000100000001000000a301ffffffff");
        let parsed = parse_page_setup(&payload).unwrap();
        assert_eq!(parsed.starting_page_number, Some(3));
        let setup = parsed.settings;
        assert_eq!(setup.paper_size, Some(1));
        assert_eq!(setup.scale, Some(80));
        assert_eq!(setup.landscape, Some(true));
        assert!(!setup.fit_to_page);
    }

    #[test]
    fn writes_checked_page_setup_records() {
        let mut bytes = Vec::new();
        let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
        PageSetup {
            paper_size: Some(9),
            scale: Some(80),
            landscape: Some(true),
            margins: Some(Margins {
                left: 0.7,
                right: 0.7,
                top: 0.5,
                bottom: 0.5,
                header: 0.3,
                footer: 0.3,
            }),
            print_gridlines: true,
            print_headings: true,
            ..PageSetup::default()
        }
        .write(&mut writer)
        .unwrap();
        let records: Vec<_> = Records::new(&bytes, Limits::DEFAULT)
            .map(|record| record.unwrap())
            .collect();
        assert_eq!(
            records
                .iter()
                .map(|record| record.kind())
                .collect::<Vec<_>>(),
            [kind::MARGINS, kind::PRINT_OPTIONS, kind::PAGE_SETUP,]
        );
        assert_eq!(records[1].payload(), &[0x0C, 0x00]);
        assert_eq!(records[2].payload().len(), PAGE_SETUP_BYTES);
    }

    #[test]
    fn fit_to_page_uses_the_ws_property_flag() {
        let mut bytes = Vec::new();
        let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
        writer
            .write_record(kind::WS_PROP, &[0xC9, 0x05, 0x02])
            .unwrap();
        assert_eq!(
            fit_to_page_flag(&bytes, Limits::DEFAULT).unwrap(),
            Some(true)
        );
    }

    #[test]
    fn fit_to_page_retains_zero_axes_and_standalone_property() {
        let mut bytes = Vec::new();
        let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
        writer.write_record(kind::BEGIN_SHEET, &[]).unwrap();
        writer
            .write_record(kind::WS_PROP, &[0xC9, 0x05, 0x02])
            .unwrap();
        writer.write_record(kind::BEGIN_SHEET_DATA, &[]).unwrap();
        writer.write_record(kind::END_SHEET_DATA, &[]).unwrap();
        PageSetup {
            fit_to_page: true,
            fit_width: Some(0),
            fit_height: Some(0),
            ..PageSetup::default()
        }
        .write(&mut writer)
        .unwrap();
        writer.write_record(kind::END_SHEET, &[]).unwrap();
        let layout = SheetLayout::scan_with_limits(&bytes, Limits::DEFAULT).unwrap();
        let setup = read_layout(&bytes, &layout, Limits::DEFAULT, true)
            .unwrap()
            .unwrap()
            .settings;
        assert!(setup.fit_to_page);
        assert_eq!(setup.fit_width, Some(0));
        assert_eq!(setup.fit_height, Some(0));

        let mut standalone = Vec::new();
        let mut writer = Encoder::new(&mut standalone, Limits::DEFAULT);
        writer.write_record(kind::BEGIN_SHEET, &[]).unwrap();
        writer
            .write_record(kind::WS_PROP, &[0xC9, 0x05, 0x02])
            .unwrap();
        writer.write_record(kind::BEGIN_SHEET_DATA, &[]).unwrap();
        writer.write_record(kind::END_SHEET_DATA, &[]).unwrap();
        writer.write_record(kind::END_SHEET, &[]).unwrap();
        let layout = SheetLayout::scan_with_limits(&standalone, Limits::DEFAULT).unwrap();
        let setup = read_layout(&standalone, &layout, Limits::DEFAULT, true)
            .unwrap()
            .unwrap()
            .settings;
        assert!(setup.fit_to_page);
    }

    #[test]
    fn authored_page_setup_rejects_out_of_domain_values() {
        let mut bytes = Vec::new();
        let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
        assert!(
            PageSetup {
                scale: Some(1),
                ..PageSetup::default()
            }
            .write(&mut writer)
            .is_err()
        );
        assert!(
            PageSetup {
                fit_width: Some(32_768),
                ..PageSetup::default()
            }
            .write(&mut writer)
            .is_err()
        );
        assert!(
            PageSetup {
                margins: Some(Margins {
                    left: 49.0,
                    right: 0.0,
                    top: 0.0,
                    bottom: 0.0,
                    header: 0.0,
                    footer: 0.0,
                }),
                ..PageSetup::default()
            }
            .write(&mut writer)
            .is_err()
        );
    }

    fn hex(value: &str) -> Vec<u8> {
        value
            .as_bytes()
            .chunks_exact(2)
            .map(|chunk| u8::from_str_radix(std::str::from_utf8(chunk).unwrap(), 16).unwrap())
            .collect()
    }
}
