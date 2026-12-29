//! BIFF8 worksheet print and page setup records.

use super::number_format::{COMPRESSED_CHAR_BYTES, UTF16_CHAR_BYTES, XL_UNICODE_STRING_HIGH_BYTE};
use crate::error::{Error, Result};
use crate::leniency::{RecordRepairs, WorksheetDefect};

const HEADER_RECORD_TYPE: u16 = 0x0014;
const FOOTER_RECORD_TYPE: u16 = 0x0015;
const VERTICAL_PAGE_BREAKS_RECORD_TYPE: u16 = 0x001a;
const HORIZONTAL_PAGE_BREAKS_RECORD_TYPE: u16 = 0x001b;
const PRINT_HEADERS_RECORD_TYPE: u16 = 0x002a;
const PRINT_GRIDLINES_RECORD_TYPE: u16 = 0x002b;
const LEFT_MARGIN_RECORD_TYPE: u16 = 0x0026;
const RIGHT_MARGIN_RECORD_TYPE: u16 = 0x0027;
const TOP_MARGIN_RECORD_TYPE: u16 = 0x0028;
const BOTTOM_MARGIN_RECORD_TYPE: u16 = 0x0029;
const PLS_RECORD_TYPE: u16 = 0x004d;
const CONTINUE_RECORD_TYPE: u16 = 0x003c;
const HCENTER_RECORD_TYPE: u16 = 0x0083;
const VCENTER_RECORD_TYPE: u16 = 0x0084;
const SETUP_RECORD_TYPE: u16 = 0x00a1;
mod header_footer;
use header_footer::HEADER_FOOTER_FIXED_LEN;
pub use header_footer::HeaderFooter;
pub(crate) const HEADER_FOOTER_RECORD_TYPE: u16 = 0x089c;
use super::custom_view::{
    USER_S_VIEW_BEGIN_RECORD_TYPE as USER_SVIEW_BEGIN_RECORD_TYPE,
    USER_S_VIEW_END_RECORD_TYPE as USER_SVIEW_END_RECORD_TYPE,
};

fn invalid(record_type: u16, message: impl Into<String>) -> Error {
    Error::InvalidRecord {
        record_type,
        message: message.into(),
    }
}

fn read_u16(data: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([data[offset], data[offset + 1]])
}

fn read_f64(data: &[u8], offset: usize) -> f64 {
    f64::from_le_bytes(data[offset..offset + 8].try_into().unwrap())
}

/// Order in which a multi-page worksheet is printed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PrintOrder {
    DownThenOver,
    OverThenDown,
}

/// Explicit paper orientation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PrintOrientation {
    Landscape,
    Portrait,
}

/// Representation used for cell errors when printing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PrintErrors {
    Displayed,
    Blank,
    Dashes,
    NotAvailable,
}

/// How cell comments are printed.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PrintComments {
    None,
    AsDisplayed,
    AtEnd,
}

/// One explicit page break and the inclusive perpendicular page span.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct PageBreak {
    position: u16,
    range_start: u16,
    range_end: u16,
}

impl PageBreak {
    /// First row below a horizontal break, or first column right of a vertical break.
    #[must_use]
    pub const fn position(&self) -> u16 {
        self.position
    }
    #[must_use]
    pub const fn range_start(&self) -> u16 {
        self.range_start
    }
    #[must_use]
    pub const fn range_end(&self) -> u16 {
        self.range_end
    }
}

/// Fixed `SETUP` print configuration.
#[derive(Debug, Clone, PartialEq)]
pub struct PrintSetup {
    printer_settings_available: bool,
    paper_size: Option<u16>,
    scale_percent: Option<u16>,
    starting_page_number: Option<i16>,
    fit_width_pages: u16,
    fit_height_pages: u16,
    print_order: PrintOrder,
    orientation: Option<PrintOrientation>,
    black_and_white: bool,
    draft_quality: bool,
    comments: PrintComments,
    errors: PrintErrors,
    horizontal_resolution_dpi: Option<u16>,
    vertical_resolution_dpi: Option<u16>,
    header_margin_inches: f64,
    footer_margin_inches: f64,
    copies: Option<u16>,
}

impl PrintSetup {
    #[must_use]
    pub fn printer_settings_available(&self) -> bool {
        self.printer_settings_available
    }
    #[must_use]
    pub fn paper_size(&self) -> Option<u16> {
        self.paper_size
    }
    #[must_use]
    pub fn scale_percent(&self) -> Option<u16> {
        self.scale_percent
    }
    #[must_use]
    pub fn starting_page_number(&self) -> Option<i16> {
        self.starting_page_number
    }
    #[must_use]
    pub fn fit_width_pages(&self) -> u16 {
        self.fit_width_pages
    }
    #[must_use]
    pub fn fit_height_pages(&self) -> u16 {
        self.fit_height_pages
    }
    #[must_use]
    pub fn print_order(&self) -> PrintOrder {
        self.print_order
    }
    #[must_use]
    pub fn orientation(&self) -> Option<PrintOrientation> {
        self.orientation
    }
    #[must_use]
    pub fn is_black_and_white(&self) -> bool {
        self.black_and_white
    }
    #[must_use]
    pub fn is_draft_quality(&self) -> bool {
        self.draft_quality
    }
    #[must_use]
    pub fn comments(&self) -> PrintComments {
        self.comments
    }
    #[must_use]
    pub fn errors(&self) -> PrintErrors {
        self.errors
    }
    #[must_use]
    pub fn horizontal_resolution_dpi(&self) -> Option<u16> {
        self.horizontal_resolution_dpi
    }
    #[must_use]
    pub fn vertical_resolution_dpi(&self) -> Option<u16> {
        self.vertical_resolution_dpi
    }
    #[must_use]
    pub fn header_margin_inches(&self) -> f64 {
        self.header_margin_inches
    }
    #[must_use]
    pub fn footer_margin_inches(&self) -> f64 {
        self.footer_margin_inches
    }
    #[must_use]
    pub fn copies(&self) -> Option<u16> {
        self.copies
    }
}

impl Default for PrintSetup {
    fn default() -> Self {
        Self {
            printer_settings_available: false,
            paper_size: None,
            scale_percent: None,
            starting_page_number: None,
            fit_width_pages: 0,
            fit_height_pages: 0,
            print_order: PrintOrder::DownThenOver,
            orientation: None,
            black_and_white: false,
            draft_quality: false,
            comments: PrintComments::None,
            errors: PrintErrors::Displayed,
            horizontal_resolution_dpi: None,
            vertical_resolution_dpi: None,
            header_margin_inches: 0.5,
            footer_margin_inches: 0.5,
            copies: None,
        }
    }
}

/// Print configuration associated with a worksheet.
#[derive(Debug, Clone, PartialEq)]
pub struct PageSetup {
    print_headers: bool,
    print_gridlines: bool,
    header: String,
    footer: String,
    horizontally_centered: bool,
    vertically_centered: bool,
    left_margin_inches: Option<f64>,
    right_margin_inches: Option<f64>,
    top_margin_inches: Option<f64>,
    bottom_margin_inches: Option<f64>,
    horizontal_page_breaks: Vec<PageBreak>,
    vertical_page_breaks: Vec<PageBreak>,
    printer_driver_data: Vec<Vec<u8>>,
    print_setup: PrintSetup,
    header_footer: Option<HeaderFooter>,
}

impl PageSetup {
    #[must_use]
    pub const fn print_headers(&self) -> bool {
        self.print_headers
    }
    #[must_use]
    pub const fn print_gridlines(&self) -> bool {
        self.print_gridlines
    }
    /// Raw header text, including `&L`, `&C`, `&R`, and formatting commands.
    #[must_use]
    pub fn header(&self) -> &str {
        &self.header
    }
    /// Raw footer text, including `&L`, `&C`, `&R`, and formatting commands.
    #[must_use]
    pub fn footer(&self) -> &str {
        &self.footer
    }
    #[must_use]
    pub fn is_horizontally_centered(&self) -> bool {
        self.horizontally_centered
    }
    #[must_use]
    pub fn is_vertically_centered(&self) -> bool {
        self.vertically_centered
    }
    #[must_use]
    pub fn left_margin_inches(&self) -> Option<f64> {
        self.left_margin_inches
    }
    #[must_use]
    pub fn right_margin_inches(&self) -> Option<f64> {
        self.right_margin_inches
    }
    #[must_use]
    pub fn top_margin_inches(&self) -> Option<f64> {
        self.top_margin_inches
    }
    #[must_use]
    pub fn bottom_margin_inches(&self) -> Option<f64> {
        self.bottom_margin_inches
    }
    #[must_use]
    pub fn horizontal_page_breaks(&self) -> &[PageBreak] {
        &self.horizontal_page_breaks
    }
    #[must_use]
    pub fn vertical_page_breaks(&self) -> &[PageBreak] {
        &self.vertical_page_breaks
    }
    /// Opaque DEVMODE payloads from `PLS`; these bytes are never executed.
    #[must_use]
    pub fn printer_driver_data(&self) -> &[Vec<u8>] {
        &self.printer_driver_data
    }
    #[must_use]
    pub fn print_setup(&self) -> &PrintSetup {
        &self.print_setup
    }
    /// Even-page and first-page header/footer text and display flags from the
    /// `HeaderFooter` record, when present.
    #[must_use]
    pub fn header_footer(&self) -> Option<&HeaderFooter> {
        self.header_footer.as_ref()
    }
}

/// Read a `Header` or `Footer` string, taking an empty string stored as its
/// two-byte count alone, without the XLUnicodeString option byte, as empty,
/// as LibreOffice reads it.
fn header_footer_text(
    data: &[u8],
    record_type: u16,
    repairs: &mut RecordRepairs<'_>,
) -> Result<String> {
    if data == [0, 0] {
        let defect = if record_type == FOOTER_RECORD_TYPE {
            WorksheetDefect::FooterEmptyString
        } else {
            WorksheetDefect::HeaderEmptyString
        };
        repairs.record(defect, 0);
        return Ok(String::new());
    }
    parse_header_footer(data, record_type)
}

pub(crate) fn parse_header_footer(data: &[u8], record_type: u16) -> Result<String> {
    if data.is_empty() {
        return Ok(String::new());
    }
    if data.len() < 3 {
        return Err(invalid(
            record_type,
            "header/footer string has a truncated XLUnicodeString header",
        ));
    }
    let count = usize::from(read_u16(data, 0));
    let flags = data[2];
    if count > 255 {
        return Err(invalid(
            record_type,
            "header/footer text exceeds 255 UTF-16 code units",
        ));
    }
    // MS-XLS 2.5.293: every option bit other than `fHighByte` is reserved and
    // "MUST be zero, and MUST be ignored", so a writer that leaves one set does
    // not make the record unreadable.
    let width = if flags & XL_UNICODE_STRING_HIGH_BYTE != 0 {
        UTF16_CHAR_BYTES
    } else {
        COMPRESSED_CHAR_BYTES
    };
    let byte_count = count
        .checked_mul(width)
        .ok_or_else(|| invalid(record_type, "header/footer string length overflow"))?;
    if data.len() != 3 + byte_count {
        return Err(invalid(
            record_type,
            "header/footer character count does not match its payload",
        ));
    }
    if width == 1 {
        Ok(data[3..].iter().map(|&byte| char::from(byte)).collect())
    } else {
        let units = data[3..]
            .as_chunks::<2>()
            .0
            .iter()
            .map(|chunk| u16::from_le_bytes([chunk[0], chunk[1]]))
            .collect::<Vec<_>>();
        String::from_utf16(&units)
            .map_err(|_error| invalid(record_type, "header/footer contains invalid UTF-16"))
    }
}

fn parse_bool(data: &[u8], record_type: u16) -> Result<bool> {
    if data.len() != 2 {
        return Err(invalid(
            record_type,
            format!("Boolean payload must be 2 bytes, found {}", data.len()),
        ));
    }
    match read_u16(data, 0) {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(invalid(record_type, "Boolean value must be zero or one")),
    }
}

fn parse_margin(data: &[u8], record_type: u16) -> Result<f64> {
    if data.len() != 8 {
        return Err(invalid(
            record_type,
            format!("margin payload must be 8 bytes, found {}", data.len()),
        ));
    }
    let margin = read_f64(data, 0);
    if !margin.is_finite() || !(0.0..=49.0).contains(&margin) {
        return Err(invalid(
            record_type,
            "page margin must be finite and between 0 and 49 inches",
        ));
    }
    Ok(margin)
}

fn parse_page_breaks(
    data: &[u8],
    record_type: u16,
    repairs: &mut RecordRepairs<'_>,
) -> Result<Vec<PageBreak>> {
    if data.len() < 2 {
        return Err(invalid(
            record_type,
            "page-break record is missing its count",
        ));
    }
    let count = usize::from(read_u16(data, 0));
    let horizontal = record_type == HORIZONTAL_PAGE_BREAKS_RECORD_TYPE;
    let maximum = if horizontal { 1026 } else { 255 };
    if count > maximum {
        return Err(invalid(
            record_type,
            format!("page-break count exceeds {maximum}"),
        ));
    }
    let expected = 2 + count * 6;
    if data.len() != expected {
        return Err(invalid(
            record_type,
            format!(
                "page-break count requires {expected} bytes, found {}",
                data.len()
            ),
        ));
    }
    let (range_defect, order_defect) = if horizontal {
        (
            WorksheetDefect::HorizontalPageBreakRange,
            WorksheetDefect::HorizontalPageBreakOrder,
        )
    } else {
        (
            WorksheetDefect::VerticalPageBreakRange,
            WorksheetDefect::VerticalPageBreakOrder,
        )
    };
    let mut breaks: Vec<PageBreak> = Vec::with_capacity(count);
    let mut out_of_order = None;
    for (index, chunk) in data[2..].as_chunks::<6>().0.iter().enumerate() {
        let mut page_break = PageBreak {
            position: read_u16(chunk, 0),
            range_start: read_u16(chunk, 2),
            range_end: read_u16(chunk, 4),
        };
        // MS-XLS 2.5.160 and 2.5.276 bound the span of a break; LibreOffice
        // reads only its position. A span that is empty, reversed or past
        // the sheet is read as the whole sheet, the span Excel writes.
        let range_valid = page_break.range_end > page_break.range_start
            && (!horizontal || page_break.range_end <= MAX_HORIZONTAL_BREAK_COLUMN);
        let position_valid = horizontal || page_break.position <= MAX_VERTICAL_BREAK_COLUMN;
        if !range_valid || !position_valid {
            repairs.record(range_defect, u32::from(page_break.range_end));
            if !range_valid {
                (page_break.range_start, page_break.range_end) = if horizontal {
                    (0, SHEET_WIDE_BREAK_COLUMN_END)
                } else {
                    (0, SHEET_WIDE_BREAK_ROW_END)
                };
            }
            page_break.position = if horizontal {
                page_break.position
            } else {
                page_break.position.min(MAX_VERTICAL_BREAK_COLUMN)
            };
        }
        if out_of_order.is_none()
            && let Some(previous) = breaks.last()
            && ((page_break.position, page_break.range_start)
                < (previous.position, previous.range_start)
                || (page_break.position == previous.position
                    && page_break.range_start <= previous.range_end))
        {
            out_of_order = Some(index);
        }
        breaks.push(page_break);
    }
    if let Some(index) = out_of_order {
        // The breaks are kept in stored order; each still names its own
        // row or column.
        repairs.record(order_defect, u32::try_from(index).unwrap_or(u32::MAX));
    }
    Ok(breaks)
}

/// The last column a horizontal page break may span (MS-XLS 2.5.160).
const MAX_HORIZONTAL_BREAK_COLUMN: u16 = 16383;
/// The last column a vertical page break may sit at: the BIFF8 sheet width.
const MAX_VERTICAL_BREAK_COLUMN: u16 = 255;
/// The column span end Excel writes for a sheet-wide row break.
const SHEET_WIDE_BREAK_COLUMN_END: u16 = 255;
/// The row span end Excel writes for a sheet-wide column break.
const SHEET_WIDE_BREAK_ROW_END: u16 = 65535;

fn parse_pls(data: &[u8]) -> Result<Vec<u8>> {
    if data.len() < 2 {
        return Err(invalid(
            PLS_RECORD_TYPE,
            "PLS is missing its reserved field",
        ));
    }
    // MS-XLS 2.4.199 requires readers to ignore the reserved prefix. Native
    // Excel for Mac writes a nonzero value; the remaining driver data is inert.
    Ok(data[2..].to_vec())
}

fn parse_setup(data: &[u8], repairs: &mut RecordRepairs<'_>) -> Result<PrintSetup> {
    if data.len() != 34 {
        return Err(invalid(
            SETUP_RECORD_TYPE,
            format!("SETUP payload must be 34 bytes, found {}", data.len()),
        ));
    }
    let paper_size = read_u16(data, 0);
    let flags = read_u16(data, 10);
    let fit_width_pages = read_u16(data, 6);
    let fit_height_pages = read_u16(data, 8);
    let no_printer_settings = flags & 0x0004 != 0;
    if flags & 0xf000 != 0 {
        return Err(invalid(
            SETUP_RECORD_TYPE,
            "SETUP reserved flag bits must be zero",
        ));
    }
    if fit_width_pages > 32767 || fit_height_pages > 32767 {
        return Err(invalid(
            SETUP_RECORD_TYPE,
            "SETUP fit dimensions must not exceed 32767 pages",
        ));
    }
    if !no_printer_settings && (118..=255).contains(&paper_size) {
        // Printer drivers assign their own paper identifiers; the value is
        // kept as stored.
        repairs.record(WorksheetDefect::PaperSize, u32::from(paper_size));
    }
    let header_margin_inches = read_f64(data, 16);
    let footer_margin_inches = read_f64(data, 24);
    if !header_margin_inches.is_finite()
        || !(0.0..49.0).contains(&header_margin_inches)
        || !footer_margin_inches.is_finite()
        || !(0.0..49.0).contains(&footer_margin_inches)
    {
        return Err(invalid(
            SETUP_RECORD_TYPE,
            "SETUP header/footer margins must be finite and less than 49 inches",
        ));
    }
    let printer_value = |value| (!no_printer_settings).then_some(value);
    let orientation = if no_printer_settings || flags & 0x0040 != 0 {
        None
    } else if flags & 0x0002 != 0 {
        Some(PrintOrientation::Portrait)
    } else {
        Some(PrintOrientation::Landscape)
    };
    let comments = if flags & 0x0020 == 0 {
        PrintComments::None
    } else if flags & 0x0200 != 0 {
        PrintComments::AtEnd
    } else {
        PrintComments::AsDisplayed
    };
    let errors = match (flags >> 10) & 3 {
        0 => PrintErrors::Displayed,
        1 => PrintErrors::Blank,
        2 => PrintErrors::Dashes,
        _ => PrintErrors::NotAvailable,
    };

    Ok(PrintSetup {
        printer_settings_available: !no_printer_settings,
        paper_size: printer_value(paper_size),
        scale_percent: printer_value(read_u16(data, 2)),
        starting_page_number: (flags & 0x0080 != 0)
            .then_some(crate::utils::wrap_u16_to_i16(read_u16(data, 4))),
        fit_width_pages,
        fit_height_pages,
        print_order: if flags & 0x0001 != 0 {
            PrintOrder::OverThenDown
        } else {
            PrintOrder::DownThenOver
        },
        orientation,
        black_and_white: flags & 0x0008 != 0,
        draft_quality: flags & 0x0010 != 0,
        comments,
        errors,
        horizontal_resolution_dpi: printer_value(read_u16(data, 12)),
        vertical_resolution_dpi: printer_value(read_u16(data, 14)),
        header_margin_inches,
        footer_margin_inches,
        copies: printer_value(read_u16(data, 32)),
    })
}

#[derive(Default)]
struct PartialPageSetup {
    print_headers: Option<bool>,
    print_gridlines: Option<bool>,
    header: Option<String>,
    footer: Option<String>,
    horizontally_centered: Option<bool>,
    vertically_centered: Option<bool>,
    left_margin_inches: Option<f64>,
    right_margin_inches: Option<f64>,
    top_margin_inches: Option<f64>,
    bottom_margin_inches: Option<f64>,
    horizontal_page_breaks: Option<Vec<PageBreak>>,
    vertical_page_breaks: Option<Vec<PageBreak>>,
    printer_driver_data: Vec<Vec<u8>>,
    print_setup: Option<PrintSetup>,
    header_footer: Option<HeaderFooter>,
}

/// Collects primary worksheet page records while excluding custom views.
pub(crate) struct PageSetupCollector {
    page: PartialPageSetup,
    in_custom_view: bool,
    collecting_pls: bool,
}

impl PageSetupCollector {
    pub(crate) fn new() -> Self {
        Self {
            page: PartialPageSetup::default(),
            in_custom_view: false,
            collecting_pls: false,
        }
    }

    fn duplicate(record_type: u16) -> Error {
        invalid(
            record_type,
            "worksheet contains a duplicate primary page-setup record",
        )
    }

    pub(crate) fn feed_record(
        &mut self,
        record_type: u16,
        data: &[u8],
        repairs: &mut RecordRepairs<'_>,
    ) -> Result<()> {
        if self.collecting_pls {
            if record_type == CONTINUE_RECORD_TYPE {
                self.page
                    .printer_driver_data
                    .last_mut()
                    .unwrap()
                    .extend_from_slice(data);
                return Ok(());
            }
            self.collecting_pls = false;
        }
        if record_type == USER_SVIEW_BEGIN_RECORD_TYPE {
            self.in_custom_view = true;
            return Ok(());
        }
        if record_type == USER_SVIEW_END_RECORD_TYPE {
            self.in_custom_view = false;
            return Ok(());
        }
        if self.in_custom_view {
            return Ok(());
        }
        match record_type {
            PRINT_HEADERS_RECORD_TYPE => {
                if self.page.print_headers.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.print_headers = Some(parse_bool(data, record_type)?);
            },
            PRINT_GRIDLINES_RECORD_TYPE => {
                if self.page.print_gridlines.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                if data.len() != 2 {
                    return Err(invalid(
                        record_type,
                        "PRINTGRIDLINES payload must be 2 bytes",
                    ));
                }
                self.page.print_gridlines = Some(read_u16(data, 0) & 1 != 0);
            },
            HORIZONTAL_PAGE_BREAKS_RECORD_TYPE => {
                if self.page.horizontal_page_breaks.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.horizontal_page_breaks =
                    Some(parse_page_breaks(data, record_type, repairs)?);
            },
            VERTICAL_PAGE_BREAKS_RECORD_TYPE => {
                if self.page.vertical_page_breaks.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.vertical_page_breaks =
                    Some(parse_page_breaks(data, record_type, repairs)?);
            },
            HEADER_RECORD_TYPE => {
                if self.page.header.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.header = Some(header_footer_text(data, record_type, repairs)?);
            },
            FOOTER_RECORD_TYPE => {
                if self.page.footer.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.footer = Some(header_footer_text(data, record_type, repairs)?);
            },
            HCENTER_RECORD_TYPE => {
                if self.page.horizontally_centered.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.horizontally_centered = Some(parse_bool(data, record_type)?);
            },
            VCENTER_RECORD_TYPE => {
                if self.page.vertically_centered.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.vertically_centered = Some(parse_bool(data, record_type)?);
            },
            LEFT_MARGIN_RECORD_TYPE => {
                if self.page.left_margin_inches.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.left_margin_inches = Some(parse_margin(data, record_type)?);
            },
            RIGHT_MARGIN_RECORD_TYPE => {
                if self.page.right_margin_inches.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.right_margin_inches = Some(parse_margin(data, record_type)?);
            },
            TOP_MARGIN_RECORD_TYPE => {
                if self.page.top_margin_inches.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.top_margin_inches = Some(parse_margin(data, record_type)?);
            },
            BOTTOM_MARGIN_RECORD_TYPE => {
                if self.page.bottom_margin_inches.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.bottom_margin_inches = Some(parse_margin(data, record_type)?);
            },
            HEADER_FOOTER_RECORD_TYPE => {
                if data.len() < HEADER_FOOTER_FIXED_LEN {
                    // A future record too short for its fixed part carries no
                    // decodable header or footer; it is read as absent.
                    repairs.record(
                        WorksheetDefect::HeaderFooterTruncated,
                        u32::try_from(data.len()).unwrap_or(u32::MAX),
                    );
                    return Ok(());
                }
                // MS-XLS 2.4.137: a nonzero guidSView keys the record to a
                // custom view, which Excel writes after the views; only the
                // sheet's own record (all-zero GUID) is primary. This is the
                // specified reading, not a repair, so nothing is recorded:
                // the custom view's record is left out of the sheet's page
                // setup and its bytes are kept.
                if data[12..28] != [0; 16] {
                    return Ok(());
                }
                if self.page.header_footer.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.header_footer = Some(HeaderFooter::parse(data)?);
            },
            PLS_RECORD_TYPE => {
                self.page.printer_driver_data.push(parse_pls(data)?);
                self.collecting_pls = true;
            },
            SETUP_RECORD_TYPE => {
                if self.page.print_setup.is_some() {
                    return Err(Self::duplicate(record_type));
                }
                self.page.print_setup = Some(parse_setup(data, repairs)?);
            },
            _ => {},
        }
        Ok(())
    }

    pub(crate) fn finish(self) -> Result<Option<PageSetup>> {
        let has_partial = self.page.print_headers.is_some()
            || self.page.print_gridlines.is_some()
            || self.page.horizontal_page_breaks.is_some()
            || self.page.vertical_page_breaks.is_some()
            || !self.page.printer_driver_data.is_empty()
            || self.page.header.is_some()
            || self.page.footer.is_some()
            || self.page.horizontally_centered.is_some()
            || self.page.vertically_centered.is_some()
            || self.page.left_margin_inches.is_some()
            || self.page.right_margin_inches.is_some()
            || self.page.top_margin_inches.is_some()
            || self.page.bottom_margin_inches.is_some()
            || self.page.header_footer.is_some();
        if !has_partial && self.page.print_setup.is_none() {
            return Ok(None);
        }
        Ok(Some(PageSetup {
            print_headers: self.page.print_headers.unwrap_or(false),
            print_gridlines: self.page.print_gridlines.unwrap_or(false),
            header: self.page.header.unwrap_or_default(),
            footer: self.page.footer.unwrap_or_default(),
            horizontally_centered: self.page.horizontally_centered.unwrap_or(false),
            vertically_centered: self.page.vertically_centered.unwrap_or(false),
            left_margin_inches: self.page.left_margin_inches,
            right_margin_inches: self.page.right_margin_inches,
            top_margin_inches: self.page.top_margin_inches,
            bottom_margin_inches: self.page.bottom_margin_inches,
            horizontal_page_breaks: self.page.horizontal_page_breaks.unwrap_or_default(),
            vertical_page_breaks: self.page.vertical_page_breaks.unwrap_or_default(),
            printer_driver_data: self.page.printer_driver_data,
            print_setup: self.page.print_setup.unwrap_or_default(),
            header_footer: self.page.header_footer,
        }))
    }
}

#[cfg(test)]
mod tests;
