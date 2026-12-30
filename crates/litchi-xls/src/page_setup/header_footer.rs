//! First and even page headers and footers.
use super::{
    COMPRESSED_CHAR_BYTES, Error, HEADER_FOOTER_RECORD_TYPE, Result, UTF16_CHAR_BYTES,
    XL_UNICODE_STRING_HIGH_BYTE, invalid, read_u16,
};
/// Size in bytes of the fixed `HeaderFooter` portion before the four strings:
/// `FrtHeader` (12) + `guidSView` (16) + flags (2) + four character counts (8).
pub(super) const HEADER_FOOTER_FIXED_LEN: usize = 38;
/// `HeaderFooter` flag: odd and even pages use different headers/footers.
const HF_DIFF_ODD_EVEN: u16 = 0x0001;
/// `HeaderFooter` flag: the first page uses a different header/footer.
const HF_DIFF_FIRST: u16 = 0x0002;
/// `HeaderFooter` flag: the header/footer is scaled with the sheet.
const HF_SCALE_WITH_DOC: u16 = 0x0004;
/// `HeaderFooter` flag: header/footer edges align with the page margins.
const HF_ALIGN_MARGINS: u16 = 0x0008;
/// Maximum length of a header/footer string in UTF-16 code units.
const MAX_HEADER_FOOTER_CHARS: usize = 255;

/// Typed `HeaderFooter` record (MS-XLS 2.4.137): even-page and first-page
/// header/footer text plus header/footer display flags.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct HeaderFooter {
    /// GUID of the sheet view the record applies to; `None` for the sheet
    /// itself (an all-zero `guidSView`).
    sheet_view_guid: Option<[u8; 16]>,
    /// Whether odd and even pages use different headers/footers.
    diff_odd_even: bool,
    /// Whether the first page uses a different header/footer.
    diff_first: bool,
    /// Whether the header/footer is scaled with the sheet.
    scale_with_doc: bool,
    /// Whether header/footer edges align with the page margins.
    align_margins: bool,
    /// Even-page header text (`&L`/`&C`/`&R` commands included verbatim).
    even_header: String,
    /// Even-page footer text.
    even_footer: String,
    /// First-page header text.
    first_header: String,
    /// First-page footer text.
    first_footer: String,
}

impl HeaderFooter {
    #[must_use]
    pub fn sheet_view_guid(&self) -> Option<&[u8; 16]> {
        self.sheet_view_guid.as_ref()
    }
    #[must_use]
    pub const fn diff_odd_even(&self) -> bool {
        self.diff_odd_even
    }
    #[must_use]
    pub const fn diff_first(&self) -> bool {
        self.diff_first
    }
    #[must_use]
    pub const fn scale_with_doc(&self) -> bool {
        self.scale_with_doc
    }
    #[must_use]
    pub const fn align_margins(&self) -> bool {
        self.align_margins
    }
    #[must_use]
    pub fn even_header(&self) -> &str {
        &self.even_header
    }
    #[must_use]
    pub fn even_footer(&self) -> &str {
        &self.even_footer
    }
    #[must_use]
    pub fn first_header(&self) -> &str {
        &self.first_header
    }
    #[must_use]
    pub fn first_footer(&self) -> &str {
        &self.first_footer
    }

    /// Even-page header/footer text; setting either marks the record as
    /// differentiating odd and even pages.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_even(&mut self, header: String, footer: String) -> Result<()> {
        validate_header_footer_text(&header)?;
        validate_header_footer_text(&footer)?;
        self.diff_odd_even = true;
        self.even_header = header;
        self.even_footer = footer;
        Ok(())
    }

    /// First-page header/footer text; setting either marks the record as
    /// differentiating the first page.
    /// # Errors
    ///
    /// Returns an error if validation, decoding, encoding, or the requested operation fails.
    pub fn set_first(&mut self, header: String, footer: String) -> Result<()> {
        validate_header_footer_text(&header)?;
        validate_header_footer_text(&footer)?;
        self.diff_first = true;
        self.first_header = header;
        self.first_footer = footer;
        Ok(())
    }

    pub fn set_scale_with_doc(&mut self, scale_with_doc: bool) {
        self.scale_with_doc = scale_with_doc;
    }

    pub fn set_align_margins(&mut self, align_margins: bool) {
        self.align_margins = align_margins;
    }

    /// Parse a `HeaderFooter` record payload.
    pub(crate) fn parse(data: &[u8]) -> Result<Self> {
        if data.len() < HEADER_FOOTER_FIXED_LEN {
            return Err(Error::InvalidLength {
                expected: HEADER_FOOTER_FIXED_LEN,
                found: data.len(),
            });
        }
        if read_u16(data, 0) != HEADER_FOOTER_RECORD_TYPE {
            return Err(invalid(
                HEADER_FOOTER_RECORD_TYPE,
                "HeaderFooter FrtHeader.rt mismatch",
            ));
        }
        let guid: [u8; 16] = data[12..28].try_into().expect("length checked");
        let flags = read_u16(data, 28);
        let diff_odd_even = flags & HF_DIFF_ODD_EVEN != 0;
        let diff_first = flags & HF_DIFF_FIRST != 0;
        let counts = [
            usize::from(read_u16(data, 30)),
            usize::from(read_u16(data, 32)),
            usize::from(read_u16(data, 34)),
            usize::from(read_u16(data, 36)),
        ];
        for (index, &count) in counts.iter().enumerate() {
            if count > MAX_HEADER_FOOTER_CHARS {
                return Err(invalid(
                    HEADER_FOOTER_RECORD_TYPE,
                    "header/footer text exceeds 255 UTF-16 code units",
                ));
            }
            let gated = match index {
                0 | 1 => diff_odd_even,
                _ => diff_first,
            };
            if count > 0 && !gated {
                return Err(invalid(
                    HEADER_FOOTER_RECORD_TYPE,
                    "header/footer text present without its difference flag",
                ));
            }
        }
        // Excel repeats each nonzero count in the XLUnicodeString. Also
        // accept earlier writers that used XLUnicodeStringNoCch throughout.
        let [even_header, even_footer, first_header, first_footer] =
            read_strings(data, counts, true).or_else(|_| read_strings(data, counts, false))?;
        Ok(Self {
            sheet_view_guid: (guid != [0; 16]).then_some(guid),
            diff_odd_even,
            diff_first,
            scale_with_doc: flags & HF_SCALE_WITH_DOC != 0,
            align_margins: flags & HF_ALIGN_MARGINS != 0,
            even_header,
            even_footer,
            first_header,
            first_footer,
        })
    }

    /// Serialize back to a complete `HeaderFooter` record payload.
    pub(crate) fn to_payload(&self) -> Result<Vec<u8>> {
        for text in [
            &self.even_header,
            &self.even_footer,
            &self.first_header,
            &self.first_footer,
        ] {
            validate_header_footer_text(text)?;
        }
        if (!self.diff_odd_even && (!self.even_header.is_empty() || !self.even_footer.is_empty()))
            || (!self.diff_first
                && (!self.first_header.is_empty() || !self.first_footer.is_empty()))
        {
            return Err(invalid(
                HEADER_FOOTER_RECORD_TYPE,
                "header/footer text requires its difference flag",
            ));
        }
        let mut flags = 0u16;
        if self.diff_odd_even {
            flags |= HF_DIFF_ODD_EVEN;
        }
        if self.diff_first {
            flags |= HF_DIFF_FIRST;
        }
        if self.scale_with_doc {
            flags |= HF_SCALE_WITH_DOC;
        }
        if self.align_margins {
            flags |= HF_ALIGN_MARGINS;
        }
        let mut payload = Vec::with_capacity(HEADER_FOOTER_FIXED_LEN);
        payload.extend_from_slice(&HEADER_FOOTER_RECORD_TYPE.to_le_bytes());
        payload.extend_from_slice(&[0; 10]);
        payload.extend_from_slice(&self.sheet_view_guid.unwrap_or([0; 16]));
        payload.extend_from_slice(&flags.to_le_bytes());
        for text in [
            &self.even_header,
            &self.even_footer,
            &self.first_header,
            &self.first_footer,
        ] {
            payload.extend_from_slice(
                &crate::utils::truncate_usize_to_u16(text.encode_utf16().count()).to_le_bytes(),
            );
        }
        for text in [
            &self.even_header,
            &self.even_footer,
            &self.first_header,
            &self.first_footer,
        ] {
            write_string(&mut payload, text);
        }
        Ok(payload)
    }
}

fn validate_header_footer_text(text: &str) -> Result<()> {
    if text.encode_utf16().count() > MAX_HEADER_FOOTER_CHARS {
        return Err(invalid(
            HEADER_FOOTER_RECORD_TYPE,
            "header/footer text exceeds 255 UTF-16 code units",
        ));
    }
    Ok(())
}

fn read_strings(data: &[u8], counts: [usize; 4], prefixed: bool) -> Result<[String; 4]> {
    let mut offset = HEADER_FOOTER_FIXED_LEN;
    let mut strings = [String::new(), String::new(), String::new(), String::new()];
    let mismatch = || {
        invalid(
            HEADER_FOOTER_RECORD_TYPE,
            "header/footer character counts do not match the payload",
        )
    };
    for (string, count) in strings.iter_mut().zip(counts) {
        if count == 0 {
            continue;
        }
        if prefixed {
            if offset + 2 > data.len() || usize::from(read_u16(data, offset)) != count {
                return Err(mismatch());
            }
            offset += 2;
        }
        *string = parse_no_cch_string(data, &mut offset, count)?;
    }
    if offset != data.len() {
        return Err(mismatch());
    }
    Ok(strings)
}

fn parse_no_cch_string(data: &[u8], offset: &mut usize, count: usize) -> Result<String> {
    let flags = *data.get(*offset).ok_or(Error::InvalidLength {
        expected: *offset + 1,
        found: data.len(),
    })?;
    *offset += 1;
    let width = if flags & XL_UNICODE_STRING_HIGH_BYTE != 0 {
        UTF16_CHAR_BYTES
    } else {
        COMPRESSED_CHAR_BYTES
    };
    let byte_count = count
        .checked_mul(width)
        .ok_or_else(|| invalid(HEADER_FOOTER_RECORD_TYPE, "header/footer length overflow"))?;
    let text = data
        .get(*offset..*offset + byte_count)
        .ok_or(Error::InvalidLength {
            expected: *offset + byte_count,
            found: data.len(),
        })?;
    *offset += byte_count;
    if width == COMPRESSED_CHAR_BYTES {
        Ok(text.iter().map(|&byte| char::from(byte)).collect())
    } else {
        let units = text
            .as_chunks::<2>()
            .0
            .iter()
            .map(|chunk| u16::from_le_bytes([chunk[0], chunk[1]]))
            .collect::<Vec<_>>();
        String::from_utf16(&units)
            .map_err(|_error| invalid(HEADER_FOOTER_RECORD_TYPE, "header/footer invalid UTF-16"))
    }
}

/// Append a nonempty `XLUnicodeString`, compressing to one byte per character
/// when every code unit fits.
fn write_string(out: &mut Vec<u8>, text: &str) {
    let units = text.encode_utf16().collect::<Vec<_>>();
    if units.is_empty() {
        return;
    }
    out.extend_from_slice(&crate::utils::truncate_usize_to_u16(units.len()).to_le_bytes());
    let compressed = units.iter().all(|&unit| unit <= 0x00FF);
    out.push(u8::from(!compressed));
    for unit in units {
        if compressed {
            out.push(crate::utils::truncate_u16_to_u8(unit));
        } else {
            out.extend_from_slice(&unit.to_le_bytes());
        }
    }
}
