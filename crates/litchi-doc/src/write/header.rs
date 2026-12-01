//! The 128-byte header of a Word for MS-DOS or Windows Write file.

use super::Version;

/// The size of a file page; every structure after the text starts on one.
pub(super) const PAGE: usize = 128;

/// The header word that starts every such file.
const IDENT: u16 = 0xBE31;
/// The other header word the shared layout admits.
const IDENT_ALTERNATE: u16 = 0xBE32;
/// The `wTool` word both programs write at offset 4.
const TOOL: u16 = 0xAB00;

/// The header of a Word for MS-DOS or Windows Write file.
///
/// The text starts at byte 128 and ends at `fcMac`. The formatting tables
/// follow on whole 128-byte pages, in this order: character formatting pages
/// (from the page after the text), paragraph formatting pages (`pnPara`),
/// the footnote table (`pnFntb`), the division properties (`pnSep`), the
/// division table (`pnSetb`), the page table (`pnPgtb`) and then the summary
/// sheet (Word for MS-DOS) or font table (Windows Write) (`pnSumd`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Header {
    version: Version,
    text_end: u32,
    character_page: u16,
    paragraph_page: u16,
    footnote_page: u16,
    division_page: u16,
    division_table_page: u16,
    page_table_page: u16,
    summary_page: u16,
    code_page: u16,
    default_tab: u16,
    style_sheet: Box<[u8]>,
}

fn word(bytes: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([bytes[at], bytes[at + 1]])
}

/// The header bytes [`Header::version_of_prefix`] reads: through the word
/// at 0x60.
pub(crate) const VERSION_LEN: usize = 0x62;

/// The header bytes [`Header::recognise`] reads: through the last page
/// number.
pub(crate) const RECOGNISED_LEN: usize = 0x1E;

/// The structural fields of a header prefix: the text end, the first
/// character formatting page and the six table page numbers.
struct Frame {
    text_end: u32,
    character_page: u16,
    pages: [u16; 6],
}

fn frame(prefix: &[u8]) -> Option<Frame> {
    let header = prefix.get(..RECOGNISED_LEN)?;
    if !matches!(word(header, 0), IDENT | IDENT_ALTERNATE)
        || word(header, 2) != 0
        || word(header, 4) != TOOL
    {
        return None;
    }
    if header[6..14].iter().any(|&byte| byte != 0) {
        return None;
    }
    let text_end = u32::from_le_bytes([header[14], header[15], header[16], header[17]]);
    if text_end <= PAGE as u32 {
        return None;
    }
    let character_page = u16::try_from(u64::from(text_end).div_ceil(PAGE as u64)).ok()?;
    let pages: [u16; 6] = std::array::from_fn(|index| word(header, 18 + 2 * index));
    let mut previous = character_page;
    for &page in &pages {
        if page < previous {
            return None;
        }
        previous = page;
    }
    Some(Frame {
        text_end,
        character_page,
        pages,
    })
}

impl Header {
    /// Whether `prefix` begins with the header of a Word for MS-DOS or
    /// Windows Write file: the identifier `0xBE31` or `0xBE32`, a zero
    /// document type, the `wTool` word `0xAB00`, zero reserved bytes, a text
    /// end past the header, and page numbers that follow the text and the
    /// fixed table order. Only the first 30 bytes are read.
    #[must_use]
    pub fn recognise(prefix: &[u8]) -> bool {
        frame(prefix).is_some()
    }

    /// The program family of a recognised header from its first
    /// [`VERSION_LEN`] bytes, `prefix`: Windows Write when its first word is
    /// `0xBE32` or the word at 0x60 is nonzero, Word for MS-DOS otherwise. A
    /// shorter `prefix` reads the missing bytes as zero.
    pub(crate) fn version_of_prefix(prefix: &[u8]) -> Version {
        let at = |index: usize| prefix.get(index).copied().unwrap_or(0);
        if u16::from_le_bytes([at(0), at(1)]) == IDENT && at(0x60) == 0 && at(0x61) == 0 {
            Version::WordForDos
        } else {
            Version::WindowsWrite
        }
    }

    /// Parse the header of the whole file `bytes`, or `None` when they are
    /// not a Word for MS-DOS or Windows Write file ([`Self::recognise`]) or
    /// a table page lies past the end of the file.
    ///
    /// A nonzero page count at offset 0x60 marks Windows Write; Word for
    /// MS-DOS keeps that word zero.
    #[must_use]
    pub fn parse(bytes: &[u8]) -> Option<Self> {
        let header = bytes.get(..PAGE)?;
        let Frame {
            text_end,
            character_page,
            pages,
        } = frame(header)?;
        let file_pages = (bytes.len() as u64).div_ceil(PAGE as u64);
        if u64::from(pages[5]) > file_pages {
            return None;
        }
        let version = Self::version_of_prefix(header);
        let (code_page, default_tab, style_sheet) = match version {
            Version::WordForDos => {
                let path = &header[0x1E..0x60];
                let end = path
                    .iter()
                    .position(|&byte| byte == 0)
                    .unwrap_or(path.len());
                (
                    word(header, 0x7E),
                    word(header, 0x70),
                    path[..end].to_vec().into_boxed_slice(),
                )
            },
            Version::WindowsWrite => (0, 0, Box::default()),
        };
        Some(Self {
            version,
            text_end,
            character_page,
            paragraph_page: pages[0],
            footnote_page: pages[1],
            division_page: pages[2],
            division_table_page: pages[3],
            page_table_page: pages[4],
            summary_page: pages[5],
            code_page,
            default_tab,
            style_sheet,
        })
    }

    /// The program family that wrote the file.
    #[must_use]
    pub const fn version(&self) -> Version {
        self.version
    }

    /// The number of text bytes, footnote text included.
    #[must_use]
    pub const fn text_len(&self) -> u32 {
        self.text_end - PAGE as u32
    }

    /// The MS-DOS code page the header names at offset 0x7E, or 0 when it
    /// names none.
    #[must_use]
    pub const fn code_page(&self) -> u16 {
        self.code_page
    }

    /// The default tab-stop interval in twips, or 0 when the header gives
    /// none.
    #[must_use]
    pub const fn default_tab_twips(&self) -> u16 {
        self.default_tab
    }

    /// The path of the external style sheet (`.STY`) a Word for MS-DOS
    /// document was formatted with, in the document's code page, or empty.
    #[must_use]
    pub fn style_sheet(&self) -> &[u8] {
        &self.style_sheet
    }

    /// The file offset where the text ends.
    pub(super) const fn text_end(&self) -> u32 {
        self.text_end
    }

    /// The character formatting pages.
    pub(super) fn character_pages(&self) -> std::ops::Range<u16> {
        self.character_page..self.paragraph_page
    }

    /// The paragraph formatting pages.
    pub(super) fn paragraph_pages(&self) -> std::ops::Range<u16> {
        self.paragraph_page..self.footnote_page
    }

    /// The footnote table pages.
    pub(super) fn footnote_pages(&self) -> std::ops::Range<u16> {
        self.footnote_page..self.division_page
    }

    /// The division table pages.
    pub(super) fn division_table_pages(&self) -> std::ops::Range<u16> {
        self.division_table_page..self.page_table_page
    }

    /// The first page of the summary sheet.
    pub(super) const fn summary_page(&self) -> u16 {
        self.summary_page
    }
}

/// A Word for MS-DOS file with `text_len` zero text bytes, one formatting
/// page of each kind and no tables.
#[cfg(test)]
pub(super) fn word_for_dos(text_len: u32) -> Vec<u8> {
    let text_end = 128 + text_len;
    let first = u16::try_from(text_end.div_ceil(128)).unwrap();
    let mut header = vec![0u8; 128];
    header[0..2].copy_from_slice(&IDENT.to_le_bytes());
    header[4..6].copy_from_slice(&TOOL.to_le_bytes());
    header[14..18].copy_from_slice(&text_end.to_le_bytes());
    let pages = [
        first + 1,
        first + 2,
        first + 2,
        first + 2,
        first + 2,
        first + 2,
    ];
    for (index, page) in pages.into_iter().enumerate() {
        header[18 + 2 * index..20 + 2 * index].copy_from_slice(&page.to_le_bytes());
    }
    header.resize(usize::from(first + 2) * 128, 0);
    header
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn recognises_a_word_for_dos_header_by_its_structure() {
        let bytes = word_for_dos(10);
        let header = Header::parse(&bytes).expect("a Word for DOS header");
        assert_eq!(header.version(), Version::WordForDos);
        assert_eq!(header.text_len(), 10);
        assert_eq!(header.character_pages(), 2..3);
        assert_eq!(header.paragraph_pages(), 3..4);
    }

    #[test]
    fn the_first_word_alone_is_not_enough() {
        let mut bytes = word_for_dos(10);
        bytes[5] = 0;
        assert!(Header::parse(&bytes).is_none(), "wrong wTool");

        let mut bytes = word_for_dos(10);
        bytes[8] = 1;
        assert!(Header::parse(&bytes).is_none(), "nonzero reserved byte");

        let mut bytes = word_for_dos(10);
        bytes[18..20].copy_from_slice(&1u16.to_le_bytes());
        assert!(Header::parse(&bytes).is_none(), "pages out of order");

        let mut bytes = word_for_dos(10);
        bytes[28..30].copy_from_slice(&500u16.to_le_bytes());
        assert!(Header::recognise(&bytes), "the prefix alone is consistent");
        assert!(Header::parse(&bytes).is_none(), "page past the file end");

        let mut bytes = word_for_dos(10);
        bytes[14..18].copy_from_slice(&100u32.to_le_bytes());
        assert!(Header::parse(&bytes).is_none(), "text inside the header");

        assert!(
            Header::parse(&word_for_dos(10)[..127]).is_none(),
            "short file"
        );
        assert!(Header::recognise(&word_for_dos(10)[..RECOGNISED_LEN]));
        assert!(!Header::recognise(&word_for_dos(10)[..RECOGNISED_LEN - 1]));
    }

    #[test]
    fn a_page_count_marks_windows_write() {
        let mut bytes = word_for_dos(10);
        bytes[0x60] = 4;
        assert_eq!(
            Header::parse(&bytes).unwrap().version(),
            Version::WindowsWrite
        );
        let mut bytes = word_for_dos(10);
        bytes[0] = 0x32;
        assert_eq!(
            Header::parse(&bytes).unwrap().version(),
            Version::WindowsWrite
        );
    }
}
