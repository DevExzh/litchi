//! The footnote table, division table and summary sheet.

use super::Defect;
use super::header::{Header, PAGE};
use super::lower::{Budget, Report};

/// The bytes of the pages `pages`, cut at the end of the file.
fn region(source: &[u8], pages: std::ops::Range<u16>) -> &[u8] {
    let start = (usize::from(pages.start) * PAGE).min(source.len());
    let end = (usize::from(pages.end) * PAGE).min(source.len());
    &source[start..end.max(start)]
}

fn location(pages: &std::ops::Range<u16>) -> u32 {
    u32::from(pages.start) * PAGE as u32
}

fn dword(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes([bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]])
}

/// One footnote: the character position of its reference in the main text
/// and the character range of its text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Footnote {
    pub(super) reference: u32,
    pub(super) text: std::ops::Range<u32>,
}

/// Read the footnote table (`FNTB`): a count, a reserved word, then per
/// footnote the character positions of its reference and of its text. The
/// last entry ends the last footnote's text. Footnote text follows the main
/// text, so the first footnote's text starts where the main text ends.
///
/// Returns the footnotes and the end of the main text.
pub(super) fn footnotes(
    source: &[u8],
    header: &Header,
    report: &mut Report,
    budget: &mut Budget,
) -> (Vec<Footnote>, u32) {
    let text_len = header.text_len();
    let pages = header.footnote_pages();
    let table = region(source, pages.clone());
    if table.len() < 4 {
        return (Vec::new(), text_len);
    }
    let count = usize::from(u16::from_le_bytes([table[0], table[1]]));
    if 4 + count * 8 > table.len() {
        report.record(Defect::FootnoteTable, location(&pages));
        return (Vec::new(), text_len);
    }
    if count < 2 {
        return (Vec::new(), text_len);
    }
    // The entries and the footnotes made of them.
    if !budget.charge(count * (size_of::<(u32, u32)>() + size_of::<Footnote>())) {
        return (Vec::new(), text_len);
    }
    let entries: Vec<(u32, u32)> = (0..count)
        .map(|index| (dword(table, 4 + index * 8), dword(table, 8 + index * 8)))
        .collect();
    let main_end = entries[0].1;
    let (notes, end) = entries.split_at(entries.len() - 1);
    let texts_ordered =
        entries.windows(2).all(|pair| pair[0].1 <= pair[1].1) && end[0].1 <= text_len;
    let references_ordered = notes.windows(2).all(|pair| pair[0].0 < pair[1].0)
        && notes.iter().all(|&(reference, _)| reference < main_end);
    if !texts_ordered || !references_ordered {
        report.record(Defect::FootnoteTable, location(&pages));
        return (Vec::new(), text_len);
    }
    let last = entries.len() - 2;
    let notes = entries
        .windows(2)
        .enumerate()
        .map(|(index, pair)| Footnote {
            reference: pair[0].0,
            text: pair[0].1..if index == last { text_len } else { pair[1].1 },
        })
        .filter(|note| !note.text.is_empty())
        .collect();
    (notes, main_end)
}

/// One division: where it ends and where its properties are stored.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Division {
    /// The character position just past the division.
    pub(super) end: u32,
    /// The file offset of its property group, or `None` for the defaults.
    pub(super) properties: Option<u32>,
}

/// Read the division table (`SETB`): a count, a reserved word, then per
/// division (`SED`, ten bytes) the character position just past it, a
/// reserved word and the file offset of its properties (0xFFFFFFFF for the
/// defaults). The last entry lies past the text.
pub(super) fn divisions(
    source: &[u8],
    header: &Header,
    main_end: u32,
    report: &mut Report,
    budget: &mut Budget,
) -> Vec<Division> {
    let one = vec![Division {
        end: main_end,
        properties: None,
    }];
    let pages = header.division_table_pages();
    let table = region(source, pages.clone());
    if table.len() < 4 {
        return one;
    }
    let count = usize::from(u16::from_le_bytes([table[0], table[1]]));
    if count == 0 || 4 + count * 10 > table.len() {
        report.record(Defect::DivisionTable, location(&pages));
        return one;
    }
    if !budget.charge(count * size_of::<Division>()) {
        return one;
    }
    let mut divisions = Vec::with_capacity(count);
    let mut previous = 0;
    for index in 0..count {
        let at = 4 + index * 10;
        let end = dword(table, at);
        let properties = dword(table, at + 6);
        if end <= previous {
            report.record(Defect::DivisionTable, location(&pages));
            return one;
        }
        previous = end;
        if divisions
            .last()
            .is_some_and(|last: &Division| last.end >= main_end)
        {
            continue;
        }
        divisions.push(Division {
            end: end.min(main_end),
            properties: (properties != u32::MAX).then_some(properties),
        });
    }
    if let Some(last) = divisions.last_mut() {
        // Text past the last listed division belongs to it.
        last.end = main_end;
    }
    divisions
}

/// The stored property group of a division at file offset `at`: a count
/// byte and that many bytes.
pub(super) fn division_group(source: &[u8], at: u32) -> Option<&[u8]> {
    let at = usize::try_from(at).ok()?;
    let len = usize::from(*source.get(at)?);
    source.get(at + 1..at + 1 + len)
}

/// The summary sheet of a Word for MS-DOS document, in its code page.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct Summary {
    pub(super) title: Vec<u8>,
    pub(super) author: Vec<u8>,
    pub(super) operator: Vec<u8>,
    pub(super) keywords: Vec<u8>,
    pub(super) comments: Vec<u8>,
    pub(super) version: Vec<u8>,
    pub(super) created: Vec<u8>,
    pub(super) revised: Vec<u8>,
}

/// The longest summary string read; the summary sheet's own fields are
/// shorter.
const SUMMARY_STRING: usize = 255;

/// Read the summary sheet (`SUMD`). It starts with the offsets, from its
/// start, of its fields in this order: the title, author, operator,
/// keywords, comments and version strings (each ending in a zero byte), two
/// dates of eight characters, and the character count. Two layouts occur,
/// told apart by the first offset, which is the size of the offset table:
/// nine offsets, with the fields stored in that order right after them, and
/// ten offsets (the last one zero), with the title in a fixed field right
/// after them and the other fields in any order.
///
/// The first date is the revision date and the second the creation date: in
/// every corpus file that has both, the first is the same as or later than
/// the second. LibreOffice reads them the other way round, which dates every
/// such document's revision before its creation.
///
/// A field whose offset points into the offset table or past the sheet, or
/// a fixed title field holding other bytes after its text, is read as
/// absent, and the sheet is recorded as [`Defect::Summary`]; so is a sheet
/// whose first offset is neither table size.
pub(super) fn summary(source: &[u8], header: &Header, report: &mut Report) -> Option<Summary> {
    let start = usize::from(header.summary_page()) * PAGE;
    let sheet = source.get(start..).filter(|sheet| !sheet.is_empty())?;
    let sheet = &sheet[..sheet.len().min(PAGE * 4)];
    let location = u32::try_from(start).unwrap_or(u32::MAX);
    let offset = |index: usize| {
        sheet
            .get(index * 2..index * 2 + 2)
            .map(|pair| usize::from(u16::from_le_bytes([pair[0], pair[1]])))
    };
    let table = match offset(0) {
        Some(18) => 18,
        Some(20) => 20,
        _ => {
            report.record(Defect::Summary, location);
            return None;
        },
    };
    let mut unreadable = false;
    // The ten-offset layout keeps the title in a fixed 41-byte field right
    // after the table, zero after its text; a field holding other bytes
    // after the text is not a title.
    let title_field = sheet.get(table..sheet.len().min(table + 41));
    if table == 20
        && title_field.is_none_or(|field| {
            let end = field
                .iter()
                .position(|&byte| byte == 0)
                .unwrap_or(field.len());
            field[end..].iter().any(|&byte| byte != 0)
        })
    {
        unreadable = true;
    }
    let title_readable = !unreadable;
    let mut field = |index: usize, cap: usize| {
        let bytes = offset(index)
            .filter(|&at| at >= table && at < sheet.len())
            .map(|at| {
                let field = &sheet[at..sheet.len().min(at + cap)];
                let end = field
                    .iter()
                    .position(|&byte| byte == 0)
                    .unwrap_or(field.len());
                field[..end].trim_ascii_end().to_vec()
            });
        unreadable |= bytes.is_none();
        bytes.unwrap_or_default()
    };
    let summary = Summary {
        title: if title_readable {
            field(0, SUMMARY_STRING)
        } else {
            Vec::new()
        },
        author: field(1, SUMMARY_STRING),
        operator: field(2, SUMMARY_STRING),
        keywords: field(3, SUMMARY_STRING),
        comments: field(4, SUMMARY_STRING),
        version: field(5, SUMMARY_STRING),
        revised: field(6, 8),
        created: field(7, 8),
    };
    if unreadable {
        report.record(Defect::Summary, location);
    }
    Some(summary)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_the_classic_summary_sheet() {
        let mut sheet = Vec::new();
        for offset in [18u16, 25, 29, 30, 31, 46, 48, 56, 64] {
            sheet.extend_from_slice(&offset.to_le_bytes());
        }
        sheet.extend_from_slice(b"622agd\0JDM\0\0\0Revised agenda\x002\x0008/26/8908/01/88");
        sheet.extend_from_slice(&4173u32.to_le_bytes());
        let header_bytes = super::super::header::word_for_dos(10);
        let mut source = header_bytes.clone();
        let header = Header::parse(&source).unwrap();
        source.truncate(usize::from(header.summary_page()) * PAGE);
        source.extend_from_slice(&sheet);
        let mut report = Report::default();
        let summary = summary(&source, &header, &mut report).expect("a summary");
        assert_eq!(summary.title, b"622agd");
        assert_eq!(summary.author, b"JDM");
        assert_eq!(summary.comments, b"Revised agenda");
        assert_eq!(summary.revised, b"08/26/89");
        assert_eq!(summary.created, b"08/01/88");
        assert!(report.tolerance.is_clean());
    }

    /// The ten-offset layout, as 921227.doc stores it: the title in a fixed
    /// field after the table, the strings in any order.
    #[test]
    fn reads_the_ten_offset_summary_sheet_and_records_unreadable_fields() {
        let mut sheet = vec![0u8; 0x80];
        for (index, offset) in [0x14u16, 0x55, 0x5E, 0x3E, 0x3F, 0x40, 0x6F, 0x67, 0x77, 0]
            .into_iter()
            .enumerate()
        {
            sheet[index * 2..index * 2 + 2].copy_from_slice(&offset.to_le_bytes());
        }
        sheet[0x14..0x33].copy_from_slice(b"U.S. DEPARTMENT OF THE INTERIOR");
        sheet[0x55..0x5E].copy_from_slice(b"MPDOUKAS\0");
        sheet[0x5E..0x67].copy_from_slice(b"MPDOUKAS\0");
        sheet[0x67..0x77].copy_from_slice(b"01/10/9502/17/95");
        let mut source = super::super::header::word_for_dos(10);
        let header = Header::parse(&source).unwrap();
        source.truncate(usize::from(header.summary_page()) * PAGE);
        source.extend_from_slice(&sheet);
        let mut report = Report::default();
        let read = summary(&source, &header, &mut report).expect("a summary");
        assert_eq!(read.title, b"U.S. DEPARTMENT OF THE INTERIOR");
        assert_eq!(
            (read.author.as_slice(), read.operator.as_slice()),
            (&b"MPDOUKAS"[..], &b"MPDOUKAS"[..])
        );
        assert_eq!(
            (read.revised.as_slice(), read.created.as_slice()),
            (&b"02/17/95"[..], &b"01/10/95"[..])
        );
        assert!(report.tolerance.is_clean());

        // An offset into the table is a field that cannot be read.
        source[usize::from(header.summary_page()) * PAGE + 6] = 0;
        let mut report = Report::default();
        let read = summary(&source, &header, &mut report).expect("a summary");
        assert!(read.keywords.is_empty());
        assert_eq!(read.title, b"U.S. DEPARTMENT OF THE INTERIOR");
        assert_eq!(report.defects().collect::<Vec<_>>(), [Defect::Summary]);

        // So is a title field holding other bytes after its text, as when
        // a second offset table fills it.
        let at = usize::from(header.summary_page()) * PAGE;
        source[at + 6] = 0x3E;
        source[at + 0x14..at + 0x1C].copy_from_slice(&[b'@', 0, 0, 0, b'A', 0, 0, 0]);
        let mut report = Report::default();
        let read = summary(&source, &header, &mut report).expect("a summary");
        assert!(read.title.is_empty());
        assert_eq!(read.author, b"MPDOUKAS");
        assert_eq!(report.defects().collect::<Vec<_>>(), [Defect::Summary]);
    }
}
