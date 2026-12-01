//! Synthetic Word for MS-DOS files built from the layout the corpus shows,
//! lowered and read back through the Word 97 document model.

use super::header::PAGE;
use super::{Defect, Omission, lower};
use crate::package::SourceLimits;

/// One formatting run: the file offset past it and its stored group, or
/// `None` for the default properties.
type Fod = (u32, Option<Vec<u8>>);

/// A Word for MS-DOS file under construction.
#[derive(Debug, Default)]
pub(super) struct File {
    pub(super) text: Vec<u8>,
    pub(super) characters: Vec<Fod>,
    pub(super) paragraphs: Vec<Fod>,
    /// Footnote table entries: reference and text positions.
    pub(super) footnotes: Vec<(u32, u32)>,
    /// Division table entries: end position and stored group.
    pub(super) divisions: Vec<(u32, Option<Vec<u8>>)>,
    pub(super) summary: Option<Vec<u8>>,
    pub(super) code_page: u16,
}

fn pad(bytes: &mut Vec<u8>) {
    bytes.resize(bytes.len().next_multiple_of(PAGE), 0);
}

fn page_number(bytes: &[u8]) -> u16 {
    u16::try_from(bytes.len() / PAGE).unwrap()
}

/// Pack `runs`, which start at file offset 128, into formatted disk pages.
fn pack(runs: &[Fod]) -> Vec<u8> {
    let mut pages = Vec::new();
    let mut first = PAGE as u32;
    let mut index = 0;
    while index < runs.len() {
        let mut page = vec![0u8; PAGE];
        page[0..4].copy_from_slice(&first.to_le_bytes());
        let mut count = 0usize;
        let mut groups_start = PAGE - 1;
        while index < runs.len() {
            let (limit, group) = &runs[index];
            let group_len = group.as_ref().map_or(0, |group| group.len() + 1);
            if 4 + (count + 1) * 6 > groups_start - group_len {
                break;
            }
            let offset = match group {
                Some(group) => {
                    groups_start -= group_len;
                    page[groups_start] = u8::try_from(group.len()).unwrap();
                    page[groups_start + 1..groups_start + group_len].copy_from_slice(group);
                    u16::try_from(groups_start - 4).unwrap()
                },
                None => 0xFFFF,
            };
            let at = 4 + count * 6;
            page[at..at + 4].copy_from_slice(&limit.to_le_bytes());
            page[at + 4..at + 6].copy_from_slice(&offset.to_le_bytes());
            count += 1;
            first = *limit;
            index += 1;
        }
        page[PAGE - 1] = u8::try_from(count).unwrap();
        pages.extend(page);
    }
    pages
}

impl File {
    /// A one-division document of `text` whose paragraphs all use the
    /// default properties.
    pub(super) fn plain(text: &[u8]) -> Self {
        let end = PAGE as u32 + u32::try_from(text.len()).unwrap();
        Self {
            text: text.to_vec(),
            characters: vec![(end, None)],
            paragraphs: vec![(end, None)],
            ..Self::default()
        }
    }

    pub(super) fn build(&self) -> Vec<u8> {
        let mut bytes = vec![0u8; PAGE];
        bytes.extend_from_slice(&self.text);
        let text_end = u32::try_from(bytes.len()).unwrap();
        pad(&mut bytes);
        bytes.extend(pack(&self.characters));
        let paragraph = page_number(&bytes);
        bytes.extend(pack(&self.paragraphs));
        let footnote = page_number(&bytes);
        if !self.footnotes.is_empty() {
            let count = u16::try_from(self.footnotes.len()).unwrap();
            bytes.extend_from_slice(&count.to_le_bytes());
            bytes.extend_from_slice(&count.to_le_bytes());
            for (reference, text) in &self.footnotes {
                bytes.extend_from_slice(&reference.to_le_bytes());
                bytes.extend_from_slice(&text.to_le_bytes());
            }
            pad(&mut bytes);
        }
        let division = page_number(&bytes);
        let mut locations = Vec::new();
        for (_, group) in &self.divisions {
            locations.push(group.as_ref().map(|group| {
                let at = u32::try_from(bytes.len()).unwrap();
                bytes.push(u8::try_from(group.len()).unwrap());
                bytes.extend_from_slice(group);
                at
            }));
        }
        pad(&mut bytes);
        let division_table = page_number(&bytes);
        if !self.divisions.is_empty() {
            let count = u16::try_from(self.divisions.len()).unwrap();
            bytes.extend_from_slice(&count.to_le_bytes());
            bytes.extend_from_slice(&count.to_le_bytes());
            for ((end, _), location) in self.divisions.iter().zip(&locations) {
                bytes.extend_from_slice(&end.to_le_bytes());
                bytes.extend_from_slice(&0u16.to_le_bytes());
                bytes.extend_from_slice(&location.unwrap_or(u32::MAX).to_le_bytes());
            }
            pad(&mut bytes);
        }
        let page_table = page_number(&bytes);
        let summary = page_number(&bytes);
        if let Some(sheet) = &self.summary {
            bytes.extend_from_slice(sheet);
            pad(&mut bytes);
        }
        bytes[0..2].copy_from_slice(&0xBE31u16.to_le_bytes());
        bytes[4..6].copy_from_slice(&0xAB00u16.to_le_bytes());
        bytes[14..18].copy_from_slice(&text_end.to_le_bytes());
        for (index, page) in [
            paragraph,
            footnote,
            division,
            division_table,
            page_table,
            summary,
        ]
        .into_iter()
        .enumerate()
        {
            bytes[18 + index * 2..20 + index * 2].copy_from_slice(&page.to_le_bytes());
        }
        bytes[0x1E..0x28].copy_from_slice(b"NORMAL.STY");
        bytes[0x7E..0x80].copy_from_slice(&self.code_page.to_le_bytes());
        bytes
    }
}

/// The main-text paragraphs of `document`, one line each.
fn body(document: &crate::Document) -> String {
    document
        .body_paragraphs()
        .map(|paragraph| format!("{}\n", paragraph.unwrap()))
        .collect()
}

/// Lower `bytes` and read the lowered streams back as a Word 97 document.
pub(super) fn read(bytes: &[u8]) -> (crate::Document, super::Lowered) {
    let lowered = lower(bytes, SourceLimits::default()).expect("the file lowers");
    let mut writer = litchi_cfb::writer::OleWriter::new();
    writer
        .create_stream_owned(&["WordDocument"], lowered.word_document.clone())
        .unwrap();
    writer
        .create_stream_owned(&["1Table"], lowered.table.clone())
        .unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let package = crate::Package::from_bytes(output.get_ref()).expect("the lowered streams read");
    (package.document(), lowered)
}

/// The omitted formatting kinds `lowered` records.
fn omissions(lowered: &super::Lowered) -> Vec<Omission> {
    defects(lowered)
        .into_iter()
        .filter_map(|defect| match defect {
            Defect::Omitted(omission) => Some(omission),
            _ => None,
        })
        .collect()
}

fn defects(lowered: &super::Lowered) -> Vec<Defect> {
    lowered
        .tolerance
        .defects()
        .iter()
        .filter_map(|tolerated| match tolerated.defect {
            crate::leniency::Defect::Write(defect) => Some(defect),
            _ => None,
        })
        .collect()
}

#[test]
fn reads_paragraphs_from_carriage_return_line_feed_pairs() {
    let file = File::plain(b"First line\r\nSecond\tline\x0bwrapped\r\n\x0c");
    let (document, lowered) = read(&file.build());
    let text = document.text().unwrap();
    assert!(
        text.starts_with("First line\rSecond\tline\x0bwrapped\r"),
        "{text:?}"
    );
    assert_eq!(lowered.version, super::Version::WordForDos);
    assert!(omissions(&lowered).is_empty());
    assert!(defects(&lowered).is_empty(), "{:?}", defects(&lowered));
}

#[test]
fn decodes_the_header_code_page() {
    let mut file = File::plain(b"caf\x82 \xe9\r\n");
    file.code_page = 850;
    let (document, _) = read(&file.build());
    assert!(document.text().unwrap().starts_with("café Ú"));
    file.code_page = 437;
    let (document, _) = read(&file.build());
    assert!(document.text().unwrap().starts_with("café Θ"));
    file.code_page = 1252;
    let (_, lowered) = read(&file.build());
    assert_eq!(defects(&lowered), [Defect::CodePage]);
}

#[test]
fn moves_running_heads_into_header_stories_and_reads_page_numbers() {
    let source = b"Header text\r\nPage \x01\r\nBody\r\n";
    let mut file = File::plain(source);
    let base = PAGE as u32;
    // A header on odd and even pages, then a footer on every page.
    let mut header = vec![0x3C, 0x00, 0x1E, 0x00];
    header.extend([0; 12]);
    header.push(0x06);
    let mut footer = header.clone();
    footer[16] = 0x0F;
    file.paragraphs = vec![
        (base + 13, Some(header)),
        (base + 21, Some(footer)),
        (base + 27, None),
    ];
    file.characters = vec![
        (base + 18, None),
        (base + 19, Some(vec![0x00, 0x00, 0x18, 0x40])),
        (base + 27, None),
    ];
    let (document, lowered) = read(&file.build());
    let text = body(&document);
    assert!(
        !text.contains("Header text"),
        "running heads leave the body: {text:?}"
    );
    assert!(text.starts_with("Body"), "{text:?}");
    let headers = document.headers_footers().unwrap();
    let all: String = headers.iter().map(|story| story.text()).collect();
    assert!(all.contains("Header text"), "{all:?}");
    assert!(all.contains("PAGE"), "{all:?}");
    assert!(defects(&lowered).is_empty(), "{:?}", defects(&lowered));
}

#[test]
fn reads_footnotes_after_the_main_text() {
    let main = b"See\x05 here\r\n";
    let note = b"\x05 The note.\r\n";
    let mut text = main.to_vec();
    text.extend_from_slice(note);
    let mut file = File::plain(&text);
    let main_len = u32::try_from(main.len()).unwrap();
    let total = u32::try_from(text.len()).unwrap();
    file.footnotes = vec![(3, main_len), (total, total)];
    let (document, lowered) = read(&file.build());
    let text = body(&document);
    assert!(!text.contains("The note"), "{text:?}");
    let notes = document.footnotes().unwrap();
    assert_eq!(notes.len(), 1);
    assert!(notes[0].text().contains("The note."));
    assert!(defects(&lowered).is_empty(), "{:?}", defects(&lowered));
}

#[test]
fn reads_divisions_and_their_page_layout() {
    let text = b"One\r\n\x0cTwo\r\n\x0c";
    let mut file = File::plain(text);
    let mut sep = vec![0xD2, 0x02];
    sep.extend(15840u16.to_le_bytes());
    sep.extend(12240u16.to_le_bytes());
    sep.extend(0xFFFFu16.to_le_bytes());
    sep.extend(1440u16.to_le_bytes());
    sep.extend(12960u16.to_le_bytes());
    sep.extend(1440u16.to_le_bytes());
    sep.extend(9360u16.to_le_bytes());
    file.divisions = vec![(6, Some(sep)), (12, Some(vec![0xD5])), (13, None)];
    let (document, lowered) = read(&file.build());
    let sections = document.sections();
    assert_eq!(sections.len(), 2);
    // The division marks end their sections; they are not paragraphs.
    assert_eq!(body(&document), "One\nTwo\n");
    assert_eq!(omissions(&lowered), [Omission::DivisionFormat]);
}

/// A footnote reference that lands on a paragraph end is not kept as a
/// reference, so its footnote would have none: the table is dropped and the
/// footnote text stays at the end of the main text.
#[test]
fn a_footnote_whose_reference_is_on_a_paragraph_end_keeps_its_text() {
    let main = b"See here\r\nMore\r\n";
    let note = b"\x05 The note.\r\n";
    let mut text = main.to_vec();
    text.extend_from_slice(note);
    let mut file = File::plain(&text);
    let main_len = u32::try_from(main.len()).unwrap();
    let total = u32::try_from(text.len()).unwrap();
    // cp 8 is the carriage return ending "See here".
    file.footnotes = vec![(8, main_len), (total, total)];
    let (document, lowered) = read(&file.build());
    assert!(document.footnotes().unwrap().is_empty());
    let text = body(&document);
    assert!(text.contains("See here\nMore\n"), "{text:?}");
    assert!(text.contains("The note."), "{text:?}");
    assert_eq!(defects(&lowered), [Defect::FootnoteTable]);
}

/// The same for a reference inside a running head, which moves to the
/// header story.
#[test]
fn a_footnote_whose_reference_is_in_a_running_head_keeps_its_text() {
    let main = b"Head\x05\r\nBody\r\n";
    let note = b"\x05 Note text.\r\n";
    let mut text = main.to_vec();
    text.extend_from_slice(note);
    let mut file = File::plain(&text);
    let base = PAGE as u32;
    let main_len = u32::try_from(main.len()).unwrap();
    let total = u32::try_from(text.len()).unwrap();
    let mut head = vec![0x3C, 0x00, 0x1E, 0x00];
    head.extend([0; 12]);
    head.push(0x06);
    file.paragraphs = vec![(base + 7, Some(head)), (base + total, None)];
    file.footnotes = vec![(4, main_len), (total, total)];
    let (document, lowered) = read(&file.build());
    assert!(document.footnotes().unwrap().is_empty());
    let text = body(&document);
    assert!(text.contains("Note text."), "{text:?}");
    assert!(!text.contains("Head"), "{text:?}");
    assert_eq!(defects(&lowered), [Defect::FootnoteTable]);
}

/// A division mark right after a paragraph end ends that paragraph: the
/// paragraph keeps its own properties, and the next one is not given the
/// mark's.
#[test]
fn a_division_mark_after_a_paragraph_end_ends_that_paragraph() {
    use crate::parts::pap::Justification;
    let text = b"Centred\r\n\x0cNext\r\n\x0c";
    let mut file = File::plain(text);
    let base = PAGE as u32;
    file.paragraphs = vec![
        (base + 9, Some(vec![0x3C, 0x01])),
        (base + 10, Some(vec![0x3C, 0x03])),
        (base + 17, None),
    ];
    file.divisions = vec![(10, None), (17, None), (18, None)];
    let (document, _) = read(&file.build());
    assert_eq!(document.sections().len(), 2);
    let paragraphs: Vec<_> = document
        .paragraphs()
        .unwrap()
        .into_iter()
        .map(|paragraph| {
            (
                paragraph.text().unwrap().to_string(),
                paragraph.properties().justification,
            )
        })
        .collect();
    assert_eq!(
        paragraphs,
        [
            ("Centred".to_string(), Justification::Center),
            ("Next".to_string(), Justification::Left)
        ],
        "{paragraphs:?}"
    );
}

/// All-zero entries pad a tab table; they are not tab stops.
#[test]
fn zero_padded_tab_slots_are_not_tabs() {
    let mut group = vec![0x3C, 0x00, 0x1E, 0x00];
    group.extend([0; 18]);
    group.extend(1440u16.to_le_bytes());
    group.extend([0, 0]);
    group.extend(2880u16.to_le_bytes());
    group.extend([2, 0]);
    group.extend([0; 16]);
    let mut file = File::plain(b"A\tB\tC\r\n");
    file.paragraphs = vec![(PAGE as u32 + 8, Some(group))];
    let (document, lowered) = read(&file.build());
    let paragraphs = document.paragraphs().unwrap();
    let tabs = &paragraphs[0].properties().tab_stops;
    assert_eq!(tabs.len(), 2, "{tabs:?}");
    assert!(defects(&lowered).is_empty(), "{:?}", defects(&lowered));
}

#[test]
fn inconsistent_tables_read_as_absent_and_are_recorded() {
    let mut file = File::plain(b"Text\r\nnote\r\n");
    // The footnote references lie past their own text.
    file.footnotes = vec![(9, 6), (12, 12)];
    file.divisions = vec![(8, None), (4, None)];
    let (document, lowered) = read(&file.build());
    assert!(document.text().unwrap().contains("note"));
    let found = defects(&lowered);
    assert!(found.contains(&Defect::FootnoteTable), "{found:?}");
    assert!(found.contains(&Defect::DivisionTable), "{found:?}");
}

#[test]
fn styled_text_records_the_external_style_sheet() {
    let mut file = File::plain(b"Styled\r\n");
    file.paragraphs = vec![(PAGE as u32 + 8, Some(vec![0x65]))];
    let (_, lowered) = read(&file.build());
    assert_eq!(omissions(&lowered), [Omission::StyleSheet]);
}

#[test]
fn reads_the_summary_sheet_as_metadata() {
    let mut sheet = Vec::new();
    for offset in [18u16, 25, 29, 30, 31, 46, 48, 56, 64] {
        sheet.extend_from_slice(&offset.to_le_bytes());
    }
    sheet.extend_from_slice(b"622agd\0JDM\0\0\0Revised agenda\x002\x0008/26/8908/01/88");
    sheet.extend_from_slice(&8u32.to_le_bytes());
    let mut file = File::plain(b"Text\r\n");
    file.summary = Some(sheet);
    let (_, lowered) = read(&file.build());
    assert_eq!(lowered.metadata.title.as_deref(), Some("622agd"));
    assert_eq!(lowered.metadata.author.as_deref(), Some("JDM"));
    assert_eq!(
        lowered
            .metadata
            .modified
            .map(|modified| modified.to_string()),
        Some("1989-08-26T00:00:00".to_string())
    );
    assert_eq!(
        lowered.metadata.created.map(|created| created.to_string()),
        Some("1988-08-01T00:00:00".to_string())
    );
}

#[test]
fn the_text_budget_is_charged_before_lowering() {
    let file = File::plain(&vec![b'a'; 4000]);
    let limits = SourceLimits::builder()
        .max_aggregate_bytes(8000)
        .unwrap()
        .build()
        .unwrap();
    match lower(&file.build(), limits) {
        Err(crate::package::Error::Limit { .. }) => {},
        other => panic!("expected a limit error, got {other:?}"),
    }
}

fn limited(bytes: usize) -> SourceLimits {
    SourceLimits::builder()
        .max_aggregate_bytes(bytes)
        .unwrap()
        .build()
        .unwrap()
}

fn assert_limited(bytes: &[u8], limits: SourceLimits) {
    match lower(bytes, limits) {
        Err(crate::package::Error::Limit { .. }) => {},
        other => panic!("expected a limit error, got {other:?}"),
    }
}

/// The budget a plain document of `len` text bytes stays within, with room
/// for its tables.
fn plain_budget(len: usize) -> SourceLimits {
    let limits = limited(len * 16 + 64 * 1024);
    let plain = File::plain(&vec![b'a'; len]).build();
    lower(&plain, limits).expect("the plain document fits its budget");
    limits
}

#[test]
fn formatting_runs_are_charged_before_they_are_read() {
    let len = 4000;
    let limits = plain_budget(len);
    let mut file = File::plain(&vec![b'a'; len]);
    let base = PAGE as u32;
    let len_u32 = u32::try_from(len).unwrap();
    file.characters = (1..=len_u32)
        .map(|end| (base + end, Some(vec![0, u8::try_from(end % 2).unwrap()])))
        .collect();
    assert_limited(&file.build(), limits);
}

#[test]
fn division_tables_are_charged_before_they_are_read() {
    let len = 4000;
    let limits = plain_budget(len);
    let mut file = File::plain(&vec![b'a'; len]);
    let len_u32 = u32::try_from(len).unwrap();
    file.divisions = (1..=len_u32).map(|end| (end, None)).collect();
    assert_limited(&file.build(), limits);
}

#[test]
fn footnote_tables_are_charged_before_they_are_read() {
    let len = 8000;
    let limits = plain_budget(len);
    let mut text = vec![b'a'; len / 2];
    text.extend(std::iter::repeat_n(b"\x05\r\n".as_slice(), len / 6).flatten());
    let mut file = File::plain(&text);
    let half = u32::try_from(len / 2).unwrap();
    let total = u32::try_from(text.len()).unwrap();
    let notes = u32::try_from(len / 6).unwrap();
    file.footnotes = (0..notes).map(|index| (index, half + index * 3)).collect();
    file.footnotes.push((total, total));
    assert_limited(&file.build(), limits);
}

#[test]
fn windows_write_is_refused() {
    let mut bytes = File::plain(b"Text\r\n").build();
    bytes[0x60] = 1;
    assert!(lower(&bytes, SourceLimits::default()).is_err());
}
