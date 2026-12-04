//! Word 6.0 and Word 95 documents read through the Word 97 document model.
//!
//! The synthetic documents are built from the Word 6.0 binary layout: the
//! Word 6 FIB, 8-bit text, one-byte SPRMs, two-byte bin-table page numbers,
//! 7-byte PAPX `BX` entries and the 8-byte `STD` base.

use std::io::Cursor;
use std::path::Path;

use litchi_doc::word6::{Defect, Omission, Version};
use litchi_doc::{Error, OpenOptions, Package, Password};

/// `fcMin` of every synthetic document.
const TEXT_START: usize = 0x300;

/// One paragraph: its 8-bit text (ending in a paragraph or cell mark), its
/// Word 6 style index and its Word 6 paragraph SPRMs.
struct Para {
    text: Vec<u8>,
    istd: u16,
    sprms: Vec<u8>,
}

/// A Word 6.0 document under construction.
struct Word6 {
    nfib: u16,
    lid: u16,
    flags: u16,
    chse: u16,
    /// `chseTables`, the character set of style names and other table
    /// strings.
    chse_tables: u16,
    /// The stored name of user style 11.
    quote_name: &'static [u8],
    paragraphs: Vec<Para>,
    /// Character runs as (start, end, Word 6 SPRMs) in text offsets.
    runs: Vec<(usize, usize, Vec<u8>)>,
    /// Fonts as (character set, name).
    fonts: Vec<(u8, &'static str)>,
    /// Section SPRMs.
    section: Vec<u8>,
    /// Header stories (each ending in a paragraph mark) and the section's
    /// `grpfIhdt`.
    headers: Option<(u8, Vec<Vec<u8>>)>,
    /// Lay the text out as two pieces in reverse file order, the second one
    /// carrying this piece modifier.
    fast_saved: Option<u16>,
    /// Leave the CHPX bin table one page short of `cpnBteChp`.
    short_bin_table: bool,
    /// Store a Word 6 metafile picture with this many payload bytes after
    /// the text; run SPRMs name it with the location [`PICTURE`].
    picture: Option<usize>,
    /// List the whole text this many times in a piece table of pieces that
    /// all share the same bytes.
    repeated_pieces: Option<usize>,
    /// List the CHPX page this many times in its bin table.
    chp_listings: usize,
    /// Add two user styles (indexes 12 and 13) based on each other, the
    /// second named like style 11.
    style_cycle: bool,
    /// A raw Word 6 `SttbfAssoc` (FIB pair 32).
    associated: Option<Vec<u8>>,
    /// A `\u{5}SummaryInformation` stream.
    summary: Option<Vec<u8>>,
    /// Paragraph SPRMs of the user style "Quote" (index 11).
    quote_sprms: Vec<u8>,
}

/// The placeholder picture location in run SPRMs; the builder replaces it
/// with the stored picture's `WordDocument` offset.
const PICTURE: [u8; 4] = [0xEE; 4];

impl Word6 {
    fn new() -> Self {
        Self {
            nfib: 0x0065,
            lid: 0x0409,
            flags: 0,
            chse: 0,
            chse_tables: 0,
            quote_name: b"Quote",
            paragraphs: Vec::new(),
            runs: Vec::new(),
            fonts: vec![(0, "Times New Roman"), (2, "Symbol")],
            section: Vec::new(),
            headers: None,
            fast_saved: None,
            short_bin_table: false,
            picture: None,
            repeated_pieces: None,
            style_cycle: false,
            chp_listings: 1,
            associated: None,
            summary: None,
            quote_sprms: Vec::new(),
        }
    }

    fn paragraph(mut self, text: &[u8], istd: u16, sprms: &[u8]) -> Self {
        self.paragraphs.push(Para {
            text: text.to_vec(),
            istd,
            sprms: sprms.to_vec(),
        });
        self
    }

    fn section(mut self, sprms: &[u8]) -> Self {
        self.section.extend_from_slice(sprms);
        self
    }

    fn run(mut self, start: usize, end: usize, sprms: &[u8]) -> Self {
        self.runs.push((start, end, sprms.to_vec()));
        self
    }

    fn text(&self) -> Vec<u8> {
        let mut text: Vec<u8> = self
            .paragraphs
            .iter()
            .flat_map(|p| p.text.clone())
            .collect();
        if let Some((_, stories)) = &self.headers {
            for story in stories {
                text.extend_from_slice(story);
            }
            text.push(b'\r');
        }
        text
    }

    fn main_len(&self) -> usize {
        self.paragraphs.iter().map(|p| p.text.len()).sum()
    }

    /// The Word 6 `STSH`: Normal, Default Paragraph Font and a user
    /// paragraph style "Quote" (index 11) based on Normal that sets italic.
    fn stylesheet(style_cycle: bool, quote_name: &[u8], quote_sprms: &[u8]) -> Vec<u8> {
        let std = |sti: u16, kind: u16, base: u16, next: u16, name: &[u8], upx: &[&[u8]]| {
            let mut std = Vec::new();
            std.extend_from_slice(&sti.to_le_bytes());
            std.extend_from_slice(&(kind | (base << 4)).to_le_bytes());
            std.extend_from_slice(&(u16::try_from(upx.len()).unwrap() | (next << 4)).to_le_bytes());
            std.extend_from_slice(&0u16.to_le_bytes());
            std.push(u8::try_from(name.len()).unwrap());
            std.extend_from_slice(name);
            std.push(0);
            for group in upx {
                if std.len() % 2 == 1 {
                    std.push(0);
                }
                std.extend_from_slice(&u16::try_from(group.len()).unwrap().to_le_bytes());
                std.extend_from_slice(group);
            }
            std
        };
        let mut styles: Vec<Option<Vec<u8>>> = vec![None; if style_cycle { 14 } else { 12 }];
        // Built-in styles may be stored unnamed; Normal is.
        styles[0] = Some(std(0, 1, 0x0FFF, 0, b"", &[&[0, 0], &[]]));
        styles[10] = Some(std(65, 2, 0x0FFF, 10, b"Default Paragraph Font", &[&[]]));
        let quote_paragraph: Vec<u8> = [11, 0].iter().chain(quote_sprms).copied().collect();
        styles[11] = Some(std(
            0x0FFE,
            1,
            0,
            11,
            quote_name,
            &[&quote_paragraph, &[86, 1]],
        ));
        if style_cycle {
            styles[12] = Some(std(0x0FFE, 1, 13, 12, b"Left", &[&[12, 0], &[]]));
            // Also a second "Quote".
            styles[13] = Some(std(0x0FFE, 1, 12, 13, b"Quote", &[&[13, 0], &[]]));
        }
        let count = u16::try_from(styles.len()).unwrap();
        let mut stsh = Vec::new();
        stsh.extend_from_slice(&14u16.to_le_bytes());
        for value in [count, 8, 1, 0x5B, 11, 0, 0] {
            stsh.extend_from_slice(&value.to_le_bytes());
        }
        for style in styles {
            match style {
                Some(std) => {
                    stsh.extend_from_slice(&u16::try_from(std.len()).unwrap().to_le_bytes());
                    stsh.extend_from_slice(&std);
                },
                None => stsh.extend_from_slice(&0u16.to_le_bytes()),
            }
        }
        stsh
    }

    fn font_table(&self) -> Vec<u8> {
        let mut body = Vec::new();
        for (charset, name) in &self.fonts {
            let mut ffn = vec![0x12, 0x90, 0x01, *charset, 0];
            ffn.extend_from_slice(name.as_bytes());
            ffn.push(0);
            body.push(u8::try_from(ffn.len()).unwrap());
            body.extend_from_slice(&ffn);
        }
        let mut table = u16::try_from(body.len() + 2)
            .unwrap()
            .to_le_bytes()
            .to_vec();
        table.extend_from_slice(&body);
        table
    }

    /// The Word 6 `WordDocument` stream.
    fn word_document(&self) -> Vec<u8> {
        let text = self.text();
        let mut stream = vec![0u8; TEXT_START];
        // In a fast-saved file the two halves of the text are stored in
        // reverse order.
        let split = self.main_len() / 2;
        let file_order: Vec<u8> = if self.fast_saved.is_some() {
            [&text[split..], &text[..split]].concat()
        } else {
            text.clone()
        };
        let fc_of = |offset: usize| -> usize {
            if self.fast_saved.is_some() {
                if offset < split {
                    TEXT_START + text.len() - split + offset
                } else {
                    TEXT_START + offset - split
                }
            } else {
                TEXT_START + offset
            }
        };
        stream.extend_from_slice(&file_order);
        let text_end = stream.len();
        let picture_at = self.picture.map(|payload| {
            let at = stream.len();
            let mut header = [0u8; 0x3A];
            header[0..4].copy_from_slice(&u32::try_from(0x3A + payload).unwrap().to_le_bytes());
            header[4..6].copy_from_slice(&0x3Au16.to_le_bytes());
            // MM_ANISOTROPIC, 1 x 1 inch, a 1 x 1 inch goal size.
            header[6..8].copy_from_slice(&8u16.to_le_bytes());
            header[8..10].copy_from_slice(&2540u16.to_le_bytes());
            header[10..12].copy_from_slice(&2540u16.to_le_bytes());
            header[0x1C..0x1E].copy_from_slice(&1440u16.to_le_bytes());
            header[0x1E..0x20].copy_from_slice(&1440u16.to_le_bytes());
            header[0x20..0x22].copy_from_slice(&1000u16.to_le_bytes());
            header[0x22..0x24].copy_from_slice(&1000u16.to_le_bytes());
            stream.extend_from_slice(&header);
            // A WMF header ([MS-WMF] 2.3.2.2) padded with zero words.
            let words = u32::try_from(payload / 2).unwrap();
            let mut wmf = vec![1, 0, 9, 0, 0, 3];
            wmf.extend_from_slice(&words.to_le_bytes());
            wmf.extend_from_slice(&[0, 0, 3, 0, 0, 0, 0, 0]);
            wmf.resize(payload, 0);
            stream.extend_from_slice(&wmf);
            u32::try_from(at).unwrap()
        });

        // CHPX page: the listed runs, each mapped to its file positions.
        pad_to_page(&mut stream);
        let chp_page = stream.len() / 512;
        let mut runs: Vec<(usize, usize, Vec<u8>)> = Vec::new();
        for (start, end, sprms) in &self.runs {
            let mut sprms = sprms.clone();
            if let Some(at) = sprms.windows(4).position(|window| window == PICTURE) {
                sprms[at..at + 4].copy_from_slice(&picture_at.unwrap().to_le_bytes());
            }
            runs.push((fc_of(*start), fc_of(*end - 1) + 1, sprms));
        }
        runs.sort_by_key(|run| run.0);
        let mut page = [0u8; 512];
        let mut boundaries = vec![TEXT_START];
        let mut entries: Vec<Option<Vec<u8>>> = Vec::new();
        let mut cursor = TEXT_START;
        for (start, end, sprms) in &runs {
            if *start > cursor {
                boundaries.push(*start);
                entries.push(None);
            }
            boundaries.push(*end);
            entries.push(Some(sprms.clone()));
            cursor = *end;
        }
        if cursor < text_end {
            boundaries.push(text_end);
            entries.push(None);
        }
        let count = entries.len();
        for (index, fc) in boundaries.iter().enumerate() {
            page[index * 4..index * 4 + 4]
                .copy_from_slice(&u32::try_from(*fc).unwrap().to_le_bytes());
        }
        page[511] = u8::try_from(count).unwrap();
        let mut top = 510usize;
        for (index, entry) in entries.iter().enumerate() {
            if let Some(sprms) = entry {
                top = (top - sprms.len() - 1) & !1;
                page[top] = u8::try_from(sprms.len()).unwrap();
                page[top + 1..top + 1 + sprms.len()].copy_from_slice(sprms);
                page[(count + 1) * 4 + index] = u8::try_from(top / 2).unwrap();
            }
        }
        stream.extend_from_slice(&page);
        let chp_bounds = (boundaries[0], *boundaries.last().unwrap());

        // PAPX page: one entry per paragraph, in file order.
        let pap_page = stream.len() / 512;
        let header_paragraph = Para {
            text: Vec::new(),
            istd: 0,
            sprms: Vec::new(),
        };
        let mut paragraph_ranges = Vec::new();
        let mut offset = 0usize;
        for paragraph in &self.paragraphs {
            let end = offset + paragraph.text.len();
            paragraph_ranges.push((fc_of(offset), fc_of(end - 1) + 1, paragraph));
            offset = end;
        }
        if let Some((_, stories)) = &self.headers {
            let start = offset;
            let len: usize = stories.iter().map(Vec::len).sum::<usize>() + 1;
            paragraph_ranges.push((fc_of(start), fc_of(start + len - 1) + 1, &header_paragraph));
        }
        paragraph_ranges.sort_by_key(|range| range.0);
        let mut page = [0u8; 512];
        let count = paragraph_ranges.len();
        for (index, (start, _, _)) in paragraph_ranges.iter().enumerate() {
            page[index * 4..index * 4 + 4]
                .copy_from_slice(&u32::try_from(*start).unwrap().to_le_bytes());
        }
        let last_end = paragraph_ranges.last().unwrap().1;
        page[count * 4..count * 4 + 4]
            .copy_from_slice(&u32::try_from(last_end).unwrap().to_le_bytes());
        page[511] = u8::try_from(count).unwrap();
        let mut top = 510usize;
        for (index, (_, _, paragraph)) in paragraph_ranges.iter().enumerate() {
            let body = 2 + paragraph.sprms.len();
            let words = body.div_ceil(2);
            top = (top - 1 - words * 2) & !1;
            page[top] = u8::try_from(words).unwrap();
            page[top + 1..top + 3].copy_from_slice(&paragraph.istd.to_le_bytes());
            page[top + 3..top + 3 + paragraph.sprms.len()].copy_from_slice(&paragraph.sprms);
            page[(count + 1) * 4 + index * 7] = u8::try_from(top / 2).unwrap();
        }
        stream.extend_from_slice(&page);
        let pap_bounds = (paragraph_ranges[0].0, last_end);

        // Tables.
        let mut pointers = [(0u32, 0u32); 62];
        let mut put = |stream: &mut Vec<u8>, index: usize, bytes: &[u8]| {
            pointers[index] = (
                u32::try_from(stream.len()).unwrap(),
                u32::try_from(bytes.len()).unwrap(),
            );
            stream.extend_from_slice(bytes);
        };
        put(
            &mut stream,
            1,
            &Self::stylesheet(self.style_cycle, self.quote_name, &self.quote_sprms),
        );
        if let Some(associated) = &self.associated {
            put(&mut stream, 32, associated);
        }
        let fonts = self.font_table();
        put(&mut stream, 15, &fonts);
        let bin = |bounds: (usize, usize), page: usize| {
            let mut table = Vec::new();
            table.extend_from_slice(&u32::try_from(bounds.0).unwrap().to_le_bytes());
            table.extend_from_slice(&u32::try_from(bounds.1).unwrap().to_le_bytes());
            table.extend_from_slice(&u16::try_from(page).unwrap().to_le_bytes());
            table
        };
        if !self.short_bin_table {
            let mut table = Vec::new();
            for _ in 0..self.chp_listings {
                table.extend_from_slice(&u32::try_from(chp_bounds.0).unwrap().to_le_bytes());
            }
            table.extend_from_slice(&u32::try_from(chp_bounds.1).unwrap().to_le_bytes());
            for _ in 0..self.chp_listings {
                table.extend_from_slice(&u16::try_from(chp_page).unwrap().to_le_bytes());
            }
            put(&mut stream, 12, &table);
        }
        put(&mut stream, 13, &bin(pap_bounds, pap_page));
        // Section properties and the section table.
        let sepx_at = stream.len();
        let mut section = self.section.clone();
        if let Some((flags, _)) = &self.headers {
            section.extend_from_slice(&[153, *flags]);
        }
        stream.extend_from_slice(&u16::try_from(section.len()).unwrap().to_le_bytes());
        stream.extend_from_slice(&section);
        let main = u32::try_from(self.main_len()).unwrap();
        let mut sed = Vec::new();
        sed.extend_from_slice(&0u32.to_le_bytes());
        sed.extend_from_slice(&(main + 1).to_le_bytes());
        sed.extend_from_slice(&0u16.to_le_bytes());
        sed.extend_from_slice(&u32::try_from(sepx_at).unwrap().to_le_bytes());
        sed.extend_from_slice(&[0; 6]);
        put(&mut stream, 6, &sed);
        // An 84-byte Word 6 DOP: no separator stories.
        put(&mut stream, 31, &[0; 84]);
        let mut header_len = 0usize;
        if let Some((_, stories)) = &self.headers {
            let mut cps = Vec::new();
            let mut cp = 0u32;
            for story in stories {
                cps.extend_from_slice(&cp.to_le_bytes());
                cp += u32::try_from(story.len()).unwrap();
            }
            cps.extend_from_slice(&cp.to_le_bytes());
            cps.extend_from_slice(&(cp + 3).to_le_bytes());
            header_len = usize::try_from(cp).unwrap() + 1;
            put(&mut stream, 11, &cps);
        }
        if let Some(count) = self.repeated_pieces {
            let len = u32::try_from(text.len()).unwrap();
            let pieces = u32::try_from(count).unwrap();
            let mut clx = vec![0x02];
            clx.extend_from_slice(&(4 + 12 * pieces).to_le_bytes());
            for index in 0..=pieces {
                clx.extend_from_slice(&(index * len).to_le_bytes());
            }
            for _ in 0..pieces {
                clx.extend_from_slice(&0u16.to_le_bytes());
                clx.extend_from_slice(&u32::try_from(TEXT_START).unwrap().to_le_bytes());
                clx.extend_from_slice(&0u16.to_le_bytes());
            }
            put(&mut stream, 33, &clx);
        }
        if let Some(prm) = self.fast_saved {
            let mut clx = vec![0x02];
            clx.extend_from_slice(&28u32.to_le_bytes());
            let total = u32::try_from(text.len()).unwrap();
            let split32 = u32::try_from(split).unwrap();
            for cp in [0, split32, total] {
                clx.extend_from_slice(&cp.to_le_bytes());
            }
            for (fc, piece_prm) in [(fc_of(0), 0u16), (fc_of(split), prm)] {
                clx.extend_from_slice(&0u16.to_le_bytes());
                clx.extend_from_slice(&u32::try_from(fc).unwrap().to_le_bytes());
                clx.extend_from_slice(&piece_prm.to_le_bytes());
            }
            put(&mut stream, 33, &clx);
        }

        // The FIB.
        let set16 = |stream: &mut Vec<u8>, at: usize, value: u16| {
            stream[at..at + 2].copy_from_slice(&value.to_le_bytes());
        };
        let set32 = |stream: &mut Vec<u8>, at: usize, value: u32| {
            stream[at..at + 4].copy_from_slice(&value.to_le_bytes());
        };
        set16(&mut stream, 0, 0xA5DC);
        set16(&mut stream, 2, self.nfib);
        set16(&mut stream, 6, self.lid);
        set16(
            &mut stream,
            0x0A,
            self.flags | if self.fast_saved.is_some() { 0x0004 } else { 0 },
        );
        set16(&mut stream, 0x14, self.chse);
        set16(&mut stream, 0x16, self.chse_tables);
        set32(&mut stream, 0x18, u32::try_from(TEXT_START).unwrap());
        set32(&mut stream, 0x1C, u32::try_from(text_end).unwrap());
        let length = u32::try_from(stream.len()).unwrap();
        set32(&mut stream, 0x20, length);
        set32(&mut stream, 0x34, main);
        set32(&mut stream, 0x3C, u32::try_from(header_len).unwrap());
        for (index, (fc, lcb)) in pointers.iter().enumerate() {
            let at = if index < 38 {
                0x58 + index * 8
            } else {
                0x192 + (index - 38) * 8
            };
            set32(&mut stream, at, *fc);
            set32(&mut stream, at + 4, *lcb);
        }
        set16(&mut stream, 0x18A, u16::try_from(chp_page).unwrap());
        set16(&mut stream, 0x18C, u16::try_from(pap_page).unwrap());
        set16(&mut stream, 0x18E, 1);
        set16(&mut stream, 0x190, 1);
        stream
    }

    /// The compound file.
    fn build(&self) -> Vec<u8> {
        let mut writer = litchi_cfb::OleWriter::new();
        writer
            .create_stream(&["WordDocument"], &self.word_document())
            .unwrap();
        if let Some(summary) = &self.summary {
            writer
                .create_stream(&["\u{5}SummaryInformation"], summary)
                .unwrap();
        }
        let mut out = Cursor::new(Vec::new());
        writer.write_to(&mut out).unwrap();
        out.into_inner()
    }

    fn open(&self) -> Package {
        Package::from_bytes(&self.build()).unwrap()
    }
}

fn pad_to_page(stream: &mut Vec<u8>) {
    stream.resize(stream.len().next_multiple_of(512), 0);
}

/// Every repair a read recorded that is not a Word 6.0/95 lowering entry.
fn word97_repairs(package: &Package) -> Vec<litchi_doc::ToleratedDefect> {
    package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .copied()
        .filter(|defect| !matches!(defect.defect, litchi_doc::Defect::Word6(_)))
        .collect()
}

fn word6_defects(package: &Package) -> Vec<Defect> {
    package
        .document()
        .tolerance_report()
        .defects()
        .iter()
        .filter_map(|defect| match defect.defect {
            litchi_doc::Defect::Word6(defect) => Some(defect),
            _ => None,
        })
        .collect()
}

#[test]
fn word6_paragraphs_runs_and_styles_read_through_the_document_model() {
    // "Hello world" with a bold "world", then a centred paragraph in the
    // user style "Quote" (italic).
    let package = Word6::new()
        .paragraph(b"Hello world\r", 0, &[])
        .paragraph(b"Quoted\r", 11, &[5, 1, 17, 0xA0, 0x05])
        .run(6, 11, &[85, 1, 99, 24, 0])
        .open();
    let document = package.document();
    assert_eq!(document.word_version(), Some(Version::Word6));
    assert_eq!(package.word_version(), Some(Version::Word6));
    assert_eq!(document.text().unwrap(), "Hello world\rQuoted\r");
    let paragraphs = document.paragraphs().unwrap();
    assert_eq!(paragraphs.len(), 2);
    let runs = paragraphs[0].runs().unwrap();
    let bold: Vec<_> = runs
        .iter()
        .map(|run| (run.text().unwrap().to_string(), run.bold(), run.font_size()))
        .collect();
    assert!(
        bold.contains(&("world".to_string(), Some(true), Some(24))),
        "{bold:?}"
    );
    let quote = &paragraphs[1];
    assert_eq!(
        quote.properties().justification,
        litchi_doc::parts::pap::Justification::Center
    );
    assert_eq!(quote.properties().indent_left, Some(1440));
    assert_eq!(quote.runs().unwrap()[0].italic(), Some(true));

    let stylesheet = document.stylesheet().expect("lowered stylesheet");
    let names: Vec<_> = stylesheet
        .styles()
        .iter()
        .flatten()
        .map(|style| (style.index, style.name.clone()))
        .collect();
    // The unnamed built-in Normal takes its Word name; the user style moves
    // past the Word 97 fixed slots.
    assert!(names.contains(&(0, "Normal".to_string())), "{names:?}");
    assert!(names.contains(&(10, "Default Paragraph Font".to_string())));
    assert!(names.contains(&(15, "Quote".to_string())), "{names:?}");
    assert_eq!(
        document.font_name(0).unwrap(),
        Some("Times New Roman"),
        "the 8-bit font table lowers to the Word 97 one"
    );
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
    assert!(word6_defects(&package).is_empty());
    assert!(document.word6_omissions().is_empty());
}

#[test]
fn word6_tables_come_from_the_in_table_paragraph_properties() {
    // One row of two cells. sprmTDefTable: 2 cells, boundaries 0, 1440,
    // 2880, and two Word 6 TCs with a single top border on the first.
    let mut definition = vec![190, 0, 0, 2];
    for boundary in [0i16, 1440, 2880] {
        definition.extend_from_slice(&boundary.to_le_bytes());
    }
    definition.extend_from_slice(&[0, 0, 0x09, 0, 0, 0, 0, 0, 0, 0]);
    definition.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    let cb = u16::try_from(definition.len() - 3 + 1).unwrap();
    definition[1..3].copy_from_slice(&cb.to_le_bytes());
    let mut row_end = vec![24, 1, 25, 1];
    row_end.extend_from_slice(&definition);
    let package = Word6::new()
        .paragraph(b"Before\r", 0, &[])
        .paragraph(b"A\x07", 0, &[24, 1])
        .paragraph(b"B\x07", 0, &[24, 1])
        .paragraph(b"\x07", 0, &row_end)
        .paragraph(b"After\r", 0, &[])
        .open();
    let document = package.document();
    let tables = document.tables().unwrap();
    assert_eq!(tables.len(), 1);
    let rows = tables[0].rows().unwrap();
    assert_eq!(rows.len(), 1);
    let cells: Vec<_> = rows[0]
        .cells()
        .unwrap()
        .iter()
        .map(|cell| cell.text().unwrap().to_string())
        .collect();
    assert_eq!(cells.len(), 2);
    assert!(
        cells[0].starts_with('A') && cells[1].starts_with('B'),
        "{cells:?}"
    );
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn fast_saved_pieces_read_in_character_order_with_their_modifiers() {
    // The second half of the text is stored first, and its piece modifier
    // is the one-byte form of sprmCFBold (opcode 85, operand 1).
    let prm = (85u16 << 1) | (1 << 8);
    let package = Word6 {
        fast_saved: Some(prm),
        ..Word6::new()
    }
    .paragraph(b"First half\r", 0, &[])
    .paragraph(b"Second half\r", 0, &[])
    .open();
    let document = package.document();
    assert_eq!(document.text().unwrap(), "First half\rSecond half\r");
    let paragraphs = document.paragraphs().unwrap();
    assert_eq!(paragraphs.len(), 2);
    let bold: Vec<_> = paragraphs
        .iter()
        .flat_map(|paragraph| paragraph.runs().unwrap())
        .map(|run| (run.text().unwrap().to_string(), run.bold()))
        .collect();
    assert!(
        bold.iter()
            .any(|(text, bold)| text.contains("half") && *bold == Some(true)),
        "the modifier of the later piece applies: {bold:?}"
    );
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn eight_bit_text_decodes_with_the_font_and_document_character_sets() {
    // Byte 0x8E is "é" in the Macintosh character set and the "Ž" of
    // Windows-1252; in the Symbol font byte 0x61 is U+F061.
    let mac = Word6 {
        chse: 0x0100,
        fonts: vec![(77, "Times"), (2, "Symbol")],
        ..Word6::new()
    }
    .paragraph(b"caf\x8E a\r", 0, &[])
    .run(5, 6, &[93, 1, 0])
    .open();
    assert_eq!(mac.document().text().unwrap(), "caf\u{e9} \u{f061}\r");

    let windows = Word6::new().paragraph(b"\x8E\r", 0, &[]).open();
    assert_eq!(windows.document().text().unwrap(), "\u{17d}\r");

    let cyrillic = Word6 {
        fonts: vec![(204, "Times New Roman Cyr")],
        ..Word6::new()
    }
    .paragraph(b"\xcf\xf0\xe8\r", 0, &[])
    .run(0, 3, &[93, 0, 0])
    .open();
    assert_eq!(cyrillic.document().text().unwrap(), "При\r");
}

#[test]
fn sparse_header_tables_expand_to_the_word_97_slots() {
    // The section has an odd-page header and an odd-page footer only
    // (grpfIhdt 0x02 | 0x08), so the Word 6 table lists two stories.
    let package = Word6 {
        headers: Some((0x0A, vec![b"Head\r".to_vec(), b"Foot\r".to_vec()])),
        ..Word6::new()
    }
    .paragraph(b"Body\r", 0, &[])
    .open();
    let document = package.document();
    let stories: Vec<_> = document
        .headers_footers()
        .unwrap()
        .iter()
        .map(|story| story.text().trim_end().to_string())
        .collect();
    assert!(stories.contains(&"Head".to_string()), "{stories:?}");
    assert!(stories.contains(&"Foot".to_string()), "{stories:?}");
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
    assert!(
        word6_defects(&package).is_empty(),
        "{:?}",
        word6_defects(&package)
    );
}

#[test]
fn unread_features_are_reported_never_dropped_silently() {
    // An auto-numbering descriptor (sprmPAnld, 12) shorter than an ANLD is
    // dropped; sprmCHpsInc (100) has no Word 97 counterpart.
    let package = Word6::new()
        .paragraph(b"Item\r", 0, &[12, 2, 0, 0])
        .run(0, 4, &[100, 2])
        .open();
    let document = package.document();
    assert_eq!(document.text().unwrap(), "Item\r");
    let paragraphs = document.paragraphs().unwrap();
    assert_eq!(paragraphs[0].properties().legacy_autonumbering, None);
    let defects = word6_defects(&package);
    assert!(defects.contains(&Defect::AutoNumbering));
    assert!(defects.contains(&Defect::Omitted(Omission::AutoNumbering)));
    assert!(defects.contains(&Defect::UnmappedSprm));
    let unmapped = document
        .tolerance_report()
        .defects()
        .iter()
        .find(|defect| defect.defect == litchi_doc::Defect::Word6(Defect::UnmappedSprm))
        .unwrap();
    assert_eq!(unmapped.context, 100, "the context is the Word 6 opcode");
    assert_eq!(document.word6_omissions(), [Omission::AutoNumbering]);
}

/// A Word 6 `ANLV`: number format, text lengths before and after the
/// number, the `jc`/`fPrev`/`fHang` flag byte, font and start value.
fn anlv(nfc: u8, before: u8, after: u8, flags: u8, font: u16, start: u16) -> Vec<u8> {
    let mut anlv = vec![nfc, before, after, flags, 0, 0];
    anlv.extend_from_slice(&font.to_le_bytes());
    anlv.extend_from_slice(&0u16.to_le_bytes());
    anlv.extend_from_slice(&start.to_le_bytes());
    anlv.extend_from_slice(&[0; 4]);
    anlv
}

/// `sprmPAnld` (12) with a 52-byte Word 6 `ANLD`: an `ANLV`, the
/// `fNumber1`/`fNumberAcross`/`fRestartHdn`/spare bytes and 32 bytes of
/// 8-bit text.
fn anld(anlv: &[u8], flags: [u8; 4], text: &[u8]) -> Vec<u8> {
    let mut sprm = vec![12, 52];
    sprm.extend_from_slice(anlv);
    sprm.extend_from_slice(&flags);
    let mut rgch = text.to_vec();
    rgch.resize(32, 0);
    sprm.extend_from_slice(&rgch);
    sprm
}

/// `sprmSOlstAnm` (133) with a 212-byte Word 6 `OLST`.
fn olst(levels: &[Vec<u8>], restart: u8, text: &[u8]) -> Vec<u8> {
    let mut sprm = vec![133, 212];
    for index in 0..9 {
        sprm.extend_from_slice(
            &levels
                .get(index)
                .cloned()
                .unwrap_or_else(|| anlv(0, 0, 0, 0, 0, 1)),
        );
    }
    sprm.extend_from_slice(&[restart, 0, 0, 0]);
    let mut rgch = text.to_vec();
    rgch.resize(64, 0);
    sprm.extend_from_slice(&rgch);
    sprm
}

fn label_texts(package: &Package) -> Vec<Option<String>> {
    package
        .document()
        .elements_with_list_labels()
        .unwrap()
        .into_iter()
        .map(|element| element.label.map(|label| label.unwrap().text().to_owned()))
        .collect()
}

#[test]
fn word6_table_cell_labels_follow_the_descriptors_numbering_direction() {
    for (across, expected) in [
        (false, ["1.", "1.", "2.", "2."]),
        (true, ["1.", "2.", "3.", "4."]),
    ] {
        let cell = [
            vec![24, 1, 13, 10],
            anld(&anlv(0, 0, 1, 0, 0, 1), [0, u8::from(across), 0, 0], b"."),
        ]
        .concat();
        let row = [24, 1, 25, 1];
        let package = Word6::new()
            .paragraph(b"A\x07", 0, &cell)
            .paragraph(b"B\x07", 0, &cell)
            .paragraph(b"\x07", 0, &row)
            .paragraph(b"C\x07", 0, &cell)
            .paragraph(b"D\x07", 0, &cell)
            .paragraph(b"\x07", 0, &row)
            .open();
        let elements = package.document().elements_with_list_labels().unwrap();
        let litchi_doc::Element::Table(table) = &elements[0].element else {
            panic!("expected table")
        };
        let mut labels = Vec::new();
        for row in table.rows().unwrap() {
            for cell in row.cells().unwrap() {
                labels.push(
                    cell.paragraphs().unwrap()[0]
                        .list_label()
                        .unwrap()
                        .as_ref()
                        .unwrap()
                        .text()
                        .to_owned(),
                );
            }
        }
        assert_eq!(labels, expected);
    }
}

#[test]
fn missing_word6_descriptors_count_body_and_cell_paragraphs() {
    use litchi_doc::{Defect, ListLabelDefect};

    let pkg = Word6::new()
        .paragraph(b"First\r", 0, &[13, 10])
        .paragraph(b"Next\r", 0, &[13, 10])
        .paragraph(b"Cell\x07", 0, &[24, 1, 13, 10])
        .paragraph(b"\x07", 0, &[24, 1, 25, 1])
        .open();
    let doc = pkg.document();
    let report = doc.tolerance_report().clone();
    let repaired: Vec<_> = report
        .defects()
        .iter()
        .filter(|d| d.defect == Defect::ListLabel(ListLabelDefect::MissingLegacyDescriptor))
        .map(|d| d.context)
        .collect();
    assert_eq!(repaired, [0, 6, 11]);
    let elements = doc.elements_with_list_labels().unwrap();
    assert_eq!(
        elements[0].label.as_ref().unwrap().as_ref().unwrap().text(),
        "1."
    );
    assert_eq!(
        elements[1].label.as_ref().unwrap().as_ref().unwrap().text(),
        "2."
    );
    let litchi_doc::Element::Table(table) = &elements[2].element else {
        panic!("expected table")
    };
    let cell = table.cell(0, 0).unwrap().unwrap();
    assert_eq!(
        cell.paragraphs().unwrap()[0]
            .list_label()
            .unwrap()
            .as_ref()
            .unwrap()
            .text(),
        "1."
    );
    assert_eq!(doc.tolerance_report(), &report);
}

#[test]
fn a_later_word6_descriptor_formats_the_whole_run() {
    let roman = anld(&anlv(1, 0, 1, 0, 0, 3), [0; 4], b")");
    let pkg = Word6::new()
        .paragraph(b"First\r", 0, &[13, 10])
        .paragraph(b"Second\r", 0, &[&[13, 10][..], &roman].concat())
        .paragraph(b"Third\r", 0, &[13, 10])
        .open();
    assert_eq!(
        label_texts(&pkg),
        ["III)", "IV)", "V)"].map(|s| Some(s.to_owned()))
    );
    assert!(
        pkg.document()
            .tolerance_report()
            .defects()
            .iter()
            .any(|d| d.defect
                == litchi_doc::Defect::ListLabel(
                    litchi_doc::ListLabelDefect::MissingLegacyDescriptor
                )
                && d.context == 0)
    );
}

#[test]
fn word6_auto_numbering_reads_and_shows_the_labels_word_shows() {
    let numbered = [vec![13, 10], anld(&anlv(0, 0, 1, 0, 0, 1), [0; 4], b".")].concat();
    // A bullet: no number, the Symbol font's bullet character before it.
    // (One formatted disk page holds every paragraph's properties, so the
    // document stays short.)
    let bullet = [
        vec![13, 11],
        anld(&anlv(0xFF, 1, 0, 0, 1, 1), [0; 4], &[0xB7]),
    ]
    .concat();
    // Outline paragraphs carry the meaningless descriptors Word 6 writes
    // for them: flag bytes that are not Booleans and a color index above
    // 16. The section's OLST formats their levels.
    let mut garbage = anlv(3, 0, 1, 0, 0, 7);
    garbage[5] = 0xF8;
    let heading = |level: u8| [vec![13, level], anld(&garbage, [0x2E, 0, 0, 7], b"\0")].concat();
    let package = Word6::new()
        .paragraph(b"One\r", 0, &numbered)
        .paragraph(b"Skipped\r", 0, &[13, 12])
        .paragraph(b"Two\r", 0, &numbered)
        .paragraph(b"Plain\r", 0, &[])
        .paragraph(b"Dot\r", 0, &bullet)
        .paragraph(b"Head\r", 0, &heading(1))
        .paragraph(b"Sub\r", 0, &heading(2))
        .section(&olst(
            &[anlv(1, 0, 1, 0, 0, 1), anlv(4, 1, 1, 0, 0, 1)],
            0,
            b".()",
        ))
        .open();
    let document = package.document();
    assert_eq!(
        label_texts(&package),
        [
            Some("1."),
            None,
            Some("2."),
            None,
            Some("\u{b7}"),
            Some("I."),
            Some("(a)"),
        ]
        .map(|label| label.map(str::to_owned))
    );
    let paragraphs = document.paragraphs().unwrap();
    let first = paragraphs[0].properties();
    assert_eq!(first.legacy_numbering.level, Some(10));
    let descriptor = first.legacy_autonumbering.as_ref().unwrap();
    assert_eq!(
        descriptor.number_format,
        litchi_doc::parts::numbering::NumberFormat::Arabic
    );
    assert_eq!(descriptor.suffix, ".");
    let outline = document.sections()[0].outline_numbering.as_ref().unwrap();
    assert_eq!(
        outline.levels[1].number_format,
        litchi_doc::parts::numbering::NumberFormat::LowerLetter
    );
    assert_eq!(
        (
            outline.levels[1].prefix.as_str(),
            outline.levels[1].suffix.as_str()
        ),
        ("(", ")")
    );
    // The list model still does not carry the numbering.
    assert_eq!(document.word6_omissions(), [Omission::AutoNumbering]);
    let repaired: Vec<_> = document
        .tolerance_report()
        .defects()
        .iter()
        .filter(|defect| defect.defect == litchi_doc::Defect::Word6(Defect::AutoNumbering))
        .map(|defect| defect.context)
        .collect();
    assert_eq!(repaired, [12], "the outline descriptors are repaired once");
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn word6_style_auto_numbering_numbers_the_paragraphs_of_the_style() {
    let mut style = vec![13, 10];
    style.extend(anld(&anlv(0, 1, 1, 0, 0, 1), [0; 4], b"()"));
    let mut builder = Word6::new()
        .paragraph(b"First\r", 11, &[])
        .paragraph(b"Between\r", 0, &[])
        .paragraph(b"Second\r", 11, &[]);
    builder.quote_sprms = style;
    let package = builder.open();
    let paragraphs = package.document().paragraphs().unwrap();
    let numbering = &paragraphs[0].properties().legacy_numbering;
    assert_eq!(numbering.level, None);
    assert_eq!(numbering.style_level, Some(10));
    assert_eq!(numbering.style_descriptor.as_ref().unwrap().prefix, "(");
    assert_eq!(paragraphs[0].properties().legacy_autonumbering, None);
    assert_eq!(
        label_texts(&package),
        [Some("(1)"), None, Some("(2)")].map(|label| label.map(str::to_owned))
    );
    assert_eq!(
        word6_defects(&package),
        [Defect::Omitted(Omission::AutoNumbering)]
    );
}

#[test]
fn a_short_bin_table_is_completed_from_the_fib_page_counts() {
    let package = Word6 {
        short_bin_table: true,
        ..Word6::new()
    }
    .paragraph(b"Bold\r", 0, &[])
    .run(0, 4, &[85, 1])
    .open();
    let document = package.document();
    assert!(word6_defects(&package).contains(&Defect::IncompleteBinTable));
    let runs = document.paragraphs().unwrap()[0].runs().unwrap();
    assert_eq!(runs[0].bold(), Some(true));
}

#[test]
fn encrypted_word6_documents_need_a_password_and_are_not_decrypted() {
    let bytes = Word6 {
        flags: 0x0100,
        ..Word6::new()
    }
    .paragraph(b"Secret\r", 0, &[])
    .build();
    assert!(matches!(
        Package::from_bytes(&bytes),
        Err(Error::PasswordRequired)
    ));
    let options = OpenOptions::default().password(Password::new("secret".to_string()));
    assert!(matches!(
        Package::from_bytes_with_options(&bytes, options),
        Err(Error::UnsupportedEncryption(
            litchi_doc::EncryptionKind::XorObfuscation
        ))
    ));
}

#[test]
fn far_east_and_extended_character_word6_documents_are_refused_by_name() {
    for (flags, kind) in [(0x4000, "Far East"), (0x1000, "16-bit")] {
        let bytes = Word6 {
            flags,
            ..Word6::new()
        }
        .paragraph(b"x\r", 0, &[])
        .build();
        match Package::from_bytes(&bytes) {
            Err(
                error @ Error::UnsupportedLegacyDocument {
                    nfib: 0x0065,
                    kind: found,
                },
            ) => {
                assert!(found.contains(kind), "{found}");
                assert!(error.to_string().contains(kind), "{error}");
            },
            other => panic!("expected the {kind} refusal, got {other:?}"),
        }
    }
    // A Far East language alone, without the Far East flag, is single-byte
    // text, as LibreOffice reads it.
    let japanese = Word6 {
        lid: 0x0411,
        ..Word6::new()
    }
    .paragraph(b"Plain\r", 0, &[])
    .open();
    assert_eq!(japanese.document().text().unwrap(), "Plain\r");
}

#[test]
fn word_1_and_2_fibs_in_a_compound_file_are_refused_by_name() {
    for (nfib, name) in [(0x0021u16, "Word 1.0"), (0x002D, "Word 2.0")] {
        let bytes = Word6 {
            nfib,
            ..Word6::new()
        }
        .paragraph(b"x\r", 0, &[])
        .build();
        match Package::from_bytes(&bytes) {
            Err(
                error @ Error::UnsupportedVersion {
                    nfib: found,
                    name: found_name,
                },
            ) => {
                assert_eq!((found, found_name), (nfib, name));
                assert!(error.to_string().contains("not supported"), "{error}");
            },
            other => panic!("expected UnsupportedVersion for {nfib:#06x}, got {other:?}"),
        }
    }
}

#[test]
fn a_word_97_layout_stamped_with_a_word6_nfib_is_corrupt() {
    // A Word 6 nFib names the Word 6 layout, which starts with wIdent
    // 0xA5DC; the Word 97 identifier makes the FIB inconsistent.
    let mut stream = Word6::new().paragraph(b"x\r", 0, &[]).word_document();
    stream[0..2].copy_from_slice(&0xA5ECu16.to_le_bytes());
    let mut writer = litchi_cfb::OleWriter::new();
    writer.create_stream(&["WordDocument"], &stream).unwrap();
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    assert!(matches!(
        Package::from_bytes(&out.into_inner()),
        Err(Error::Corrupted(_))
    ));
}

#[test]
fn the_package_keeps_and_publishes_the_original_word6_bytes() {
    let bytes = Word6::new().paragraph(b"Keep me\r", 0, &[]).build();
    let package = Package::from_bytes(&bytes).unwrap();
    assert_eq!(package.to_bytes().unwrap(), bytes);
}

/// Source limits whose aggregate ceiling is `bytes`.
fn aggregate_limit(bytes: usize) -> OpenOptions {
    OpenOptions::default().source_limits(
        litchi_doc::SourceLimits::builder()
            .max_aggregate_bytes(bytes)
            .unwrap()
            .build()
            .unwrap(),
    )
}

#[test]
fn pieces_that_repeat_more_text_than_the_stream_holds_are_corrupt() {
    // Ten thousand pieces each list the same 100 bytes: a million
    // characters from a stream of a few kilobytes.
    let text = [b"x".repeat(99), b"\r".to_vec()].concat();
    let bytes = Word6 {
        repeated_pieces: Some(10_000),
        ..Word6::new()
    }
    .paragraph(&text, 0, &[])
    .build();
    match Package::from_bytes(&bytes) {
        Err(Error::Corrupted(message)) => assert!(message.contains("piece table"), "{message}"),
        other => panic!("expected a corrupt piece table, got {other:?}"),
    }
}

#[test]
fn pieces_that_share_bytes_are_charged_by_character() {
    // Twenty pieces share the same 100 bytes, which the stream can hold; the
    // reader still decodes 2,000 characters.
    let text = [b"x".repeat(99), b"\r".to_vec()].concat();
    let document = Word6 {
        repeated_pieces: Some(20),
        ..Word6::new()
    }
    .paragraph(&text, 0, &[]);
    let bytes = document.build();
    let stream = document.word_document().len();
    let package = Package::from_bytes(&bytes).unwrap();
    assert_eq!(package.document().text().unwrap().chars().count(), 2_000);
    // The text image (twice the stream) fits; the characters do not.
    let limit = 2 * stream + 1024 + 2_000;
    match Package::from_bytes_with_options(&bytes, aggregate_limit(limit)) {
        Err(Error::Limit {
            kind: litchi_doc::SourceLimitKind::AggregateBytes,
            maximum,
            ..
        }) => assert_eq!(maximum, limit as u64),
        other => panic!("expected the aggregate limit, got {other:?}"),
    }
}

#[test]
fn section_properties_are_charged_before_they_are_collected() {
    // 30,000 zero-operand SPRMs in one section group: each stored byte is
    // one collected SPRM.
    let small = Word6::new().paragraph(b"Section\r", 0, &[]);
    let large = Word6 {
        section: vec![0; 30_000],
        ..Word6::new()
    }
    .paragraph(b"Section\r", 0, &[]);
    let stream = large.word_document().len();
    // Room for the text image and the tables, not for the collected group.
    let limit = 2 * stream + 1024 * 1024;
    assert!(Package::from_bytes_with_options(&small.build(), aggregate_limit(limit)).is_ok());
    match Package::from_bytes_with_options(&large.build(), aggregate_limit(limit)) {
        Err(Error::Limit {
            kind: litchi_doc::SourceLimitKind::AggregateBytes,
            maximum,
            ..
        }) => assert_eq!(maximum, limit as u64),
        other => panic!("expected the aggregate limit, got {other:?}"),
    }
}

#[test]
fn repeated_picture_references_share_one_lowered_copy() {
    // Twenty picture runs name the same 8 KB metafile.
    let mut picture = vec![68, 4];
    picture.extend_from_slice(&PICTURE);
    picture.extend_from_slice(&[117, 1]);
    let mut document = Word6 {
        picture: Some(8 * 1024),
        ..Word6::new()
    }
    .paragraph(&[[1u8; 20].as_slice(), b"\r"].concat(), 0, &[]);
    for index in 0..20 {
        document = document.run(index, index + 1, &picture);
    }
    let stream = document.word_document().len();
    let package = document.open();
    let data = package.document().data_stream().unwrap().len();
    // The zero prefix, one 68-byte header and one payload.
    assert_eq!(data, stream + 68 + 8 * 1024);
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn lowered_pictures_are_charged_before_they_are_copied() {
    let mut picture = vec![68, 4];
    picture.extend_from_slice(&PICTURE);
    picture.extend_from_slice(&[117, 1]);
    let with_picture = Word6 {
        picture: Some(32 * 1024),
        ..Word6::new()
    }
    .paragraph(b"\x01\r", 0, &[])
    .run(0, 1, &picture);
    let without_picture = Word6 {
        picture: Some(32 * 1024),
        ..Word6::new()
    }
    .paragraph(b"\x01\r", 0, &[]);
    let stream = with_picture.word_document().len();
    // Room for the text image and the tables, not for the Data stream's
    // prefix and the copied picture.
    let limit = 2 * stream + 1024 + 16 * 1024;
    assert!(
        Package::from_bytes_with_options(&without_picture.build(), aggregate_limit(limit)).is_ok()
    );
    assert!(matches!(
        Package::from_bytes_with_options(&with_picture.build(), aggregate_limit(limit)),
        Err(Error::Limit {
            kind: litchi_doc::SourceLimitKind::AggregateBytes,
            ..
        })
    ));
}

#[test]
fn inconsistent_section_columns_and_operands_are_repaired_and_recorded() {
    // One column marked unequal with a width for a second column, a widow
    // control byte of 0x30 (whose low bit is clear, so LibreOffice reads it
    // as off), and a row whose second boundary falls back.
    let mut definition = vec![190, 0, 0, 2];
    for boundary in [0i16, 1440, 720] {
        definition.extend_from_slice(&boundary.to_le_bytes());
    }
    definition.extend_from_slice(&[0; 20]);
    let cb = u16::try_from(definition.len() - 3 + 1).unwrap();
    definition[1..3].copy_from_slice(&cb.to_le_bytes());
    let mut row_end = vec![24, 1, 25, 1];
    row_end.extend_from_slice(&definition);
    let package = Word6 {
        section: vec![144, 0, 0, 138, 0, 136, 1, 0x40, 0x06],
        ..Word6::new()
    }
    .paragraph(b"Body\r", 0, &[51, 0x30])
    .paragraph(b"A\x07", 0, &[24, 1])
    .paragraph(b"B\x07", 0, &[24, 1])
    .paragraph(b"\x07", 0, &row_end)
    .open();
    let document = package.document();
    assert_eq!(document.sections().len(), 1);
    assert!(!document.paragraphs().unwrap()[0].properties().widow_control);
    assert_eq!(document.tables().unwrap().len(), 1);
    let defects = word6_defects(&package);
    for expected in [
        Defect::SectionColumns,
        Defect::BooleanOperand,
        Defect::TableBoundary,
    ] {
        assert!(defects.contains(&expected), "{expected:?} in {defects:?}");
    }
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn style_inheritance_cycles_are_cut_and_recorded() {
    let package = Word6 {
        style_cycle: true,
        ..Word6::new()
    }
    .paragraph(b"Left\r", 12, &[])
    .open();
    let document = package.document();
    assert_eq!(document.text().unwrap(), "Left\r");
    assert!(word6_defects(&package).contains(&Defect::StyleLink));
    // The duplicated name is reported against the second "Quote" by its
    // Word 6 index, not by the Word 97 slot it moved to.
    let duplicates: Vec<_> = word97_repairs(&package)
        .into_iter()
        .filter(|defect| {
            defect.defect
                == litchi_doc::Defect::Stylesheet(litchi_doc::StylesheetDefect::DuplicateStyleName)
        })
        .map(|defect| defect.context)
        .collect();
    assert_eq!(duplicates, [13]);
}

#[test]
fn a_formatted_disk_page_listed_twice_is_read_once() {
    // The bin table lists the one character page 500 times.
    let package = Word6 {
        chp_listings: 500,
        ..Word6::new()
    }
    .paragraph(b"Bold\r", 0, &[])
    .run(0, 4, &[85, 1])
    .open();
    let document = package.document();
    let runs = document.paragraphs().unwrap()[0].runs().unwrap();
    assert_eq!(runs[0].bold(), Some(true));
    let repeats = word6_defects(&package)
        .into_iter()
        .filter(|defect| *defect == Defect::FormattedDiskPage)
        .count();
    assert_eq!(repeats, 499);
}

#[test]
fn oversized_column_sections_repair_in_linear_time() {
    // 65,536 unequal columns, with a width for every byte-sized index:
    // more columns than a section can have, so the count is reduced to 44
    // and, lacking spacings, the columns become evenly spaced.
    let mut section = vec![144, 0xFF, 0xFF, 138, 0];
    for index in 0..=255u8 {
        section.extend_from_slice(&[136, index, 0x40, 0x06]);
    }
    let package = Word6 {
        section,
        ..Word6::new()
    }
    .paragraph(b"Body\r", 0, &[])
    .open();
    let document = package.document();
    assert_eq!(document.sections().len(), 1);
    assert!(word6_defects(&package).contains(&Defect::SectionColumns));
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

#[test]
fn non_canonical_table_and_paragraph_flags_keep_their_properties() {
    // In-table (24) and table-header (186) bytes of 2 read as true; side by
    // side (6), locked (50) and can't split (185) bytes of 2 lower as 1, so
    // no paragraph falls back to default properties.
    let mut definition = vec![190, 0, 0, 2];
    for boundary in [0i16, 1440, 2880] {
        definition.extend_from_slice(&boundary.to_le_bytes());
    }
    definition.extend_from_slice(&[0; 20]);
    let cb = u16::try_from(definition.len() - 3 + 1).unwrap();
    definition[1..3].copy_from_slice(&cb.to_le_bytes());
    let mut row_end = vec![24, 2, 25, 1, 186, 2, 185, 2];
    row_end.extend_from_slice(&definition);
    let package = Word6::new()
        .paragraph(b"Before\r", 0, &[6, 2, 50, 2])
        .paragraph(b"A\x07", 0, &[24, 2])
        .paragraph(b"B\x07", 0, &[24, 2])
        .paragraph(b"\x07", 0, &row_end)
        .paragraph(b"After\r", 0, &[])
        .open();
    let document = package.document();
    let tables = document.tables().unwrap();
    assert_eq!(tables.len(), 1);
    let cells = tables[0].rows().unwrap()[0].cells().unwrap();
    assert_eq!(cells.len(), 2);
    let operands = document
        .tolerance_report()
        .defects()
        .iter()
        .filter(|defect| defect.defect == litchi_doc::Defect::Word6(Defect::BooleanOperand))
        .map(|defect| defect.context)
        .collect::<Vec<_>>();
    for opcode in [6, 24, 50, 185, 186] {
        assert!(operands.contains(&opcode), "{opcode} in {operands:?}");
    }
    assert!(
        word97_repairs(&package).is_empty(),
        "{:?}",
        word97_repairs(&package)
    );
}

fn fixture(name: &str) -> Package {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/doc")
        .join(name);
    Package::open(path).unwrap()
}

/// Word 97 repairs a fixture is known to need: none.
fn assert_lowering_is_conformant(package: &Package) {
    let repairs: Vec<_> = word97_repairs(package)
        .into_iter()
        .filter(|defect| {
            !matches!(
                defect.defect,
                litchi_doc::Defect::Container(_) | litchi_doc::Defect::PropertySet(_)
            )
        })
        .collect();
    assert!(repairs.is_empty(), "{repairs:?}");
}

#[test]
fn a_fast_saved_word6_report_with_a_table_and_endnotes() {
    let package = fixture("387660.doc");
    let document = package.document();
    assert_eq!(document.word_version(), Some(Version::Word6));
    let text = document.text().unwrap();
    assert!(
        text.contains("SPTR SITE SELECTION ANALYSIS"),
        "{}",
        &text[..200]
    );
    let tables = document.tables().unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].rows().unwrap().len(), 24);
    assert!(!document.endnotes().unwrap().is_empty());
    assert!(!document.fields().unwrap().is_empty());
    assert_lowering_is_conformant(&package);
}

#[test]
fn a_word6_liaison_statement_with_footnotes_headers_and_a_table() {
    let package = fixture("894533.doc");
    let document = package.document();
    let text = document.text().unwrap();
    assert!(text.contains("Liaison Statement from SC18/WG8 to SC27"));
    assert!(!document.footnotes().unwrap().is_empty());
    assert!(!document.headers_footers().unwrap().is_empty());
    assert_eq!(document.tables().unwrap().len(), 1);
    assert_lowering_is_conformant(&package);
}

#[test]
fn a_fast_saved_macintosh_word95_addendum() {
    let package = fixture("532241.doc");
    let document = package.document();
    assert_eq!(document.word_version(), Some(Version::Word95));
    let text = document.text().unwrap();
    assert!(text.contains("Announcement of Opportunity - Hubble Space Telescope"));
    // Curly quotes and the dash decode from the Macintosh character set.
    assert!(!text.contains('\u{fffd}'));
    assert!(
        document
            .word6_omissions()
            .contains(&Omission::AutoNumbering)
    );
    assert_lowering_is_conformant(&package);
}

#[test]
fn a_word95_procedure_with_comments() {
    let package = fixture("381233.doc");
    let document = package.document();
    let text = document.text().unwrap();
    assert!(text.contains("ASSEMBLY PROCEDURES FOR THE PHENIX"));
    assert!(!document.comments().unwrap().is_empty());
    assert_lowering_is_conformant(&package);
}

#[test]
fn every_editor_refuses_a_read_only_word6_package() {
    let package = Word6::new().paragraph(b"Read only\r", 0, &[]).open();
    let read_only = |error: &dyn std::fmt::Display| {
        let message = error.to_string();
        assert!(
            message.contains("Word 6.0 documents are read-only"),
            "{message}"
        );
    };
    read_only(&package.edit().unwrap_err());
    read_only(&package.edit_metadata().unwrap_err());
    read_only(&package.edit_property_sets().unwrap_err());
    read_only(&package.edit_tracked_revisions().unwrap_err());
    read_only(&package.edit_embedded_objects().unwrap_err());
    read_only(&package.edit_captions().unwrap_err());
    assert!(matches!(
        package.edit(),
        Err(litchi_doc::package::edit::Error::Package(Error::ReadOnly(
            litchi_doc::LegacyVersion::Word6(Version::Word6)
        )))
    ));
}

/// A Word 6 `STTBF` of 8-bit Pascal strings: a two-byte total byte count,
/// then each string's length byte and bytes.
fn word6_sttbf(strings: &[&[u8]]) -> Vec<u8> {
    let mut out = vec![0, 0];
    for text in strings {
        out.push(u8::try_from(text.len()).unwrap());
        out.extend_from_slice(text);
    }
    let total = u16::try_from(out.len()).unwrap();
    out[..2].copy_from_slice(&total.to_le_bytes());
    out
}

/// A [MS-OLEPS] `\u{5}SummaryInformation` stream holding the code page
/// 1252 and the given `VT_LPSTR` properties.
fn summary_information(properties: &[(u32, &str)]) -> Vec<u8> {
    const FMTID_SUMMARY: [u8; 16] = [
        0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3,
        0xD9,
    ];
    let mut values: Vec<(u32, Vec<u8>)> = vec![(1, {
        let mut value = 2u32.to_le_bytes().to_vec();
        value.extend_from_slice(&1252u16.to_le_bytes());
        value.extend_from_slice(&[0, 0]);
        value
    })];
    for (id, text) in properties {
        let mut value = 0x1Eu32.to_le_bytes().to_vec();
        let mut bytes = text.as_bytes().to_vec();
        bytes.push(0);
        value.extend_from_slice(&u32::try_from(bytes.len()).unwrap().to_le_bytes());
        value.extend_from_slice(&bytes);
        value.resize(value.len().next_multiple_of(4), 0);
        values.push((*id, value));
    }
    let header_len = 8 + 8 * values.len();
    let mut section = Vec::new();
    let mut offset = header_len;
    let mut index = Vec::new();
    for (id, value) in &values {
        index.extend_from_slice(&id.to_le_bytes());
        index.extend_from_slice(&u32::try_from(offset).unwrap().to_le_bytes());
        offset += value.len();
    }
    section.extend_from_slice(&u32::try_from(offset).unwrap().to_le_bytes());
    section.extend_from_slice(&u32::try_from(values.len()).unwrap().to_le_bytes());
    section.extend_from_slice(&index);
    for (_, value) in &values {
        section.extend_from_slice(value);
    }
    let mut stream = vec![0xFE, 0xFF, 0, 0, 0x04, 0x00, 0x02, 0x00];
    stream.extend_from_slice(&[0; 16]);
    stream.extend_from_slice(&1u32.to_le_bytes());
    stream.extend_from_slice(&FMTID_SUMMARY);
    stream.extend_from_slice(&48u32.to_le_bytes());
    stream.extend_from_slice(&section);
    stream
}

/// Template, title, subject, keywords, comments, author and last author in
/// the Word 6 associated-string slots 1 through 7.
fn word6_associated_strings() -> Vec<u8> {
    word6_sttbf(&[
        b"",
        b"C:\\WINWORD\\TEMPLATE\\LETTER.DOT",
        b"Caf\xe9 report",
        b"Quarterly",
        b"alpha;beta",
        b"Draft notes",
        b"Ren\xe9e",
        b"Editor",
        b"",
        b"",
        b"",
        b"",
        b"",
        b"",
        b"",
        b"",
        b"",
        b"",
    ])
}

#[test]
fn word6_associated_strings_are_the_metadata_without_a_property_set() {
    let mut word6 = Word6::new().paragraph(b"Body\r", 0, &[]);
    word6.associated = Some(word6_associated_strings());
    let package = word6.open();
    let document = package.document();
    let strings = document.associated_strings().unwrap();
    assert_eq!(
        strings.get(litchi_doc::AssociatedStringSlot::Title),
        "Caf\u{e9} report"
    );
    let metadata = package.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Caf\u{e9} report"));
    assert_eq!(metadata.subject.as_deref(), Some("Quarterly"));
    assert_eq!(metadata.keywords, ["alpha", "beta"]);
    assert_eq!(metadata.description.as_deref(), Some("Draft notes"));
    assert_eq!(metadata.author.as_deref(), Some("Ren\u{e9}e"));
    assert_eq!(metadata.last_modified_by.as_deref(), Some("Editor"));
    assert_eq!(
        metadata.template.as_deref(),
        Some("C:\\WINWORD\\TEMPLATE\\LETTER.DOT")
    );
    assert!(word6_defects(&package).is_empty());
}

#[test]
fn the_word6_property_set_takes_precedence_over_the_associated_strings() {
    let mut word6 = Word6::new().paragraph(b"Body\r", 0, &[]);
    word6.associated = Some(word6_associated_strings());
    // Title 2 and author 4 differ; subject 3 is empty; template 7 is set.
    word6.summary = Some(summary_information(&[
        (2, "Property title"),
        (3, ""),
        (4, "Property author"),
        (7, "Normal.dot"),
    ]));
    let package = word6.open();
    let metadata = package.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Property title"));
    assert_eq!(metadata.author.as_deref(), Some("Property author"));
    assert_eq!(metadata.template.as_deref(), Some("Normal.dot"));
    // What the property set leaves empty or absent comes from the strings.
    assert_eq!(metadata.subject.as_deref(), Some("Quarterly"));
    assert_eq!(metadata.description.as_deref(), Some("Draft notes"));
    assert_eq!(metadata.last_modified_by.as_deref(), Some("Editor"));
}

#[test]
fn an_unreadable_word6_associated_string_table_is_recorded() {
    let mut word6 = Word6::new().paragraph(b"Body\r", 0, &[]);
    // The last string's length runs past the table.
    let mut table = word6_sttbf(&[b"", b"", b"Title"]);
    table.push(40);
    table.extend_from_slice(b"short");
    let total = u16::try_from(table.len()).unwrap();
    table[..2].copy_from_slice(&total.to_le_bytes());
    word6.associated = Some(table);
    let package = word6.open();
    assert!(package.document().associated_strings().is_none());
    assert!(word6_defects(&package).contains(&Defect::Table));
    assert_eq!(package.metadata().unwrap().title, None);
}

#[test]
fn a_macintosh_word95_file_keeps_its_associated_strings_as_metadata() {
    // A Macintosh Word 95 file. Its property set stores properties at
    // offsets that are not multiples of 4: litchi's property-set reader, like
    // LibreOffice, reads no title or author from it, while olefile reads the
    // same title and authors that the associated strings hold. The values
    // are asserted, not their source, so the test holds either way.
    let package = fixture("532241.doc");
    let strings = package.document().associated_strings().cloned().unwrap();
    assert_eq!(
        strings.get(litchi_doc::AssociatedStringSlot::Title),
        "HST AO Addendum"
    );
    assert_eq!(
        strings.get(litchi_doc::AssociatedStringSlot::Author),
        "Code S"
    );
    let metadata = package.metadata().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("HST AO Addendum"));
    assert_eq!(metadata.author.as_deref(), Some("Code S"));
    assert_eq!(metadata.last_modified_by.as_deref(), Some("Code S"));
}

#[test]
fn word6_style_names_are_windows_1252_whatever_the_table_character_set() {
    let quote_name = |word6: Word6| {
        let package = word6.paragraph(b"Body\r", 0, &[]).open();
        let document = package.document();
        let stylesheet = document.stylesheet().unwrap();
        stylesheet.get(15).unwrap().name.clone()
    };
    // Byte 0x8E is "\u{17d}" in Windows-1252 ("\u{e9}" in Mac Roman), and
    // 0xD6 is "\u{d6}" (Cyrillic "\u{426}" in Windows-1251).
    let mut word6 = Word6::new();
    word6.chse_tables = 0x0100;
    word6.quote_name = b"Caf\x8E";
    assert_eq!(quote_name(word6), "Caf\u{17d}");
    let mut word6 = Word6::new();
    word6.lid = 0x0419;
    word6.quote_name = b"\xD6ena";
    assert_eq!(quote_name(word6), "\u{d6}ena");
}

#[test]
fn word6_associated_strings_decode_from_the_table_character_set() {
    let title = |chse_tables: u16, lid: u16| {
        let mut word6 = Word6::new().paragraph(b"Body\r", 0, &[]);
        word6.chse_tables = chse_tables;
        word6.lid = lid;
        word6.associated = Some(word6_sttbf(&[b"", b"", b"\x8E\xD6"]));
        let package = word6.open();
        let document = package.document();
        let strings = document.associated_strings().unwrap();
        strings
            .get(litchi_doc::AssociatedStringSlot::Title)
            .to_owned()
    };
    // 0x0100 is Mac Roman.
    assert_eq!(title(0x0100, 0x0409), "\u{e9}\u{f7}");
    // 0 is the code page of the document language: Russian.
    assert_eq!(title(0, 0x0419), "\u{40b}\u{426}");
    // 0 with a language stamp below 999 (an old locale number) is
    // Windows-1252.
    assert_eq!(title(0, 1), "\u{17d}\u{d6}");
    // Any other value is a Windows character set: 204 is Russian.
    assert_eq!(title(204, 0x0409), "\u{40b}\u{426}");
}

#[test]
fn a_word6_outline_numbering_keeps_text_beyond_32_characters() {
    // Level 1 shows 30 characters before its number and one after it;
    // level 2 "(" and ")": 34 characters in all, more than a Word 97 OLST
    // holds.
    let before = b"Section of the outline number ";
    let mut text = before.to_vec();
    text.extend_from_slice(b".()");
    let heading =
        |level: u8| [vec![13, level], anld(&anlv(0, 0, 0, 0, 0, 1), [0; 4], b"")].concat();
    let package = Word6::new()
        .paragraph(b"Head\r", 0, &heading(1))
        .paragraph(b"Sub\r", 0, &heading(2))
        .section(&olst(
            &[anlv(0, 30, 1, 0, 0, 1), anlv(4, 1, 1, 0, 0, 1)],
            0,
            &text,
        ))
        .open();
    assert_eq!(
        label_texts(&package),
        [
            Some("Section of the outline number 1.".to_owned()),
            Some("(a)".to_owned())
        ]
    );
    assert!(
        !word6_defects(&package).contains(&Defect::AutoNumbering),
        "{:?}",
        word6_defects(&package)
    );
}
