use litchi_doc::parts::fib::FileInformationBlock;
use litchi_doc::parts::headers::HeaderFooterType;
use litchi_doc::writer::FootnoteEntry;
use litchi_doc::{
    Builder, CharacterFormatting, HeaderFooterParagraph, ParagraphFormatting, raw::Reader,
};
use std::io::Cursor;
use std::sync::atomic::{AtomicUsize, Ordering};

static NEXT_FILE: AtomicUsize = AtomicUsize::new(0);

fn temporary_doc_path() -> std::path::PathBuf {
    std::env::temp_dir().join(format!(
        "litchi-rich-header-{}-{}.doc",
        std::process::id(),
        NEXT_FILE.fetch_add(1, Ordering::Relaxed)
    ))
}

#[test]
fn formatted_multi_paragraph_header_round_trips_through_plcfhdd() {
    let mut writer = Builder::new();
    writer.add_paragraph("Body").unwrap();

    let bold = CharacterFormatting {
        bold: Some(true),
        font_name: Some("Courier New".to_string()),
        ..CharacterFormatting::default()
    };
    writer
        .set_odd_header_paragraphs(vec![
            HeaderFooterParagraph::plain("First"),
            HeaderFooterParagraph::from_runs(
                vec![
                    ("Bold".to_string(), bold),
                    (" tail".to_string(), CharacterFormatting::default()),
                ],
                ParagraphFormatting::default(),
            ),
        ])
        .unwrap();

    let path = temporary_doc_path();
    writer.build().unwrap().save(&path).unwrap();
    let mut package = Reader::open(&path).unwrap();
    let document = package.document().unwrap();
    let headers = document.headers().unwrap();
    let header = headers
        .iter()
        .find(|header| header.header_footer_type == HeaderFooterType::OddPageHeader)
        .unwrap();
    assert_eq!(header.text(), "First\rBold tail\r\r");
    assert_eq!(header.paragraphs().unwrap().len(), 3);
    std::fs::remove_file(path).unwrap();
}

#[test]
fn rich_header_api_rejects_ambiguous_or_unbounded_structure() {
    let mut writer = Builder::new();
    assert!(writer.set_odd_header_paragraphs(Vec::new()).is_err());
    assert!(
        writer
            .set_odd_header_paragraphs(vec![HeaderFooterParagraph::plain("one\rtwo")])
            .is_err()
    );
    assert!(
        writer
            .set_odd_header_paragraphs(vec![HeaderFooterParagraph::plain("\u{0013}")])
            .is_err()
    );

    let special = CharacterFormatting {
        special: Some(true),
        ..CharacterFormatting::default()
    };
    assert!(
        writer
            .set_odd_header_paragraphs(vec![HeaderFooterParagraph::from_runs(
                vec![("\u{0013}".to_string(), special.clone())],
                ParagraphFormatting::default(),
            )])
            .is_err()
    );
    assert!(
        HeaderFooterParagraph::field("PA\u{0013}GE", "1", CharacterFormatting::default(),).is_err()
    );

    let excessive_nesting = "\u{0013}".repeat(129);
    assert!(
        writer
            .set_odd_header_paragraphs(vec![HeaderFooterParagraph::from_runs(
                vec![(excessive_nesting, special)],
                ParagraphFormatting::default(),
            )])
            .is_err()
    );
}

#[test]
fn inert_header_field_round_trips_with_structural_markers() {
    let mut writer = Builder::new();
    writer.add_paragraph("Body").unwrap();
    let field = HeaderFooterParagraph::field("PAGE", "1", CharacterFormatting::default()).unwrap();
    writer.set_odd_footer_paragraphs(vec![field]).unwrap();

    let path = temporary_doc_path();
    writer.build().unwrap().save(&path).unwrap();
    let mut package = Reader::open(&path).unwrap();
    let document = package.document().unwrap();
    let footer = document
        .footers()
        .unwrap()
        .into_iter()
        .find(|footer| footer.header_footer_type == HeaderFooterType::OddPageFooter)
        .unwrap();
    assert_eq!(footer.text(), "\u{0013}PAGE\u{0014}1\u{0015}\r\r");
    std::fs::remove_file(path).unwrap();
}

#[test]
fn section_header_picture_round_trips_in_its_story() {
    let png = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/officecli/examples/word/pictures-logo.png"),
    )
    .unwrap();
    let mut writer = Builder::new();
    writer.add_paragraph("Body").unwrap();
    writer
        .insert_section_header_picture(
            0,
            litchi_doc::writer::SectionHeaderFooterKind::OddHeader,
            litchi_doc::writer::Picture::new(png.clone()).unwrap(),
            litchi_doc::writer::FloatingPosition::new(720, 360),
        )
        .unwrap();
    let package = writer.build().unwrap();
    let document = package.document();
    let mut image = None;
    for header in document.headers().unwrap() {
        for paragraph in header.paragraphs().unwrap() {
            for run in paragraph.runs().unwrap() {
                if let Some(run_image) = run.image() {
                    image = Some(run_image.clone());
                }
            }
        }
    }
    let image = image.expect("section header picture run");
    assert_eq!(document.image_data(&image).unwrap().data().unwrap(), png);
    assert_eq!(document.header_shape_positions().len(), 1);
}

#[test]
fn writes_header_and_note_plcfs_through_fib_pointers() {
    fn table_field<'a>(
        fib: &FileInformationBlock,
        table_stream: &'a [u8],
        index: usize,
    ) -> &'a [u8] {
        let (offset, length) = fib
            .get_table_pointer(index)
            .unwrap_or_else(|| panic!("missing FIB table pointer {index}"));
        let start = usize::try_from(offset).unwrap();
        let end = start + usize::try_from(length).unwrap();
        &table_stream[start..end]
    }

    fn cps(plcf: &[u8]) -> Vec<u32> {
        plcf.as_chunks::<4>()
            .0
            .iter()
            .map(|chunk| u32::from_le_bytes(*chunk))
            .collect()
    }

    let mut writer = Builder::new();
    writer.add_paragraph("Main").unwrap();
    writer.add_paragraph("End").unwrap();
    writer.set_odd_header("Header");
    writer.set_odd_footer("Footer");
    // These positions are the ends of the two main-story paragraphs, where
    // the writer injects the automatic reference characters.
    writer.add_footnote(FootnoteEntry::new(4, "Ftn", 2));
    writer.add_endnote(FootnoteEntry::new(9, "Edn", 3));

    let mut output = Cursor::new(Vec::new());
    writer.build().unwrap().write_to(&mut output).unwrap();
    let document_bytes = output.into_inner();
    let mut ole = litchi_cfb::OleFile::open(
        Cursor::new(&document_bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let word_document = ole.open_stream(&["WordDocument"]).unwrap();
    let table_name = if FileInformationBlock::parse(&word_document)
        .unwrap()
        .which_table_stream()
    {
        "1Table"
    } else {
        "0Table"
    };
    let table_stream = ole.open_stream(&[table_name]).unwrap();
    let fib = FileInformationBlock::parse(&word_document).unwrap();

    let main_length = fib.get_main_doc_range().1;
    assert_eq!(main_length, 11);
    assert_eq!(fib.get_footnote_range(), Some((11, 17)));
    assert_eq!(fib.get_header_range(), Some((17, 34)));
    assert_eq!(fib.get_endnote_range(), Some((34, 40)));

    let header_plcf = table_field(&fib, &table_stream, 11);
    assert_eq!(header_plcf.len(), 14 * 4);
    let header_cps = cps(header_plcf);
    let (header_start, header_end) = fib.get_header_range().unwrap();
    assert_eq!(header_cps[7], 0);
    assert_eq!(header_cps[8], 8);
    assert_eq!(header_cps[9], 8);
    assert_eq!(header_cps[10], 16);
    assert_eq!(header_cps[12], 16);
    assert_eq!(header_cps[13], 17);
    assert_eq!(header_cps[12], header_end - header_start - 1);

    let footnote_ref = table_field(&fib, &table_stream, 2);
    assert_eq!(footnote_ref.len(), 10);
    assert_eq!(cps(&footnote_ref[..8]), vec![4, main_length]);
    assert_eq!(
        u16::from_le_bytes(footnote_ref[8..10].try_into().unwrap()),
        2
    );

    let footnote_txt = table_field(&fib, &table_stream, 3);
    assert_eq!(cps(footnote_txt), vec![0, 5, 6]);

    let endnote_ref = table_field(&fib, &table_stream, 46);
    assert_eq!(endnote_ref.len(), 10);
    assert_eq!(cps(&endnote_ref[..8]), vec![9, main_length]);
    assert_eq!(
        u16::from_le_bytes(endnote_ref[8..10].try_into().unwrap()),
        3
    );

    let endnote_txt = table_field(&fib, &table_stream, 47);
    assert_eq!(cps(endnote_txt), vec![0, 5, 6]);

    let mut package = Reader::from_reader(Cursor::new(document_bytes)).unwrap();
    let document = package.document().unwrap();
    assert_eq!(document.footnotes().unwrap()[0].reference_position, 4);
    assert_eq!(document.endnotes().unwrap()[0].reference_position, 9);
    assert_eq!(document.headers().unwrap().len(), 1);
    assert_eq!(document.footers().unwrap().len(), 1);
}
