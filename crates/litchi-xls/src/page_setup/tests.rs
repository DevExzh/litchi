use super::*;
use crate::leniency::{Defect, ToleranceReport};

fn setup(flags: u16) -> [u8; 34] {
    let mut data = [0u8; 34];
    data[0..2].copy_from_slice(&1u16.to_le_bytes());
    data[2..4].copy_from_slice(&100u16.to_le_bytes());
    data[6..8].copy_from_slice(&1u16.to_le_bytes());
    data[8..10].copy_from_slice(&1u16.to_le_bytes());
    data[10..12].copy_from_slice(&flags.to_le_bytes());
    data[12..14].copy_from_slice(&600u16.to_le_bytes());
    data[14..16].copy_from_slice(&600u16.to_le_bytes());
    data[16..24].copy_from_slice(&0.5f64.to_le_bytes());
    data[24..32].copy_from_slice(&0.5f64.to_le_bytes());
    data[32..34].copy_from_slice(&1u16.to_le_bytes());
    data
}

impl PageSetupCollector {
    fn feed(&mut self, record_type: u16, data: &[u8]) -> Result<()> {
        let mut report = ToleranceReport::default();
        self.feed_record(record_type, data, &mut RecordRepairs::new(&mut report, 0))
    }
}

/// Parse page breaks, returning them and the repairs recorded.
fn page_breaks(data: &[u8], record_type: u16) -> Result<(Vec<PageBreak>, Vec<(Defect, u32)>)> {
    let mut report = ToleranceReport::default();
    let breaks = parse_page_breaks(data, record_type, &mut RecordRepairs::new(&mut report, 9))?;
    let repairs = report
        .defects()
        .iter()
        .map(|entry| {
            assert_eq!(entry.ordinal(), 9);
            (entry.defect(), entry.observed())
        })
        .collect();
    Ok((breaks, repairs))
}

fn compressed(text: &str) -> Vec<u8> {
    let mut data = Vec::with_capacity(3 + text.len());
    data.extend_from_slice(&(text.len() as u16).to_le_bytes());
    data.push(0);
    data.extend_from_slice(text.as_bytes());
    data
}

#[test]
fn parses_typed_page_setup() {
    let mut collector = PageSetupCollector::new();
    collector
        .feed(HEADER_RECORD_TYPE, &compressed("&Ctitle"))
        .unwrap();
    collector.feed(FOOTER_RECORD_TYPE, &[]).unwrap();
    collector.feed(HCENTER_RECORD_TYPE, &[1, 0]).unwrap();
    collector.feed(VCENTER_RECORD_TYPE, &[0, 0]).unwrap();
    collector
        .feed(LEFT_MARGIN_RECORD_TYPE, &0.7f64.to_le_bytes())
        .unwrap();
    collector.feed(SETUP_RECORD_TYPE, &setup(0x0002)).unwrap();
    let page = collector.finish().unwrap().unwrap();
    assert_eq!(page.header(), "&Ctitle");
    assert!(page.is_horizontally_centered());
    assert_eq!(
        page.print_setup().orientation(),
        Some(PrintOrientation::Portrait)
    );
    assert_eq!(page.print_setup().horizontal_resolution_dpi(), Some(600));
    assert_eq!(
        parse_header_footer(&compressed("&Cone && two &&&&"), HEADER_RECORD_TYPE).unwrap(),
        "&Cone && two &&&&"
    );
}

#[test]
fn rejects_malformed_and_duplicate_page_records() {
    assert!(parse_header_footer(&[1, 0], HEADER_RECORD_TYPE).is_err());
    assert!(parse_header_footer(&[0, 0], HEADER_RECORD_TYPE).is_err());
    assert!(parse_bool(&[2, 0], HCENTER_RECORD_TYPE).is_err());
    assert!(parse_margin(&f64::NAN.to_le_bytes(), LEFT_MARGIN_RECORD_TYPE).is_err());
    assert!(
        parse_setup(
            &[0; 33],
            &mut RecordRepairs::new(&mut ToleranceReport::default(), 0)
        )
        .is_err()
    );

    let mut collector = PageSetupCollector::new();
    collector.feed(HEADER_RECORD_TYPE, &[]).unwrap();
    assert!(collector.feed(HEADER_RECORD_TYPE, &[]).is_err());

    assert!(page_breaks(&[1, 0, 4, 0, 2, 0, 2], HORIZONTAL_PAGE_BREAKS_RECORD_TYPE).is_err());
    assert!(page_breaks(&[0], VERTICAL_PAGE_BREAKS_RECORD_TYPE).is_err());
    assert_eq!(parse_pls(&[1, 0]).unwrap(), Vec::<u8>::new());
    assert_eq!(parse_pls(&[3, 32, 1, 2, 3]).unwrap(), [1, 2, 3]);
}

#[test]
fn out_of_bounds_page_break_spans_read_as_the_whole_sheet() {
    // An empty span and the 0xFFFF column end producers write.
    let data = [2, 0, 4, 0, 2, 0, 2, 0, 9, 0, 0, 0, 0xff, 0xff];
    let (breaks, repairs) = page_breaks(&data, HORIZONTAL_PAGE_BREAKS_RECORD_TYPE).unwrap();
    let spans = breaks
        .iter()
        .map(|page_break| {
            (
                page_break.position,
                page_break.range_start,
                page_break.range_end,
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(spans, [(4, 0, 255), (9, 0, 255)]);
    let range = Defect::Worksheet(WorksheetDefect::HorizontalPageBreakRange);
    assert_eq!(repairs, [(range, 2), (range, 0xffff)]);

    let data = [1, 0, 0x2c, 0x01, 1, 0, 1, 0];
    let (breaks, repairs) = page_breaks(&data, VERTICAL_PAGE_BREAKS_RECORD_TYPE).unwrap();
    assert_eq!(
        (
            breaks[0].position,
            breaks[0].range_start,
            breaks[0].range_end
        ),
        (255, 0, 65535)
    );
    assert_eq!(
        repairs,
        [(
            Defect::Worksheet(WorksheetDefect::VerticalPageBreakRange),
            1
        )]
    );
}

#[test]
fn unsorted_or_overlapping_page_breaks_keep_their_stored_order() {
    let overlapping = [2, 0, 4, 0, 0, 0, 10, 0, 4, 0, 9, 0, 12, 0];
    let (breaks, repairs) = page_breaks(&overlapping, HORIZONTAL_PAGE_BREAKS_RECORD_TYPE).unwrap();
    assert_eq!(breaks.len(), 2);
    assert_eq!(
        repairs,
        [(
            Defect::Worksheet(WorksheetDefect::HorizontalPageBreakOrder),
            1
        )]
    );
    let unsorted = [2, 0, 9, 0, 0, 0, 255, 0, 4, 0, 0, 0, 255, 0];
    let (breaks, repairs) = page_breaks(&unsorted, HORIZONTAL_PAGE_BREAKS_RECORD_TYPE).unwrap();
    assert_eq!((breaks[0].position, breaks[1].position), (9, 4));
    assert_eq!(repairs.len(), 1);
    let sorted = [2, 0, 4, 0, 0, 0, 255, 0, 9, 0, 0, 0, 255, 0];
    let (_, repairs) = page_breaks(&sorted, HORIZONTAL_PAGE_BREAKS_RECORD_TYPE).unwrap();
    assert!(repairs.is_empty());
}

#[test]
fn reserved_paper_size_is_kept_and_recorded() {
    let mut data = setup(0x0002);
    data[0..2].copy_from_slice(&200u16.to_le_bytes());
    let mut report = ToleranceReport::default();
    let setup = parse_setup(&data, &mut RecordRepairs::new(&mut report, 40)).unwrap();
    assert_eq!(setup.paper_size(), Some(200));
    let entry = report.defects()[0];
    assert_eq!(
        (entry.defect(), entry.ordinal(), entry.observed()),
        (Defect::Worksheet(WorksheetDefect::PaperSize), 40, 200)
    );
}

#[test]
fn a_count_only_empty_header_or_footer_reads_as_empty() {
    let mut collector = PageSetupCollector::new();
    let mut report = ToleranceReport::default();
    for record_type in [HEADER_RECORD_TYPE, FOOTER_RECORD_TYPE] {
        collector
            .feed_record(
                record_type,
                &[0, 0],
                &mut RecordRepairs::new(&mut report, 0),
            )
            .unwrap();
    }
    let page = collector.finish().unwrap().unwrap();
    assert_eq!((page.header(), page.footer()), ("", ""));
    assert_eq!(report.count(WorksheetDefect::HeaderEmptyString), 1);
    assert_eq!(report.count(WorksheetDefect::FooterEmptyString), 1);
}

#[test]
fn partial_page_block_uses_tolerant_defaults() {
    let mut collector = PageSetupCollector::new();
    collector.feed(PRINT_HEADERS_RECORD_TYPE, &[1, 0]).unwrap();
    let page = collector.finish().unwrap().unwrap();
    assert!(page.print_headers());
    assert!(!page.print_gridlines());
    assert!(!page.print_setup().printer_settings_available());
}

#[test]
fn ignores_custom_view_page_records() {
    let mut collector = PageSetupCollector::new();
    collector
        .feed(HEADER_RECORD_TYPE, &compressed("primary"))
        .unwrap();
    collector.feed(USER_SVIEW_BEGIN_RECORD_TYPE, &[]).unwrap();
    collector
        .feed(HEADER_RECORD_TYPE, &compressed("custom"))
        .unwrap();
    collector.feed(USER_SVIEW_END_RECORD_TYPE, &[]).unwrap();
    collector.feed(SETUP_RECORD_TYPE, &setup(0x0002)).unwrap();
    assert_eq!(collector.finish().unwrap().unwrap().header(), "primary");

    let mut omitted = PageSetupCollector::new();
    omitted.feed(SETUP_RECORD_TYPE, &setup(0x0002)).unwrap();
    let page = omitted.finish().unwrap().unwrap();
    assert_eq!(page.header(), "");
    assert_eq!(page.footer(), "");
}

#[test]
fn reads_poi_page_setup_fixtures() {
    use crate::raw::Reader;
    use std::fs::File;
    use std::path::Path;

    let fixture = |name: &str| {
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/spreadsheet")
            .join(name)
    };

    let dbcs = Reader::new(File::open(fixture("DBCSHeader.xls")).unwrap()).unwrap();
    let page = dbcs.xls_worksheet(0).unwrap().page_setup().unwrap();
    assert_eq!(
        page.header(),
        "&L\u{090f}\u{0915}&C\u{0939}\u{094b}\u{0917}\u{093e}&R\u{091c}\u{093e}"
    );
    assert_eq!(
        page.footer(),
        "&L\u{091c}\u{093e}&C\u{091c}\u{093e}&R\u{091c}\u{093e}"
    );
    assert_eq!(
        page.print_setup().orientation(),
        Some(PrintOrientation::Portrait)
    );
    assert_eq!(page.print_setup().paper_size(), Some(1));

    let breaks = Reader::new(File::open(fixture("SimpleWithPageBreaks.xls")).unwrap()).unwrap();
    let page = breaks.xls_worksheet(0).unwrap().page_setup().unwrap();
    assert!(!page.horizontal_page_breaks().is_empty() || !page.vertical_page_breaks().is_empty());
}

fn header_footer_record(flags: u16, counts: [u16; 4], strings: &[u8]) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&HEADER_FOOTER_RECORD_TYPE.to_le_bytes());
    data.extend_from_slice(&[0; 26]);
    data.extend_from_slice(&flags.to_le_bytes());
    for count in counts {
        data.extend_from_slice(&count.to_le_bytes());
    }
    data.extend_from_slice(strings);
    data
}

#[test]
fn parses_header_footer_even_and_first_pages() {
    // Even header "EH" (compressed), even footer empty, first header
    // "文" (UTF-16), first footer empty; scale and align flags set.
    let mut strings = Vec::new();
    strings.push(0);
    strings.extend_from_slice(b"EH");
    strings.push(1);
    strings.extend_from_slice(&0x6587u16.to_le_bytes());
    let data = header_footer_record(0x000F, [2, 0, 1, 0], &strings);

    let parsed = HeaderFooter::parse(&data).unwrap();
    assert!(parsed.diff_odd_even());
    assert!(parsed.diff_first());
    assert!(parsed.scale_with_doc());
    assert!(parsed.align_margins());
    assert_eq!(parsed.even_header(), "EH");
    assert_eq!(parsed.even_footer(), "");
    assert_eq!(parsed.first_header(), "文");
    assert_eq!(parsed.first_footer(), "");
    assert!(parsed.sheet_view_guid().is_none());
    let excel = header_footer_record(
        0x000F,
        [2, 0, 1, 0],
        &[2, 0, 0, b'E', b'H', 1, 0, 1, 0x87, 0x65],
    );
    assert_eq!(parsed.to_payload().unwrap(), excel);
    assert_eq!(HeaderFooter::parse(&excel).unwrap(), parsed);
}

#[test]
fn parses_header_footer_without_strings() {
    let data = header_footer_record(0x000C, [0, 0, 0, 0], &[]);
    let parsed = HeaderFooter::parse(&data).unwrap();
    assert!(!parsed.diff_odd_even());
    assert!(!parsed.diff_first());
    assert!(parsed.scale_with_doc());
    assert!(parsed.align_margins());
    assert_eq!(parsed.to_payload().unwrap(), data);
}

#[test]
fn rejects_malformed_header_footer_records() {
    // Truncated fixed portion.
    assert!(HeaderFooter::parse(&[0; 30]).is_err());
    // Wrong FrtHeader.rt.
    let mut wrong_rt = header_footer_record(0x000C, [0, 0, 0, 0], &[]);
    wrong_rt[0..2].copy_from_slice(&0x0862u16.to_le_bytes());
    assert!(HeaderFooter::parse(&wrong_rt).is_err());
    // Text without its difference flag.
    let mut strings = Vec::new();
    strings.push(0);
    strings.extend_from_slice(b"EH");
    assert!(HeaderFooter::parse(&header_footer_record(0x000C, [2, 0, 0, 0], &strings)).is_err());
    // Character count above the 255-unit limit.
    assert!(HeaderFooter::parse(&header_footer_record(0x000F, [256, 0, 0, 0], &[])).is_err());
    // Trailing garbage after the declared strings.
    assert!(HeaderFooter::parse(&header_footer_record(0x000C, [0, 0, 0, 0], &[0])).is_err());
    // Truncated string payload.
    assert!(HeaderFooter::parse(&header_footer_record(0x0001, [3, 0, 0, 0], &[0, b'E'])).is_err());
}

#[test]
fn header_footer_builder_validates_and_serializes() {
    let mut value = HeaderFooter::default();
    value
        .set_even("&LEven".to_string(), "&CFooter".to_string())
        .unwrap();
    value.set_first("First".to_string(), String::new()).unwrap();
    value.set_scale_with_doc(true);
    value.set_align_margins(true);
    let parsed = HeaderFooter::parse(&value.to_payload().unwrap()).unwrap();
    assert_eq!(parsed, value);

    assert!(value.set_even("x".repeat(256), String::new()).is_err());
}
