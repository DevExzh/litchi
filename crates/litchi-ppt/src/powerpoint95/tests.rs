//! Synthetic `PowerPoint` 95 presentations built record by record.

use super::{Presentation, TextRole};
use crate::package::{Error, OpenOptions, SourceLimitKind, SourceLimits};

const CONTAINER: u32 = 0xFFFF;

fn record(record_type: u32, instance: u32, reference: u32, payload: &[u8]) -> Vec<u8> {
    let mut out = Vec::new();
    out.extend_from_slice(&record_type.to_le_bytes());
    out.extend_from_slice(&instance.to_le_bytes());
    out.extend_from_slice(&u32::try_from(payload.len()).unwrap().to_le_bytes());
    out.extend_from_slice(&reference.to_le_bytes());
    out.extend_from_slice(payload);
    out
}

fn atom(record_type: u32, payload: &[u8]) -> Vec<u8> {
    record(record_type, 0, 0, payload)
}

fn container(record_type: u32, reference: u32, children: &[Vec<u8>]) -> Vec<u8> {
    record(record_type, CONTAINER, reference, &children.concat())
}

/// A shape with text: a placeholder of `placement`, or a text box.
fn text_shape(placement: Option<u8>, bounds: [i32; 4], text: &[u8]) -> Vec<u8> {
    let mut children = Vec::new();
    if let Some(placement) = placement {
        children.push(atom(3011, &[placement, 0, 0x12, 0, 0, 0, 0, 0]));
    }
    let mut anchor = vec![0_u8; 40];
    for (index, edge) in bounds.iter().enumerate() {
        anchor[12 + index * 4..16 + index * 4].copy_from_slice(&edge.to_le_bytes());
    }
    children.push(atom(3009, &anchor));
    children.push(atom(3005, &[0; 56]));
    let mut character_run = u32::try_from(text.len()).unwrap().to_le_bytes().to_vec();
    let mut style = [0; 24];
    style[4] = 24;
    style[8] = 3;
    character_run.extend(atom(4066, &style));
    let run_table = |reference, kind, payload| {
        let mut data = u32::try_from(text.len()).unwrap().to_le_bytes().to_vec();
        data.extend(atom(kind, &vec![0; payload]));
        container(2028, reference, &[record(2030, 0, reference, &data)])
    };
    let runs = container(
        4064,
        0,
        &[
            record(2030, 0, 53, text),
            container(2028, 47, &[record(2030, 0, 47, &character_run)]),
            run_table(48, 4067, 52),
            run_table(49, 4065, 4),
            atom(4013, &[]),
        ],
    );
    let body = container(4002, 0, &[atom(4003, &[0; 36]), atom(4021, &[0; 4]), runs]);
    children.push(container(4001, 30, &[atom(4000, &[0; 16]), body]));
    container(if placement.is_some() { 3010 } else { 3008 }, 19, &children)
}

fn line() -> Vec<u8> {
    container(3014, 19, &[atom(3015, &[0; 16]), atom(3007, &[0; 2])])
}

fn group(shapes: &[Vec<u8>]) -> Vec<u8> {
    container(3001, 0, &[atom(3002, &[0; 8]), container(3000, 20, shapes)])
}

fn slide(shapes: &[Vec<u8>], notes: Option<&[Vec<u8>]>) -> Vec<u8> {
    let mut children = vec![atom(1007, &[0; 8]), atom(1005, &[0; 24])];
    if let Some(notes) = notes {
        children.push(container(
            1008,
            0,
            &[atom(1009, &[0; 8]), container(3000, 20, notes)],
        ));
    }
    children.push(atom(1015, &[0; 12]));
    // The background shape sits beside the drawing.
    children.push(container(3008, 28, &[atom(3009, &[0; 40])]));
    children.push(container(3000, 20, shapes));
    container(1006, 16, &children)
}

fn document_stream(slides: &[Vec<u8>], declared: u32) -> Vec<u8> {
    let mut document_atom = vec![0_u8; 44];
    document_atom[..4].copy_from_slice(&5760_i32.to_le_bytes());
    document_atom[4..8].copy_from_slice(&4320_i32.to_le_bytes());
    let mut list = vec![atom(2001, &declared.to_le_bytes())];
    list.extend_from_slice(slides);
    let document = container(
        1000,
        0,
        &[
            atom(1001, &document_atom),
            container(
                1010,
                21,
                &[container(
                    2006,
                    23,
                    &[container(
                        4028,
                        0,
                        &[container(
                            4037,
                            0,
                            &[atom(4038, &[0; 4]), atom(4033, &[1, 0, 9, 0])],
                        )],
                    )],
                )],
            ),
            container(2000, 10, &list),
            container(2000, 11, &[atom(2001, &0_u32.to_le_bytes())]),
            atom(1002, &[]),
        ],
    );
    container(3, 0, &[document, atom(10, &[0; 8])])
}

fn header_stream() -> Vec<u8> {
    let mut header = b"Microsoft (R) PowerPoint (R) Windows  \0".to_vec();
    header.extend_from_slice(&[7, 0, 0, 0, 0xF0, 3, 0, 0]);
    header.resize(57, 0);
    header
}

fn compound_file(streams: &[(&[&str], &[u8])]) -> Vec<u8> {
    let mut writer = litchi_cfb::OleWriter::new();
    for (path, data) in streams {
        writer.create_stream(path, data).unwrap();
    }
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn presentation_file(document: &[u8]) -> Vec<u8> {
    compound_file(&[
        (&["PowerPoint Document"], document),
        (&["Header"], &header_stream()),
        (&["PersistentStorage Directory"], &[0; 62]),
        (&["Current User"], b"\x04\0\0\0USER"),
    ])
}

fn sample() -> Vec<u8> {
    let first = slide(
        &[
            text_shape(Some(15), [-2448, -720, 2448, 0], b"Opening"),
            text_shape(Some(16), [-2016, 288, 2016, 1392], b"Sub\x0btitle"),
        ],
        Some(&[
            container(3010, 19, &[atom(3011, &[19, 0, 0x12, 0, 0, 0, 0, 0])]),
            text_shape(Some(14), [-2000, 0, 2000, 2000], b"Speaker \x93notes\x94"),
        ]),
    );
    let second = slide(
        &[
            text_shape(Some(12), [-2448, -1776, 2448, -1056], b"Agenda\r"),
            line(),
            text_shape(Some(13), [-2448, -912, 2448, 1680], b"One\rTwo\r"),
            group(&[text_shape(None, [-100, 1700, 100, 1900], b"Grouped")]),
            text_shape(None, [3000, 0, 3500, 100], b"Off page"),
        ],
        None,
    );
    presentation_file(&document_stream(&[first, second], 2))
}

#[test]
fn slides_are_read_in_list_order_with_their_text_and_notes() {
    let presentation = Presentation::from_bytes(&sample()).unwrap();
    assert_eq!(presentation.version().major(), 7);
    assert_eq!(presentation.version().name(), "PowerPoint 95");
    assert_eq!(presentation.slide_size().width, 5760);
    assert_eq!(presentation.slide_count(), 2);
    assert_eq!(presentation.picture_count(), 1);
    assert_eq!(presentation.embedded_object_count(), 0);

    let first = &presentation.slides()[0];
    assert_eq!(first.number(), 1);
    assert_eq!(first.title(), Some("Opening"));
    assert_eq!(first.texts()[1].role(), TextRole::Body);
    assert_eq!(first.texts()[1].text(), "Sub\u{b}title");
    assert_eq!(first.text(), "Opening\nSub\ntitle");
    assert_eq!(first.notes().len(), 1);
    assert_eq!(
        first.notes_text().as_deref(),
        Some("Speaker \u{201c}notes\u{201d}")
    );
    assert_eq!(first.shape_count(), 2);

    let second = &presentation.slides()[1];
    assert_eq!(second.title(), Some("Agenda"));
    let roles: Vec<_> = second.texts().iter().map(|text| text.role()).collect();
    assert_eq!(
        roles,
        [
            TextRole::Title,
            TextRole::Body,
            TextRole::TextBox,
            TextRole::TextBox
        ]
    );
    assert_eq!(
        second.texts()[1].paragraphs().collect::<Vec<_>>(),
        ["One", "Two"]
    );
    assert_eq!(second.texts()[2].text(), "Grouped");
    assert_eq!(second.notes_text(), None);
    // The title, the line, the body, the group and its text box, the text box.
    assert_eq!(second.shape_count(), 6);
    let size = presentation.slide_size();
    assert!(second.texts()[0].bounds().unwrap().is_within(size));
    assert!(!second.texts()[3].bounds().unwrap().is_within(size));

    assert_eq!(
        presentation.text(),
        "Opening\nSub\ntitle\n\nAgenda\nOne\nTwo\nGrouped\nOff page\n\nSpeaker \u{201c}notes\u{201d}"
    );
    assert!(presentation.tolerance_report().is_clean());
}

#[test]
fn the_exact_source_is_the_only_output() {
    let bytes = sample();
    let presentation = Presentation::from_bytes(&bytes).unwrap();
    assert_eq!(presentation.to_bytes().unwrap(), bytes);
    let mut sink = Vec::new();
    presentation.write_to(&mut sink).unwrap();
    assert_eq!(sink, bytes);
}

#[test]
fn the_native_package_still_names_the_version() {
    let error = crate::Package::from_bytes(&sample()).unwrap_err();
    assert!(
        matches!(
            error,
            Error::UnsupportedVersion {
                name: "PowerPoint 95"
            }
        ),
        "{error}"
    );
}

#[test]
fn a_powerpoint_97_presentation_is_not_read_here() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/ppt/ppt_with_png.ppt");
    let bytes = std::fs::read(path).unwrap();
    let error = Presentation::from_bytes(&bytes).unwrap_err();
    assert!(matches!(error, Error::InvalidFormat(_)), "{error}");
    let ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    assert!(
        Presentation::from_ole_file_if_powerpoint95(ole, OpenOptions::default())
            .unwrap()
            .is_err()
    );
}

#[test]
fn a_dual_storage_without_a_document_falls_back_to_the_root() {
    let document = document_stream(&[], 0);
    let mut writer = litchi_cfb::OleWriter::new();
    writer.create_storage(&["PP97_DUALSTORAGE"]).unwrap();
    for (path, data) in [
        (&["PowerPoint Document"][..], &document[..]),
        (&["Header"][..], &header_stream()[..]),
        (&["PersistentStorage Directory"][..], &[0_u8; 62][..]),
    ] {
        writer.create_stream(path, data).unwrap();
    }
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let bytes = output.into_inner();
    let deck = Presentation::from_bytes(&bytes).unwrap();
    assert_eq!(deck.version().major(), 7);
    assert_eq!(deck.embedded_object_count(), 0);
    assert_eq!(deck.to_bytes().unwrap(), bytes);
    assert!(Presentation::is_powerpoint95(deck.shared_ole_file()));
}

#[test]
fn a_slide_count_that_disagrees_with_the_list_is_corrupt() {
    let bytes = presentation_file(&document_stream(&[slide(&[], None)], 2));
    let error = Presentation::from_bytes(&bytes).unwrap_err();
    assert!(matches!(error, Error::Corrupted(_)), "{error}");
}

#[test]
fn a_record_that_overruns_its_container_is_corrupt() {
    let mut document = document_stream(&[slide(&[], None)], 1);
    // The Document record's length now runs past the root record.
    let document_length = 16 + 8;
    let length = u32::from_le_bytes(
        document[document_length..document_length + 4]
            .try_into()
            .unwrap(),
    );
    document[document_length..document_length + 4].copy_from_slice(&(length + 100).to_le_bytes());
    let error = Presentation::from_bytes(&presentation_file(&document)).unwrap_err();
    assert!(matches!(error, Error::Corrupted(_)), "{error}");
}

#[test]
fn a_document_without_a_slide_list_is_corrupt() {
    let document = container(
        3,
        0,
        &[
            container(1000, 0, &[atom(1001, &[0; 44])]),
            atom(10, &[0; 8]),
        ],
    );
    let error = Presentation::from_bytes(&presentation_file(&document)).unwrap_err();
    assert!(matches!(error, Error::Corrupted(_)), "{error}");
}

#[test]
fn record_counts_and_nesting_are_bounded() {
    let limits = SourceLimits::builder()
        .max_events(8)
        .unwrap()
        .build()
        .unwrap();
    let error =
        Presentation::from_bytes_with_options(&sample(), OpenOptions::new().source_limits(limits))
            .unwrap_err();
    assert!(
        matches!(
            error,
            Error::Limit {
                kind: SourceLimitKind::Events,
                ..
            }
        ),
        "{error}"
    );

    let mut nested = text_shape(None, [0, 0, 1, 1], b"deep");
    for _ in 0..300 {
        nested = group(&[nested]);
    }
    let bytes = presentation_file(&document_stream(&[slide(&[nested], None)], 1));
    let error = Presentation::from_bytes(&bytes).unwrap_err();
    assert!(
        matches!(
            error,
            Error::Limit {
                kind: SourceLimitKind::Depth,
                ..
            }
        ),
        "{error}"
    );
}

/// A `SummaryInformation` property set holding only the code page.
fn summary_information(code_page: i16) -> Vec<u8> {
    let mut out = Vec::new();
    out.extend_from_slice(&0xFFFE_u16.to_le_bytes());
    out.extend_from_slice(&0_u16.to_le_bytes());
    out.extend_from_slice(&0x0002_0006_u32.to_le_bytes());
    out.extend_from_slice(&[0; 16]);
    out.extend_from_slice(&1_u32.to_le_bytes());
    out.extend_from_slice(&[
        0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3,
        0xD9,
    ]);
    out.extend_from_slice(&48_u32.to_le_bytes());
    out.extend_from_slice(&24_u32.to_le_bytes());
    out.extend_from_slice(&1_u32.to_le_bytes());
    out.extend_from_slice(&1_u32.to_le_bytes());
    out.extend_from_slice(&16_u32.to_le_bytes());
    out.extend_from_slice(&2_u16.to_le_bytes());
    out.extend_from_slice(&0_u16.to_le_bytes());
    out.extend_from_slice(&code_page.to_le_bytes());
    out.extend_from_slice(&0_u16.to_le_bytes());
    out
}

#[test]
fn text_its_code_page_cannot_decode_is_replaced_and_recorded() {
    let document = document_stream(
        &[slide(
            &[text_shape(Some(12), [0, 0, 1, 1], b"A\x81\x20B")],
            None,
        )],
        1,
    );
    let bytes = compound_file(&[
        (&["PowerPoint Document"], &document),
        (&["Header"], &header_stream()),
        (&["PersistentStorage Directory"], &[0; 62]),
        (&["\u{5}SummaryInformation"], &summary_information(932)),
    ]);
    let presentation = Presentation::from_bytes(&bytes).unwrap();
    let title = presentation.slides()[0].title().unwrap();
    assert!(title.contains('\u{FFFD}'), "{title:?}");
    let defects: Vec<_> = presentation
        .tolerance_report()
        .defects()
        .iter()
        .filter(|entry| {
            entry.defect
                == crate::leniency::Defect::PowerPoint95(
                    crate::leniency::PowerPoint95Defect::MalformedText,
                )
        })
        .collect();
    assert_eq!(defects.len(), 1);
    assert_eq!(defects[0].context, 932);
}

#[test]
fn a_header_naming_version_4_is_not_powerpoint_40() {
    let mut header = header_stream();
    header[0x27] = 4;
    let bytes = compound_file(&[
        (&["PowerPoint Document"], &document_stream(&[], 0)),
        (&["Header"], &header),
        (&["PersistentStorage Directory"], &[0; 62]),
    ]);
    let version = Presentation::from_bytes(&bytes).unwrap().version();
    assert_eq!(version.major(), 4);
    assert!(!version.is_powerpoint40());
    assert_eq!(version.name(), "PowerPoint 95 or earlier");
}

#[test]
fn runs_cover_the_normalized_utf8_text_and_refuse_bad_lengths() {
    let shape = text_shape(None, [0, 0, 1, 1], b"A\x96B\r");
    let mut document = document_stream(&[slide(&[shape], None)], 1);
    let source = Presentation::from_bytes(&presentation_file(&document)).unwrap();
    let shape = &source.slides()[0].texts()[0];
    let run = &shape.runs()[0];
    assert_eq!(&shape.text()[run.range()], "A–B");
    assert_eq!(run.font_size(), Some(24));
    assert!(run.bold() && run.italic() && !run.underline());
    let at = document
        .windows(4)
        .position(|b| b == 4066_u32.to_le_bytes())
        .unwrap();
    for length in [0_u32, 3, 5, u32::MAX] {
        document[at - 4..at].copy_from_slice(&length.to_le_bytes());
        assert!(matches!(
            Presentation::from_bytes(&presentation_file(&document)),
            Err(Error::Corrupted(_))
        ));
    }
}

#[test]
fn record_bytes_and_breaks_respect_the_caller_limits() {
    let bytes = presentation_file(&document_stream(
        &[slide(
            &[text_shape(None, [0, 0, 1, 1], &[b'\x0b'; 512])],
            None,
        )],
        1,
    ));
    for (limits, expected) in [
        (
            SourceLimits::builder().max_record_bytes(96).unwrap(),
            SourceLimitKind::RecordBytes,
        ),
        (
            SourceLimits::builder().max_events(128).unwrap(),
            SourceLimitKind::Events,
        ),
    ] {
        let error = Presentation::from_bytes_with_options(
            &bytes,
            OpenOptions::new().source_limits(limits.build().unwrap()),
        )
        .unwrap_err();
        assert!(
            matches!(error, Error::Limit {kind, ..} if kind == expected),
            "{error}"
        );
    }
}

#[test]
fn corrupt_native_copy_does_not_expose_stale_95_text() {
    let shape = text_shape(None, [0, 0, 1, 1], b"Previous version");
    let root = document_stream(&[slide(&[shape], None)], 1);
    let mut writer = litchi_cfb::OleWriter::new();
    writer.create_storage(&["PP97_DUALSTORAGE"]).unwrap();
    writer
        .create_stream(&["PP97_DUALSTORAGE", "PowerPoint Document"], &[0; 8])
        .unwrap();
    writer
        .create_stream(&["PowerPoint Document"], &root)
        .unwrap();
    writer.create_stream(&["Header"], &header_stream()).unwrap();
    writer
        .create_stream(&["PersistentStorage Directory"], &[0; 62])
        .unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let bytes = output.into_inner();
    assert!(matches!(
        Presentation::from_bytes(&bytes),
        Err(Error::InvalidFormat(_))
    ));
    assert!(crate::Package::from_bytes(&bytes).is_err());
}

#[test]
fn missing_and_duplicate_page_drawings_are_corrupt() {
    let drawing = container(3000, 20, &[]);
    for parts in [Vec::new(), vec![drawing.clone(), drawing]] {
        let slide = container(1006, 16, &parts);
        let input = presentation_file(&document_stream(&[slide], 1));
        assert!(matches!(
            Presentation::from_bytes(&input),
            Err(Error::Corrupted(_))
        ));
    }
}

#[test]
fn recognized_text_bodies_require_containers_and_runs() {
    for kind in [4002, 4068] {
        for bad in [
            atom(kind, &[0; 16]),
            container(kind, 0, &[]),
            container(kind, 0, &[container(4064, 0, &[])]),
        ] {
            let shape = container(3008, 19, &[container(4001, 30, &[bad])]);
            let bytes = presentation_file(&document_stream(&[slide(&[shape], None)], 1));
            assert!(matches!(
                Presentation::from_bytes(&bytes),
                Err(Error::Corrupted(_))
            ));
        }
    }
}

#[test]
fn each_run_table_has_a_typed_header_and_exact_coverage() {
    let shape = text_shape(None, [0, 0, 1, 1], b"hello");
    let original = document_stream(&[slide(&[shape], None)], 1);
    for kind in [4065_u32, 4066, 4067] {
        let start = original
            .windows(4)
            .position(|b| b == kind.to_le_bytes())
            .unwrap()
            - 4;
        for (field, value) in [(0, 0_u32), (0, 4), (0, u32::MAX), (4, 0), (8, 1), (12, 1)] {
            let mut bytes = original.clone();
            bytes[start + field..start + field + 4].copy_from_slice(&value.to_le_bytes());
            assert!(
                matches!(
                    Presentation::from_bytes(&presentation_file(&bytes)),
                    Err(Error::Corrupted(_))
                ),
                "{kind} {field}"
            );
        }
    }
}

#[test]
fn text_metadata_and_master_reads_leave_run_slices_unallocated() {
    for name in ["405073.ppt", "435894.ppt", "922301.ppt"] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/govdocs1/ppt")
            .join(name);
        let bytes = std::fs::read(&path).unwrap();
        let eager = Presentation::from_bytes(&bytes).unwrap();
        let positional = Presentation::open(path).unwrap();
        assert_eq!(eager.text(), positional.text());
        assert_eq!(eager.metadata().title, positional.metadata().title);
        for deck in [&eager, &positional] {
            for shape in deck
                .slides()
                .iter()
                .flat_map(|s| s.texts().iter().chain(s.notes()))
                .chain(deck.masters().iter().flat_map(|m| m.texts()))
            {
                assert!(!shape.runs.is_expanded());
                let streamed = shape.character_runs().collect::<Vec<_>>();
                assert!(!shape.runs.is_expanded());
                assert_eq!(shape.runs(), streamed);
                if !streamed.is_empty() {
                    assert!(shape.runs.is_expanded());
                }
            }
        }
        assert_eq!(eager.slides(), positional.slides());
    }
}

#[test]
fn split_headers_run_tables_and_multibyte_text_match_a_contiguous_document() {
    let first = text_shape(Some(12), [0, 0, 100, 100], b"Title \x96 agenda");
    let second = text_shape(None, [10, 30, 90, 90], b"Caf\xe9\rSecond\x0bline");
    let stream = document_stream(&[slide(&[first], Some(&[second]))], 1);
    let expected = Presentation::from_bytes(&presentation_file(&stream)).unwrap();
    for width in [7, 13, 31, 128, 512] {
        let mut walk =
            super::Walk::fragmented(stream.chunks(width).collect(), SourceLimits::default());
        let mut decoder = super::Decoder::new(
            litchi_codepage::Ansi::WINDOWS_1252.mbcs(),
            crate::PowerPoint95Defect::MalformedText,
        );
        let deck = super::read_deck(&mut walk, &mut decoder).unwrap();
        decoder.seal(None);
        assert_eq!(deck.slides, expected.slides());
    }
}

#[test]
fn a_character_split_across_styles_inherits_the_completing_run() {
    use super::runs::{Layout, RichText};

    for (id, letter) in [(932, "あ"), (936, "册"), (949, "한"), (950, "漢")] {
        let page = litchi_codepage::Mbcs::new(id).unwrap();
        let encoded = page.encode(letter).unwrap();
        for (layout, width, font) in [(Layout::Windows, 16, 4), (Layout::Ppt95, 44, 20)] {
            let mut decoder = super::Decoder::new(page, crate::PowerPoint95Defect::MalformedText);
            decoder.font(0, b"Arial", None);
            decoder.font(1, b"Times New Roman", None);
            decoder.font(2, b"Wingdings", None);
            let mut table = Vec::new();
            for (length, face) in [(2_u32, 0), (2, 1), (1, 2), (1, 1), (2, 0)] {
                let mut entry = vec![0; width];
                entry[..4].copy_from_slice(&length.to_le_bytes());
                entry[font] = face;
                table.extend(entry);
            }
            let bytes = [b"A".as_slice(), &encoded, b"BH", &encoded, b"C"].concat();
            let rich = RichText::read(&mut decoder, &bytes, &table, layout).unwrap();
            assert!(decoder.seal(None).is_clean());
            let text = rich.runs.text(&rich.text);
            assert_eq!(text, format!("A{letter}B☟{letter}C"));
            let streamed = rich.runs.iter(text.len()).collect::<Vec<_>>();
            assert_eq!(rich.runs.get(text.len()), streamed);
            // The fourth run holds only a lead byte and produces no text.
            assert_eq!(streamed.len(), 4);
            assert_eq!(&text[streamed[1].range()], format!("{letter}B"));
            assert_eq!(streamed[1].font_index(), 1);
            assert_eq!(&text[streamed[3].range()], format!("{letter}C"));
            assert_eq!(streamed[3].font_index(), 0);
        }
    }
}

#[test]
fn a_pending_byte_stays_with_its_code_page_and_text_box() {
    use super::runs::{Layout, RichText};
    for (layout, width, font) in [(Layout::Windows, 16, 4), (Layout::Ppt95, 44, 20)] {
        let mut decoder = super::Decoder::new(
            litchi_codepage::Mbcs::WINDOWS_1252,
            crate::PowerPoint95Defect::MalformedText,
        );
        decoder.font(0, b"MS Gothic", Some(0x80));
        decoder.font(1, b"SimSun", Some(0x86));
        decoder.font(2, b"Wingdings", Some(0x80));
        decoder.font(3, b"MS Mincho", Some(0x80));
        let mut read = |bytes: &[u8], faces: &[u8]| {
            let mut table = vec![0; faces.len() * width];
            for (entry, &face) in table.chunks_exact_mut(width).zip(faces) {
                entry[0] = 1;
                entry[font] = face;
            }
            RichText::read(&mut decoder, bytes, &table, layout).unwrap()
        };
        // 82 60 is a valid Shift JIS character even though 60 is ASCII.
        // Only the first pair of faces may complete it together.
        let ordinary = read(b"\x82\x60\x82\x60\x82", &[0, 3, 0, 1, 1]);
        let glyph = read(b"\x60\x82H\x60\x82", &[1, 0, 2, 0, 0]);
        let next = read(b"\x60", &[0]);
        let report = decoder.seal(None);
        assert_eq!(ordinary.runs.text(&ordinary.text), "Ａ�\x60�");
        assert_eq!(glyph.runs.text(&glyph.text), "\x60�☟\x60�");
        assert_eq!(next.runs.text(&next.text), "\x60");
        assert_eq!(
            report
                .defects()
                .iter()
                .map(|d| d.context)
                .collect::<Vec<_>>(),
            [932, 936, 932, 932]
        );
    }
}

#[test]
fn windows_script_charsets_select_ordinary_run_bytes() {
    use super::runs::{Layout, RichText};
    for (charset, byte, expected) in [
        (0xa1, 0xd9, "Ω"),
        (0xa2, 0xd0, "Ğ"),
        (0xa3, 0xf5, "ơ"),
        (0xb1, 0xe0, "א"),
        (0xb2, 0xda, "ع"),
        (0xba, 0xde, "Ž"),
        (0xde, 0xa1, "ก"),
        (0, 0xe9, "é"),
        (1, 0xe9, "é"),
        (2, 0xe9, "é"),
        (0xff, 0xe9, "é"),
        (0x7f, 0xe9, "é"),
    ] {
        let mut decoder = super::Decoder::new(
            litchi_codepage::Mbcs::WINDOWS_1252,
            crate::PowerPoint95Defect::MalformedText,
        );
        decoder.font(0, b"Arial", Some(charset));
        let mut table = [0; 44];
        table[0] = 1;
        let rich = RichText::read(&mut decoder, &[byte], &table, Layout::Ppt95).unwrap();
        assert!(decoder.seal(None).is_clean());
        assert_eq!(rich.runs.text(&rich.text), expected, "{charset:#x}");
    }
}
