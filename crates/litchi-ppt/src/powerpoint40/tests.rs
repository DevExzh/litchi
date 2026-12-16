//! Synthetic `PowerPoint` 4.0 presentations built from the documented
//! layout of the `PP40` stream, in both byte orders.

use super::{Order, Presentation, TextRole};
use crate::package::{Error, OpenOptions, SourceLimitKind, SourceLimits};

/// Little- or big-endian integer encoding for one stream.
#[derive(Clone, Copy)]
struct Writer(Order);

impl Writer {
    fn u16(self, value: u16) -> [u8; 2] {
        match self.0 {
            Order::Little => value.to_le_bytes(),
            Order::Big => value.to_be_bytes(),
        }
    }

    fn u32(self, value: u32) -> [u8; 4] {
        match self.0 {
            Order::Little => value.to_le_bytes(),
            Order::Big => value.to_be_bytes(),
        }
    }

    /// A rectangle in the stream's edge order.
    fn rectangle(self, [left, top, right, bottom]: [i16; 4]) -> Vec<u8> {
        let edges = match self.0 {
            Order::Little => [left, top, right, bottom],
            Order::Big => [top, left, bottom, right],
        };
        edges
            .iter()
            .flat_map(|edge| self.u16(u16::from_ne_bytes(edge.to_ne_bytes())))
            .collect()
    }

    /// A text block: header, padded characters and the four tagged tables,
    /// with one character run and one paragraph run per paragraph.
    fn block(self, bounds: [i16; 4], text: &[u8]) -> Vec<u8> {
        let length = u32::try_from(text.len()).unwrap();
        let mut out = vec![0_u8; 58];
        out[8..16].copy_from_slice(&self.rectangle(bounds));
        out[52..54].copy_from_slice(&self.u16(1));
        out[54..58].copy_from_slice(&self.u32(length));
        out.extend_from_slice(text);
        if text.len() % 2 == 1 {
            out.push(0x06);
        }
        out.extend_from_slice(&self.u16(0x0C));
        out.extend_from_slice(&self.u32(length));
        out.extend_from_slice(&self.u16(0x10));
        out.extend_from_slice(&self.u32(1));
        out.extend_from_slice(&self.u32(length));
        out.extend_from_slice(&[0; 12]);
        out.extend_from_slice(&self.u16(0x18));
        out.extend_from_slice(&self.u32(length));
        let paragraphs: Vec<&[u8]> = text.split_inclusive(|byte| *byte == b'\r').collect();
        out.extend_from_slice(&self.u16(0x1C));
        out.extend_from_slice(&self.u32(u32::try_from(paragraphs.len()).unwrap()));
        for paragraph in paragraphs {
            out.extend_from_slice(&self.u32(u32::try_from(paragraph.len()).unwrap()));
            out.extend_from_slice(&[0; 24]);
        }
        out
    }

    /// A text object: the other shapes' blocks, then the title and body
    /// placeholder blocks.
    fn text_object(self, title: Option<&[u8]>, body: Option<&[u8]>, others: &[&[u8]]) -> Vec<u8> {
        let mut blocks = Vec::new();
        for (index, other) in others.iter().enumerate() {
            let top = i16::try_from(index).unwrap() * 100;
            blocks.extend(self.block([-100, top, 100, top + 50], other));
        }
        let placeholders = 14 + blocks.len();
        let mut title_offset = 0;
        if let Some(title) = title {
            title_offset = 14 + blocks.len();
            blocks.extend(self.block([-2630, -1939, 2630, -1277], title));
        }
        let mut body_offset = 0;
        if let Some(body) = body {
            body_offset = 14 + blocks.len();
            blocks.extend(self.block([-2630, -1075, 2630, 1939], body));
        }
        let mut out = Vec::new();
        out.extend_from_slice(&self.u32(u32::try_from(title_offset).unwrap()));
        out.extend_from_slice(&self.u32(u32::try_from(body_offset).unwrap()));
        out.extend_from_slice(&self.u16(0));
        out.extend_from_slice(&self.u32(u32::try_from(placeholders).unwrap()));
        out.extend(blocks);
        out
    }
}

/// The objects of a stream under construction, by identifier.
struct Builder {
    writer: Writer,
    objects: Vec<(u8, Vec<u8>)>,
}

impl Builder {
    fn new(order: Order) -> Self {
        Self {
            writer: Writer(order),
            objects: Vec::new(),
        }
    }

    fn add(&mut self, flags: u8, bytes: Vec<u8>) -> u32 {
        self.objects.push((flags, bytes));
        u32::try_from(self.objects.len() - 1).unwrap()
    }

    /// A drawing over a text object and `shapes` shape records.
    fn drawing(&mut self, text: Vec<u8>, shapes: usize) -> u32 {
        let text = self.add(0x80, text);
        let shapes = self.add(0x80, vec![0; 32 * shapes]);
        let mut drawing = vec![0_u8; 38];
        drawing[..4].copy_from_slice(&self.writer.u32(text));
        drawing[4..8].copy_from_slice(&self.writer.u32(shapes));
        self.add(0x80, drawing)
    }

    fn slide(&mut self, drawing: u32, notes: Option<u32>) -> u32 {
        let mut slide = vec![0_u8; 34];
        slide[8..12].copy_from_slice(&self.writer.u32(drawing));
        slide[12..16].copy_from_slice(&self.writer.u32(notes.unwrap_or(0)));
        self.add(0x80, slide)
    }

    /// The finished stream: the slide list, the document object as the
    /// last object, the header, a 5-byte preview and the object table.
    fn finish(mut self, slides: &[u32], held: u16) -> Vec<u8> {
        let writer = self.writer;
        let count = u16::try_from(slides.len()).unwrap();
        let mut list = vec![0_u8; 16];
        list[..2].copy_from_slice(&writer.u16(count));
        for slide in slides {
            list.extend_from_slice(&[0; 12]);
            list.extend_from_slice(&writer.u32(*slide));
        }
        let list = self.add(0x80, list);
        let mut holder = vec![0_u8; 22];
        holder[6..10].copy_from_slice(&writer.u32(list));
        holder[12..14].copy_from_slice(&writer.u16(held));
        let holder = self.add(0x80, holder);
        let mut document = vec![0_u8; 146];
        document[8..16].copy_from_slice(&writer.rectangle([-2880, -2160, 2880, 2160]));
        document[34..38].copy_from_slice(&writer.u32(holder));
        let document = self.add(0x80, document);

        let preview = 5_usize;
        let table = 0x1C + preview;
        let mut offset = table + 8 * self.objects.len();
        let mut entries = Vec::new();
        for (flags, bytes) in &self.objects {
            let length = u32::try_from(bytes.len()).unwrap() | (u32::from(*flags) << 24);
            entries.extend_from_slice(&writer.u32(length));
            entries.extend_from_slice(&writer.u32(u32::try_from(offset).unwrap()));
            offset += bytes.len();
        }
        let mut out = Vec::new();
        out.extend_from_slice(&writer.u32(super::SIGNATURE));
        out.extend_from_slice(&writer.u32(4));
        out.extend_from_slice(&writer.u32(u32::try_from(table).unwrap()));
        out.extend_from_slice(&writer.u16(u16::try_from(self.objects.len()).unwrap()));
        out.extend_from_slice(&writer.u16(u16::try_from(table - 0x14).unwrap()));
        out.extend_from_slice(&writer.u32(u32::try_from(offset).unwrap()));
        out.extend_from_slice(&writer.u16(0x66));
        out.extend_from_slice(&writer.u16(u16::try_from(document).unwrap()));
        out.extend_from_slice(&writer.u32(u32::try_from(preview).unwrap()));
        out.extend_from_slice(&[0; 5]);
        out.extend(entries);
        for (_, bytes) in self.objects {
            out.extend(bytes);
        }
        // A few bytes past the declared length, as real streams carry.
        out.extend_from_slice(&[0; 4]);
        out
    }
}

/// A two-slide presentation: a title and a body with notes, then a body
/// with two text boxes and a picture.
fn sample_stream(order: Order) -> Vec<u8> {
    let mut builder = Builder::new(order);
    let writer = builder.writer;
    let info = builder.add(0x80, vec![0; 24]);
    assert_eq!(info, 0);
    let first = builder.drawing(
        writer.text_object(Some(b"Opening"), Some(b"One\rTwo\x0bThree"), &[]),
        2,
    );
    let notes = builder.drawing(
        writer.text_object(None, Some(b"Speaker \x93notes\x94"), &[b"*"]),
        3,
    );
    let first = builder.slide(first, Some(notes));
    let second = builder.drawing(
        writer.text_object(None, Some(b"Body\r"), &[b"Box one", b"Box\0 two"]),
        5,
    );
    builder.add(0x40, vec![1, 0, 9, 0, 0, 3]);
    builder.add(0, vec![0xEE; 3]);
    let second = builder.slide(second, None);
    builder.finish(&[first, second], 2)
}

/// A `SummaryInformation` property set holding only the code page.
fn summary_information(code_page: u16) -> Vec<u8> {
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

fn compound_file(streams: &[(&[&str], &[u8])]) -> Vec<u8> {
    let mut writer = litchi_cfb::OleWriter::new();
    for (path, data) in streams {
        writer.create_stream(path, data).unwrap();
    }
    writer.create_storage(&["Object1"]).unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn presentation_file(stream: &[u8]) -> Vec<u8> {
    compound_file(&[
        (&["PP40"], stream),
        (&["Current User"], b"\x04USER"),
        (&["Current ID"], &[1, 0, 0, 0]),
    ])
}

#[test]
fn slides_are_read_in_list_order_in_both_byte_orders() {
    for order in [Order::Little, Order::Big] {
        let presentation = Presentation::from_bytes(&presentation_file(&sample_stream(order)))
            .unwrap_or_else(|error| panic!("{order:?}: {error}"));
        assert_eq!(presentation.version().major(), 4);
        assert_eq!(presentation.version().name(), "PowerPoint 4.0");
        assert_eq!(presentation.slide_size().width, 5760, "{order:?}");
        assert_eq!(presentation.slide_size().height, 4320, "{order:?}");
        assert_eq!(presentation.slide_count(), 2);
        assert_eq!(presentation.picture_count(), 1);
        assert_eq!(presentation.embedded_object_count(), 1);

        let first = &presentation.slides()[0];
        assert_eq!(first.number(), 1);
        assert_eq!(first.title(), Some("Opening"));
        assert_eq!(first.texts()[1].role(), TextRole::Body);
        assert_eq!(first.texts()[1].text(), "One\nTwo\u{b}Three");
        assert_eq!(first.texts()[1].placement(), None);
        let bounds = first.texts()[0].bounds().unwrap();
        assert_eq!(
            (bounds.left, bounds.top, bounds.right, bounds.bottom),
            (-2630, -1939, 2630, -1277),
            "{order:?}"
        );
        assert!(bounds.is_within(presentation.slide_size()));
        assert_eq!(first.shape_count(), 2);
        let notes: Vec<_> = first.notes().iter().map(|text| text.text()).collect();
        let expected_notes = match order {
            // Windows-1252 quotation marks; Mac OS Roman reads the same
            // bytes as other letters.
            Order::Little => "Speaker \u{201c}notes\u{201d}",
            Order::Big => "Speaker \u{ec}notes\u{ee}",
        };
        assert_eq!(notes, [expected_notes, "*"]);

        let second = &presentation.slides()[1];
        assert_eq!(second.title(), None);
        let texts: Vec<_> = second
            .texts()
            .iter()
            .map(|text| (text.role(), text.text()))
            .collect();
        assert_eq!(
            texts,
            [
                (TextRole::Body, "Body"),
                (TextRole::TextBox, "Box one"),
                (TextRole::TextBox, "Box two"),
            ]
        );
        assert_eq!(second.notes_text(), None);
        assert_eq!(second.shape_count(), 5);
        assert_eq!(
            presentation.text(),
            format!("Opening\nOne\nTwo\nThree\n\nBody\nBox one\nBox two\n\n{expected_notes}\n*")
        );
        assert!(presentation.tolerance_report().is_clean(), "{order:?}");
    }
}

#[test]
fn the_exact_source_is_the_only_output() {
    let bytes = presentation_file(&sample_stream(Order::Little));
    let presentation = Presentation::from_bytes(&bytes).unwrap();
    assert_eq!(presentation.to_bytes().unwrap(), bytes);
}

#[test]
fn the_powerpoint_40_constructors_select_the_release() {
    let bytes = presentation_file(&sample_stream(Order::Big));
    assert!(
        Presentation::from_bytes_if_powerpoint95(&bytes, OpenOptions::default())
            .unwrap()
            .is_none()
    );
    let presentation = Presentation::from_bytes_if_powerpoint40(&bytes, OpenOptions::default())
        .unwrap()
        .unwrap();
    assert!(Presentation::is_powerpoint40(
        presentation.shared_ole_file()
    ));
    assert!(!Presentation::is_powerpoint95(
        presentation.shared_ole_file()
    ));

    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ole/ppt/ppt_with_png.ppt");
    let native = std::fs::read(path).unwrap();
    assert!(
        Presentation::from_bytes_if_powerpoint40(&native, OpenOptions::default())
            .unwrap()
            .is_none()
    );
}

#[test]
fn the_native_package_still_names_the_version() {
    let error =
        crate::Package::from_bytes(&presentation_file(&sample_stream(Order::Little))).unwrap_err();
    assert!(
        matches!(
            error,
            Error::UnsupportedVersion {
                name: "PowerPoint 4.0"
            }
        ),
        "{error}"
    );
}

#[test]
fn a_stream_without_the_signature_is_not_read_here() {
    let mut stream = sample_stream(Order::Little);
    stream[0] ^= 0xFF;
    let error = Presentation::from_bytes(&presentation_file(&stream)).unwrap_err();
    assert!(matches!(error, Error::InvalidFormat(_)), "{error}");
}

/// Patch the stream with `edit` and expect the read to fail as corrupt.
fn assert_corrupt(edit: impl FnOnce(&mut Vec<u8>)) {
    let mut stream = sample_stream(Order::Little);
    edit(&mut stream);
    let error = Presentation::from_bytes(&presentation_file(&stream)).unwrap_err();
    assert!(
        matches!(&error, Error::Corrupted(message) if message.contains("PowerPoint 4.0")),
        "{error}"
    );
}

#[test]
fn structural_damage_is_corrupt() {
    // Truncated inside the header.
    assert_corrupt(|stream| stream.truncate(12));
    // A declared length past the end of the stream.
    assert_corrupt(|stream| stream[0x10..0x14].copy_from_slice(&u32::MAX.to_le_bytes()));
    // An object table that runs past the stream.
    assert_corrupt(|stream| stream[0x0C..0x0E].copy_from_slice(&0xFFFF_u16.to_le_bytes()));
    // An object whose bytes run past the stream.
    assert_corrupt(|stream| stream[0x21..0x24].copy_from_slice(&[0xFF, 0xFF, 0x7F]));
    // A document identifier outside the table.
    assert_corrupt(|stream| stream[0x16..0x18].copy_from_slice(&0x7FFF_u16.to_le_bytes()));
    // A document identifier that names a picture.
    assert_corrupt(|stream| {
        let pictures = u16::try_from(
            sample_objects()
                .iter()
                .position(|(flags, _)| *flags == 0x40)
                .unwrap(),
        )
        .unwrap();
        stream[0x16..0x18].copy_from_slice(&pictures.to_le_bytes());
    });
}

/// The flags and lengths of the sample's objects, from its table.
fn sample_objects() -> Vec<(u8, usize)> {
    let stream = sample_stream(Order::Little);
    let count = usize::from(u16::from_le_bytes([stream[0x0C], stream[0x0D]]));
    (0..count)
        .map(|index| {
            let at = 0x21 + index * 8;
            let packed = u32::from_le_bytes(stream[at..at + 4].try_into().unwrap());
            (packed.to_be_bytes()[0], (packed & 0xFF_FFFF) as usize)
        })
        .collect()
}

#[test]
fn a_slide_count_its_holder_disagrees_with_is_corrupt() {
    let mut builder = Builder::new(Order::Little);
    let writer = builder.writer;
    let drawing = builder.drawing(writer.text_object(Some(b"Only"), None, &[]), 1);
    let slide = builder.slide(drawing, None);
    let stream = builder.finish(&[slide], 2);
    let error = Presentation::from_bytes(&presentation_file(&stream)).unwrap_err();
    assert!(matches!(error, Error::Corrupted(_)), "{error}");
}

#[test]
fn an_undecodable_text_object_refuses_the_deck() {
    for damage in [
        // The run lengths no longer add up to the text length.
        |object: &mut Vec<u8>| {
            let last = object.len() - 28;
            object[last] ^= 0x01;
        },
        // The placeholder offset points past the object.
        |object: &mut Vec<u8>| object[10..14].copy_from_slice(&0xFFFF_u32.to_le_bytes()),
        // The object is shorter than its header.
        |object: &mut Vec<u8>| object.truncate(6),
    ] {
        let mut builder = Builder::new(Order::Little);
        let writer = builder.writer;
        let mut broken = writer.text_object(Some(b"Lost"), Some(b"Lost too"), &[]);
        damage(&mut broken);
        let first = builder.drawing(broken, 2);
        let second = builder.drawing(writer.text_object(Some(b"Kept"), None, &[]), 1);
        let first = builder.slide(first, None);
        let second = builder.slide(second, None);
        let stream = builder.finish(&[first, second], 2);
        let error = Presentation::from_bytes(&presentation_file(&stream)).unwrap_err();
        assert!(matches!(error, Error::Corrupted(_)), "{error}");
    }
}

#[test]
fn object_reads_are_bounded_by_the_event_limit() {
    let limits = SourceLimits::builder()
        .max_events(4)
        .unwrap()
        .build()
        .unwrap();
    let error = Presentation::from_bytes_with_options(
        &presentation_file(&sample_stream(Order::Little)),
        OpenOptions::new().source_limits(limits),
    )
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
}

#[test]
fn arbitrary_damage_never_panics() {
    let stream = sample_stream(Order::Big);
    for index in 0..stream.len() {
        for value in [0x00, 0x7F, 0xFF] {
            let mut damaged = stream.clone();
            damaged[index] = value;
            let _ = Presentation::from_bytes(&presentation_file(&damaged));
        }
    }
    for length in 0..stream.len() {
        let _ = Presentation::from_bytes(&presentation_file(&stream[..length]));
    }
}

#[test]
fn a_text_object_two_pages_name_is_corrupt() {
    let mut builder = Builder::new(Order::Little);
    let writer = builder.writer;
    let drawing = builder.drawing(writer.text_object(Some(b"Twice"), None, &[]), 1);
    let first = builder.slide(drawing, None);
    let second = builder.slide(drawing, None);
    let stream = builder.finish(&[first, second], 2);
    let error = Presentation::from_bytes(&presentation_file(&stream)).unwrap_err();
    assert!(
        matches!(&error, Error::Corrupted(message) if message.contains("more than one page")),
        "{error}"
    );
}

#[test]
fn macintosh_text_keeps_a_mac_code_page_and_ignores_a_windows_one() {
    let stream = sample_stream(Order::Big);
    // Mac OS Roman named, a Windows code page named, and a Mac code page the
    // decoder does not support: all read the notes as Mac OS Roman.
    for code_page in [10000_u16, 1252, 10001] {
        let bytes = compound_file(&[
            (&["PP40"], &stream),
            (
                &["\u{5}SummaryInformation"],
                &summary_information(code_page),
            ),
        ]);
        let presentation = Presentation::from_bytes(&bytes).unwrap();
        assert_eq!(
            presentation.slides()[0].notes()[0].text(),
            "Speaker \u{ec}notes\u{ee}",
            "{code_page}"
        );
        assert!(presentation.version().is_powerpoint40());
    }
    // A Windows file honours its Windows code page.
    let bytes = compound_file(&[
        (&["PP40"], &sample_stream(Order::Little)),
        (&["\u{5}SummaryInformation"], &summary_information(1252)),
    ]);
    let presentation = Presentation::from_bytes(&bytes).unwrap();
    assert_eq!(
        presentation.slides()[0].notes()[0].text(),
        "Speaker \u{201c}notes\u{201d}"
    );
}

#[test]
fn distinct_ids_cannot_alias_text_storage() {
    for order in [Order::Little, Order::Big] {
        let mut stream = sample_stream(order);
        let table = order.u32(&stream, 8).unwrap() as usize;
        stream.copy_within(table..table + 8, table + 8);
        let error = Presentation::from_bytes(&presentation_file(&stream)).unwrap_err();
        assert!(
            matches!(&error, Error::Corrupted(message) if message.contains("overlap")),
            "{error}"
        );
    }
}

#[test]
fn symbol_fonts_use_glyph_positions_in_both_byte_orders() {
    for order in [Order::Little, Order::Big] {
        let mut decoder = crate::powerpoint95::Decoder::new(
            if order == Order::Big {
                litchi_codepage::Mbcs::MACINTOSH
            } else {
                litchi_codepage::Ansi::WINDOWS_1252.mbcs()
            },
            crate::PowerPoint40Defect::MalformedText,
        );
        decoder.font(0, b"Symbol", None);
        decoder.font(1, b"Zapf Dingbats", None);
        let writer = Writer(order);
        let mut runs = Vec::new();
        for (length, face) in [(3, 0), (1, 1)] {
            runs.extend(writer.u32(length));
            runs.extend(writer.u16(face));
            runs.extend([0; 10]);
        }
        let layout = if order == Order::Little {
            super::Layout::Windows
        } else {
            super::Layout::Macintosh
        };
        let text = super::RichText::read(&mut decoder, b"df\xb3F", &runs, layout).unwrap();
        decoder.seal(None);
        let printed = text.runs.text(&text.text);
        assert_eq!(printed, "δφ≥✦");
        assert_eq!(&printed[text.runs.get(printed.len())[1].range()], "✦");
    }
}
