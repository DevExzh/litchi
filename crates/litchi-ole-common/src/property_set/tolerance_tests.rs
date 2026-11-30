//! Default-repair fixtures for the property-set tolerance contract.
//!
//! Each defect class has a hand-built minimal stream that carries the
//! deviation and must parse by default with the repair recorded; the same
//! stream without the deviation must parse with a clean report.

use super::*;
use crate::leniency::{Defect, PropertyDefect, StreamDefect, StringDefect, ToleranceReport};
use litchi_cfb::consts::*;
use litchi_cfb::writer::OleWriter;
use litchi_cfb::{OleFile, OleFileLimits};
use std::io::Cursor;

const PID_TITLE: u32 = 2;
const PID_SUBJECT: u32 = 3;

fn u16le(value: u16) -> [u8; 2] {
    value.to_le_bytes()
}

fn u32le(value: u32) -> [u8; 4] {
    value.to_le_bytes()
}

/// A typed value: variant type, reserved word, body.
fn typed(variant_type: u16, body: &[u8]) -> Vec<u8> {
    let mut value = Vec::new();
    value.extend_from_slice(&u16le(variant_type));
    value.extend_from_slice(&u16le(0));
    value.extend_from_slice(body);
    value
}

fn codepage_property(page: u16) -> (u32, Vec<u8>) {
    let mut body = u16le(page).to_vec();
    body.extend_from_slice(&[0, 0]);
    (1, typed(VT_I2, &body))
}

/// A VT_LPSTR body with an explicit byte count (terminator included or not
/// as the caller writes it), padded to a DWORD.
fn lpstr(raw: &[u8]) -> Vec<u8> {
    let mut body = u32le(u32::try_from(raw.len()).unwrap()).to_vec();
    body.extend_from_slice(raw);
    while body.len() % 4 != 0 {
        body.push(0);
    }
    typed(VT_LPSTR, &body)
}

/// A VT_LPWSTR body from UTF-16 units (terminator as the caller writes it).
fn lpwstr(units: &[u16]) -> Vec<u8> {
    let mut body = u32le(u32::try_from(units.len()).unwrap()).to_vec();
    for unit in units {
        body.extend_from_slice(&u16le(*unit));
    }
    while body.len() % 4 != 0 {
        body.push(0);
    }
    typed(VT_LPWSTR, &body)
}

/// One section body (size, count, descriptors, values) for `properties`.
fn section_body(properties: &[(u32, Vec<u8>)]) -> Vec<u8> {
    let table_end = 8 + properties.len() * 8;
    let mut values = Vec::new();
    let mut descriptors = Vec::new();
    for (identifier, value) in properties {
        descriptors.extend_from_slice(&u32le(*identifier));
        descriptors.extend_from_slice(&u32le(u32::try_from(table_end + values.len()).unwrap()));
        values.extend_from_slice(value);
    }
    let size = table_end + values.len();
    let mut section = u32le(u32::try_from(size).unwrap()).to_vec();
    section.extend_from_slice(&u32le(u32::try_from(properties.len()).unwrap()));
    section.extend_from_slice(&descriptors);
    section.extend_from_slice(&values);
    section
}

/// A complete one-section `SummaryInformation` stream.
fn summary_stream(properties: &[(u32, Vec<u8>)]) -> Vec<u8> {
    one_section_stream(SUMMARY_INFORMATION_FMTID, properties)
}

/// A complete one-section stream for `format_identifier`.
fn one_section_stream(format_identifier: Guid, properties: &[(u32, Vec<u8>)]) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&u16le(0xfffe));
    data.extend_from_slice(&u16le(0));
    data.extend_from_slice(&u32le(0));
    data.extend_from_slice(&[0; 16]);
    data.extend_from_slice(&u32le(1));
    data.extend_from_slice(format_identifier.as_bytes());
    data.extend_from_slice(&u32le(48));
    data.extend_from_slice(&section_body(properties));
    data
}

fn recorded(report: &ToleranceReport) -> Vec<(Defect, u32)> {
    report
        .iter()
        .map(|tolerated| (tolerated.defect, tolerated.context))
        .collect()
}

fn section_of(stream: &Stream) -> &Section {
    stream.section(SUMMARY_INFORMATION_FMTID).unwrap()
}

/// A compound file holding `stream` as `\x05SummaryInformation`.
fn compound_file(stream: &[u8]) -> Vec<u8> {
    let name = Binding::SummaryInformation.name();
    let mut writer = OleWriter::new();
    writer.create_stream(&[name.as_str()], stream).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

// --- Strict MBCS and UTF-16 decode ---

#[test]
fn malformed_mbcs_and_utf16_strings_decode_lossily_and_are_recorded() {
    let clean = summary_stream(&[
        codepage_property(932),
        (PID_TITLE, lpstr(b"Title\0")),
        (PID_SUBJECT, lpwstr(&[0x41, 0x42, 0])),
    ]);
    let parsed = Stream::parse(&clean).unwrap();
    assert!(parsed.tolerance_report().is_clean());

    // A Shift-JIS lead byte truncated by the terminator, and an unpaired
    // UTF-16 surrogate.
    let faulted = summary_stream(&[
        codepage_property(932),
        (PID_TITLE, lpstr(b"Ti\x82\0")),
        (PID_SUBJECT, lpwstr(&[0xd800, 0x41, 0])),
    ]);
    let parsed = Stream::parse(&faulted).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [
            (StringDefect::LossyDecode.into(), PID_TITLE),
            (StringDefect::LossyDecode.into(), PID_SUBJECT),
        ]
    );
    let section = section_of(&parsed);
    assert_eq!(
        section.property(PID_TITLE),
        Some(&Value::Lpstr("Ti\u{fffd}".into()))
    );
    assert_eq!(
        section.property(PID_SUBJECT),
        Some(&Value::Lpwstr("\u{fffd}A".into()))
    );

    // Reading through the compound file yields the same metadata, but the
    // editor refuses to write the substituted text back as the source.
    let bytes = compound_file(&faulted);
    let mut ole = OleFile::open(Cursor::new(bytes.clone()), OleFileLimits::default()).unwrap();
    let metadata = PropertySetReader::get_metadata(&mut ole).unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Ti\u{fffd}"));
    let mut editor = Edit::new(bytes, OleFileLimits::default()).unwrap();
    assert!(
        editor
            .property_set(Binding::SummaryInformation)
            .unwrap()
            .is_some()
    );
    assert!(
        editor
            .update(Binding::SummaryInformation, |_| Ok(()))
            .is_err()
    );
    let mut clean_editor = Edit::new(compound_file(&clean), OleFileLimits::default()).unwrap();
    clean_editor
        .update(Binding::SummaryInformation, |_| Ok(()))
        .unwrap();
}

// --- PID 1 code page outside the supported table ---

#[test]
fn unsupported_codepage_falls_back_to_windows_1252_and_is_recorded() {
    let clean = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"Caf\xe9\0"))]);
    let parsed = Stream::parse(&clean).unwrap();
    assert!(parsed.tolerance_report().is_clean());

    for page in [28591u16, 20127, 437] {
        let faulted = summary_stream(&[codepage_property(page), (PID_TITLE, lpstr(b"Caf\xe9\0"))]);
        let parsed = Stream::parse(&faulted).unwrap();
        assert_eq!(
            recorded(parsed.tolerance_report()),
            [(StringDefect::UnsupportedCodePage.into(), u32::from(page))],
            "code page {page}"
        );
        let section = section_of(&parsed);
        assert_eq!(section.page(), None);
        assert_eq!(section.property(1), None);
        assert_eq!(
            section.property(PID_TITLE),
            Some(&Value::Lpstr("Caf\u{e9}".into()))
        );

        let mut editor = Edit::new(compound_file(&faulted), OleFileLimits::default()).unwrap();
        assert!(
            editor
                .update(Binding::SummaryInformation, |_| Ok(()))
                .is_err()
        );
    }
}

// --- Strings not NUL-terminated within their declared size ---

#[test]
fn unterminated_strings_are_read_to_their_declared_size_and_recorded() {
    let faulted = summary_stream(&[
        codepage_property(1252),
        (PID_TITLE, lpstr(b"Hello")),
        (PID_SUBJECT, lpwstr(&[0x41, 0x42])),
    ]);
    let parsed = Stream::parse(&faulted).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [
            (StringDefect::MissingTerminator.into(), PID_TITLE),
            (StringDefect::MissingTerminator.into(), PID_SUBJECT),
        ]
    );
    let section = section_of(&parsed);
    assert_eq!(
        section.property(PID_TITLE),
        Some(&Value::Lpstr("Hello".into()))
    );
    assert_eq!(
        section.property(PID_SUBJECT),
        Some(&Value::Lpwstr("AB".into()))
    );

    // The repair keeps the content, so the editor may rewrite the stream;
    // the rewrite is canonical and therefore conformant.
    let mut editor = Edit::new(compound_file(&faulted), OleFileLimits::default()).unwrap();
    editor
        .update(Binding::SummaryInformation, |_| Ok(()))
        .unwrap();
    let rewritten = editor.finish().unwrap();
    let mut ole = OleFile::open(Cursor::new(rewritten), OleFileLimits::default()).unwrap();
    let reparsed = PropertySetReader::property_set(&mut ole, Binding::SummaryInformation).unwrap();
    assert!(reparsed.tolerance_report().is_clean());
    assert_eq!(reparsed, parsed);
}

#[test]
fn unterminated_dictionary_names_are_read_to_their_declared_length() {
    let custom = Guid::from_bytes([0x5a; 16]);
    let dictionary = |name: &[u8]| {
        let mut body = u32le(1).to_vec();
        body.extend_from_slice(&u32le(PID_TITLE));
        body.extend_from_slice(&u32le(u32::try_from(name.len()).unwrap()));
        body.extend_from_slice(name);
        while body.len() % 4 != 0 {
            body.push(0);
        }
        (0, body)
    };
    let stream = |name: &[u8]| {
        one_section_stream(
            custom,
            &[
                dictionary(name),
                codepage_property(1252),
                (PID_TITLE, typed(VT_I4, &u32le(7))),
            ],
        )
    };
    let clean = Stream::parse(&stream(b"Name\0")).unwrap();
    assert!(clean.tolerance_report().is_clean());

    let parsed = Stream::parse(&stream(b"Name")).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StringDefect::MissingTerminator.into(), 0)]
    );
    let section = parsed.section(custom).unwrap();
    assert_eq!(section.property_name(PID_TITLE), Some("Name"));
    assert_eq!(parsed, clean);
}

// --- One malformed property fails the stream; nested padding ---

#[test]
fn nested_reserved_words_and_trailing_padding_are_ignored_and_recorded() {
    // A VT_VECTOR | VT_VARIANT of one VT_I4 whose nested reserved word is
    // nonzero, then a VT_I4 property followed by nonzero trailing bytes.
    let vector = |reserved: u16| {
        let mut body = u32le(1).to_vec();
        body.extend_from_slice(&u16le(VT_I4));
        body.extend_from_slice(&u16le(reserved));
        body.extend_from_slice(&u32le(7));
        typed(VT_VECTOR | VT_VARIANT, &body)
    };
    let padded = |tail: [u8; 4]| {
        let mut value = typed(VT_I4, &u32le(9));
        value.extend_from_slice(&tail);
        value
    };
    let clean = summary_stream(&[
        codepage_property(1252),
        (0x20, vector(0)),
        (PID_SUBJECT, padded([0; 4])),
    ]);
    let clean = Stream::parse(&clean).unwrap();
    assert!(clean.tolerance_report().is_clean());

    let faulted = summary_stream(&[
        codepage_property(1252),
        (0x20, vector(0xbeef)),
        (PID_SUBJECT, padded([1, 2, 3, 4])),
    ]);
    let parsed = Stream::parse(&faulted).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [
            (PropertyDefect::NonZeroPadding.into(), 0x20),
            (PropertyDefect::NonZeroPadding.into(), PID_SUBJECT),
        ]
    );
    assert_eq!(parsed, clean);
    assert!(parsed.tolerance_report().preserves_content());
}

#[test]
fn one_malformed_property_is_dropped_and_the_rest_stay_readable() {
    // PID 3 claims a 4 GiB string; PID 2 and PID 4 are well formed. PID 3
    // also has a dictionary name, which is dropped with it.
    let custom = Guid::from_bytes([0x6b; 16]);
    let dictionary = {
        let mut body = u32le(2).to_vec();
        for (pid, name) in [(PID_TITLE, b"Two\0"), (PID_SUBJECT, b"Bad\0")] {
            body.extend_from_slice(&u32le(pid));
            body.extend_from_slice(&u32le(4));
            body.extend_from_slice(name);
        }
        (0, body)
    };
    let mut overrun = typed(VT_LPSTR, &u32le(u32::MAX));
    overrun.extend_from_slice(b"xx\0\0");
    let parsed = Stream::parse(&one_section_stream(
        custom,
        &[
            dictionary,
            codepage_property(1252),
            (PID_TITLE, lpstr(b"kept\0")),
            (PID_SUBJECT, overrun),
            (4, typed(VT_I4, &u32le(5))),
        ],
    ))
    .unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(PropertyDefect::MalformedValue.into(), PID_SUBJECT)]
    );
    let section = parsed.section(custom).unwrap();
    assert_eq!(
        section.property(PID_TITLE),
        Some(&Value::Lpstr("kept".into()))
    );
    assert_eq!(section.property(PID_SUBJECT), None);
    assert_eq!(section.property(4), Some(&Value::I4(5)));
    assert_eq!(section.property_name(PID_TITLE), Some("Two"));
    assert_eq!(section.property_name(PID_SUBJECT), None);
    assert!(!parsed.tolerance_report().preserves_content());

    // A dropped property is content loss: the editor will not write the
    // degraded section back over the source.
    let summary = summary_stream(&[
        codepage_property(1252),
        (PID_TITLE, lpstr(b"kept\0")),
        (PID_SUBJECT, {
            let mut value = typed(VT_LPSTR, &u32le(u32::MAX));
            value.extend_from_slice(b"xx\0\0");
            value
        }),
    ]);
    let mut ole = OleFile::open(
        Cursor::new(compound_file(&summary)),
        OleFileLimits::default(),
    )
    .unwrap();
    let metadata = PropertySetReader::get_metadata(&mut ole).unwrap();
    assert_eq!(metadata.title.as_deref(), Some("kept"));
    assert_eq!(metadata.subject, None);
    let mut editor = Edit::new(compound_file(&summary), OleFileLimits::default()).unwrap();
    assert!(
        editor
            .update(Binding::SummaryInformation, |_| Ok(()))
            .is_err()
    );
}

// --- Stream header exactness ---

#[test]
fn section_size_overrunning_its_implied_range_is_clamped_and_recorded() {
    let properties = [codepage_property(1252), (PID_TITLE, lpstr(b"Sized\0"))];
    let clean = summary_stream(&properties);
    let expected = Stream::parse(&clean).unwrap();
    assert!(expected.tolerance_report().is_clean());

    // A padding-aware writer rounded the section size past the stream end.
    let mut rounded = clean.clone();
    let size = u32::from_le_bytes(rounded[48..52].try_into().unwrap());
    rounded[48..52].copy_from_slice(&u32le(size + 64));
    let parsed = Stream::parse(&rounded).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StreamDefect::SectionSizeMismatch.into(), 0)]
    );
    assert_eq!(parsed, expected);
    assert!(parsed.tolerance_report().preserves_content());
}

#[test]
fn first_section_size_overrunning_the_second_is_clamped_to_it() {
    let first = section_body(&[codepage_property(1252), (PID_TITLE, lpstr(b"One\0"))]);
    let second_id = Guid::from_bytes([0x7c; 16]);
    let second = section_body(&[
        codepage_property(1252),
        (PID_TITLE, typed(VT_I4, &u32le(2))),
    ]);
    let build = |first_size: u32| {
        let mut data = Vec::new();
        data.extend_from_slice(&u16le(0xfffe));
        data.extend_from_slice(&u16le(0));
        data.extend_from_slice(&u32le(0));
        data.extend_from_slice(&[0; 16]);
        data.extend_from_slice(&u32le(2));
        data.extend_from_slice(SUMMARY_INFORMATION_FMTID.as_bytes());
        data.extend_from_slice(&u32le(68));
        data.extend_from_slice(second_id.as_bytes());
        data.extend_from_slice(&u32le(u32::try_from(68 + first.len()).unwrap()));
        let mut body = first.clone();
        body[0..4].copy_from_slice(&u32le(first_size));
        data.extend_from_slice(&body);
        data.extend_from_slice(&second);
        data
    };
    let exact = u32::try_from(first.len()).unwrap();
    let clean = Stream::parse(&build(exact)).unwrap();
    assert!(clean.tolerance_report().is_clean());

    let parsed = Stream::parse(&build(exact + 16)).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StreamDefect::SectionSizeMismatch.into(), 0)]
    );
    assert_eq!(parsed, clean);
    assert_eq!(
        parsed.section(second_id).unwrap().property(PID_TITLE),
        Some(&Value::I4(2))
    );
}

/// Version and section-count deviations stay errors: POI rejects a nonzero
/// format word outright, and a newer version or a third section may carry
/// semantics this grammar cannot represent, so repairing them would be a
/// judgment call (the audit's opt-in class), not a default repair.
#[test]
fn unsupported_versions_and_section_counts_stay_errors() {
    let clean = summary_stream(&[codepage_property(1252)]);
    let mut version = clean.clone();
    version[2..4].copy_from_slice(&u16le(2));
    assert!(Stream::parse(&version).is_err());
    let mut count = clean;
    count[24..28].copy_from_slice(&u32le(3));
    assert!(Stream::parse(&count).is_err());
}

// --- Real-world metadata streams: read, and set one property ---

/// A compound file holding each `(name, bytes)` stream at the root.
fn compound_file_with(streams: &[(Binding, &[u8])]) -> Vec<u8> {
    let mut writer = OleWriter::new();
    for (binding, bytes) in streams {
        let name = binding.name();
        writer.create_stream(&[name.as_str()], bytes).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn read_stream(file: &[u8], binding: Binding) -> Vec<u8> {
    let mut ole = OleFile::open(Cursor::new(file), OleFileLimits::default()).unwrap();
    let name = binding.name();
    ole.open_stream(&[name.as_str()]).unwrap()
}

/// Sets the title the way the format crates' metadata transactions do.
fn set_title(file: Vec<u8>, title: &str) -> Result<Vec<u8>, crate::Error> {
    let mut editor = Edit::new(file, OleFileLimits::default())?;
    let initial = SummaryProperties::from_editor(&editor)?;
    let mut properties = initial.clone();
    properties.set("Title", title)?;
    properties.stage_changes(&initial, &mut editor)?;
    editor.finish()
}

fn reread_summary(file: &[u8]) -> Section {
    let stream = Stream::parse(&read_stream(file, Binding::SummaryInformation)).unwrap();
    assert!(stream.tolerance_report().is_clean());
    section_of(&stream).clone()
}

/// A `VT_CF` value: size, clipboard tag, then the tagged data.
fn clipboard(tag: u32, data: &[u8]) -> Vec<u8> {
    let mut body = u32le(u32::try_from(data.len() + 4).unwrap()).to_vec();
    body.extend_from_slice(&u32le(tag));
    body.extend_from_slice(data);
    while body.len() % 4 != 0 {
        body.push(0);
    }
    typed(VT_CF, &body)
}

/// Producers write values outside the typed PIDSI/PIDDSI profile: a
/// Macintosh `PICT` thumbnail, `VT_LPWSTR` under a byte code page, a
/// nonnumeric revision number, a negative count, and `TRUE` in a PIDDSI flag
/// that must be `FALSE`. Setting the title keeps every one of them, and the
/// untouched stream keeps its bytes.
#[test]
fn setting_the_title_preserves_values_outside_the_typed_profile() {
    const PID_REVISION: u32 = 9;
    const PID_PAGE_COUNT: u32 = 14;
    const PID_THUMBNAIL: u32 = 17;
    let mut pict = b"PICT".to_vec();
    pict.extend_from_slice(&[0x11, 0x22, 0x33, 0x44, 0x55]);
    let summary = summary_stream(&[
        codepage_property(1252),
        (PID_TITLE, lpstr(b"Old\0")),
        (PID_SUBJECT, lpwstr(&[0x53, 0x75, 0x62, 0])),
        (PID_REVISION, lpstr(b"1.0\0")),
        (PID_PAGE_COUNT, typed(VT_I4, &u32le(u32::MAX))),
        (PID_THUMBNAIL, clipboard(0xFFFF_FFFE, &pict)),
    ]);
    let true_flag = typed(VT_BOOL, &[0xff, 0xff, 0, 0]);
    let document_summary = one_section_stream(
        DOCUMENT_SUMMARY_INFORMATION_FMTID,
        &[codepage_property(1252), (0x0B, true_flag)],
    );
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &summary),
        (Binding::DocumentSummaryInformation, &document_summary),
    ]);

    let source = section_of(&Stream::parse(&summary).unwrap()).clone();
    let snapshot = summary_information::Snapshot::from_section(&source).unwrap();
    assert_eq!(snapshot.thumbnail(), None);
    assert_eq!(snapshot.revision_number(), Some("1.0"));

    let edited = set_title(file, "New").unwrap();
    let after = reread_summary(&edited);
    assert_eq!(after.property(PID_TITLE), Some(&Value::Lpstr("New".into())));
    for identifier in [PID_SUBJECT, PID_REVISION, PID_PAGE_COUNT, PID_THUMBNAIL] {
        assert_eq!(after.property(identifier), source.property(identifier));
    }
    assert_eq!(
        read_stream(&edited, Binding::DocumentSummaryInformation),
        document_summary
    );
}

/// A section without PID 1 is read as Windows-1252; a changed section gets
/// that code page written, which leaves its strings' bytes unchanged.
#[test]
fn setting_the_title_adds_the_missing_codepage() {
    let summary = summary_stream(&[(4, lpstr(b"Author\xe9\0"))]);
    let file = compound_file_with(&[(Binding::SummaryInformation, &summary)]);
    let edited = set_title(file, "Title").unwrap();
    let after = reread_summary(&edited);
    assert_eq!(after.page(), Some(CodePage::WINDOWS_1252));
    assert_eq!(
        after.property(4),
        Some(&Value::Lpstr("Author\u{e9}".into()))
    );
    assert_eq!(
        after.property(PID_TITLE),
        Some(&Value::Lpstr("Title".into()))
    );
}

#[test]
fn all_zero_and_section_less_streams_read_as_empty_and_are_recorded() {
    let zeros = vec![0u8; 4096];
    let parsed = Stream::parse(&zeros).unwrap();
    assert!(parsed.sections.is_empty());
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StreamDefect::EmptyStream.into(), 4096)]
    );
    assert!(parsed.tolerance_report().preserves_content());

    // A bare 28-byte header that declares no section.
    let mut header = summary_stream(&[codepage_property(1252)]);
    header.truncate(28);
    header[24..28].copy_from_slice(&u32le(0));
    let parsed = Stream::parse(&header).unwrap();
    assert!(parsed.sections.is_empty());
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StreamDefect::EmptyStream.into(), 28)]
    );

    // A nonzero stream that is not a property set stays an error.
    assert!(Stream::parse(&[b'*'; 64]).is_err());

    // Both read as absent metadata; setting the title writes a complete,
    // conformant `SummaryInformation` stream in the empty one's place.
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &header),
        (Binding::DocumentSummaryInformation, &zeros),
    ]);
    let mut ole = OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
    let metadata = ole.get_metadata().unwrap();
    assert_eq!(metadata.title, None);
    let edited = set_title(file, "Title").unwrap();
    let after = reread_summary(&edited);
    assert_eq!(after.page(), Some(CodePage::WINDOWS_1252));
    assert_eq!(
        after.property(PID_TITLE),
        Some(&Value::Lpstr("Title".into()))
    );
    assert_eq!(
        read_stream(&edited, Binding::DocumentSummaryInformation),
        zeros
    );
}

/// A size field that stops short of the section's own values: the offsets
/// still locate them inside the stream.
#[test]
fn section_size_short_of_its_values_is_extended_and_recorded() {
    let properties = [codepage_property(1252), (PID_TITLE, lpstr(b"Sized\0"))];
    let clean = summary_stream(&properties);
    let expected = Stream::parse(&clean).unwrap();

    // The size covers the header and descriptor table only.
    let mut short = clean.clone();
    short[48..52].copy_from_slice(&u32le(8 + 2 * 8));
    let parsed = Stream::parse(&short).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StreamDefect::SectionSizeShort.into(), 0)]
    );
    assert_eq!(parsed, expected);
    assert!(parsed.tolerance_report().preserves_content());
    // A rewrite writes the true size.
    assert_eq!(parsed.to_bytes().unwrap(), clean);

    // An offset beyond the stream stays an error.
    let mut outside = clean;
    outside[48 + 12..48 + 16].copy_from_slice(&u32le(4096));
    assert!(Stream::parse(&outside).is_err());
}

/// Some spreadsheet producers store a typed string under PID 0 in
/// `SummaryInformation`. The bytes are kept opaque and written back as they
/// were.
#[test]
fn a_pid_0_that_is_not_a_dictionary_is_kept_opaque() {
    let stray = lpstr(b"\0");
    let summary = summary_stream(&[
        codepage_property(1252),
        (PID_TITLE, lpstr(b"Old\0")),
        (0, stray.clone()),
    ]);
    let parsed = Stream::parse(&summary).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(PropertyDefect::OpaqueDictionary.into(), 0)]
    );
    assert!(parsed.tolerance_report().preserves_content());
    let section = section_of(&parsed);
    assert_eq!(section.named_properties().count(), 0);
    assert_eq!(parsed.to_bytes().unwrap(), summary);

    let mut named = section.clone();
    assert!(
        named
            .add_named(5, "Name".into(), Value::Lpstr("x".into()))
            .is_err()
    );

    let file = compound_file_with(&[(Binding::SummaryInformation, &summary)]);
    let edited = set_title(file, "New").unwrap();
    let raw = read_stream(&edited, Binding::SummaryInformation);
    let reparsed = Stream::parse(&raw).unwrap();
    assert_eq!(
        recorded(reparsed.tolerance_report()),
        [(PropertyDefect::OpaqueDictionary.into(), 0)]
    );
    assert_eq!(
        section_of(&reparsed).opaque_dictionary.as_deref(),
        Some(stray.as_slice())
    );
    assert_eq!(
        section_of(&reparsed).property(PID_TITLE),
        Some(&Value::Lpstr("New".into()))
    );
}

/// Garbage after the `VT_I2` code page, inside its offset range, is padding.
#[test]
fn codepage_padding_is_ignored_and_recorded() {
    let mut page = typed(VT_I2, &u16le(1252));
    page.extend_from_slice(&[0xAB, 0xCD]);
    let summary = summary_stream(&[(1, page), (PID_TITLE, lpstr(b"T\0"))]);
    let parsed = Stream::parse(&summary).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(PropertyDefect::NonZeroPadding.into(), 1)]
    );
    assert_eq!(section_of(&parsed).page(), Some(CodePage::WINDOWS_1252));
}

/// One unreadable metadata stream costs only its own fields: the metadata
/// projection still reads the other stream, and the title can be set while
/// the unreadable stream is left exactly as it was. Changing the
/// unreadable stream itself is still refused.
#[test]
fn an_unreadable_stream_does_not_block_the_other_one() {
    let summary = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"Old\0"))]);
    let junk = vec![b'*'; 4096];
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &summary),
        (Binding::DocumentSummaryInformation, &junk),
    ]);
    let mut ole = OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
    assert!(
        ole.property_set(Binding::DocumentSummaryInformation)
            .is_err()
    );
    assert_eq!(ole.get_metadata().unwrap().title.as_deref(), Some("Old"));

    let edited = set_title(file.clone(), "New").unwrap();
    assert_eq!(
        reread_summary(&edited).property(PID_TITLE),
        Some(&Value::Lpstr("New".into()))
    );
    assert_eq!(
        read_stream(&edited, Binding::DocumentSummaryInformation),
        junk
    );

    let mut editor = Edit::new(file, OleFileLimits::default()).unwrap();
    let initial = SummaryProperties::from_editor(&editor).unwrap();
    let mut properties = initial.clone();
    properties.set("Company", "Company").unwrap();
    assert!(properties.stage_changes(&initial, &mut editor).is_err());
}

/// A preserved `VT_LPWSTR` under a byte code page is kept, but an edit that
/// changes the code page must not leave it there.
#[test]
fn a_code_page_change_rechecks_preserved_lpwstr_strings() {
    let summary = summary_stream(&[codepage_property(1252), (PID_SUBJECT, lpwstr(&[0x53, 0]))]);
    let source = section_of(&Stream::parse(&summary).unwrap()).clone();
    let snapshot = summary_information::Snapshot::from_section(&source).unwrap();

    let mut edit = snapshot.edit().unwrap();
    edit.set_title("kept").unwrap();
    assert!(edit.commit().is_ok());

    let mut edit = snapshot.edit().unwrap();
    edit.set_codepage(CodePage::new(1251).unwrap()).unwrap();
    assert!(edit.commit().is_err());

    let mut edit = snapshot.edit().unwrap();
    edit.set_codepage(CodePage::Utf16Le).unwrap();
    assert!(edit.commit().is_ok());
}
