//! Default-repair fixtures for the property-set tolerance contract.
//!
//! Each defect class has a hand-built minimal stream that carries the
//! deviation and must parse by default with the repair recorded; the same
//! stream without the deviation must parse with a clean report.

use super::*;
use crate::leniency::{Defect, PropertyDefect, StreamDefect, StringDefect, ToleranceReport};
use litchi_cfb::consts::*;
use litchi_cfb::writer::OleWriter;
use litchi_cfb::{OleError, OleFile, OleFileLimits};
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
        section_of(&reparsed)
            .opaque_dictionary
            .as_ref()
            .map(|opaque| opaque.bytes.as_slice()),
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

// --- What an unreadable or over-limit stream may and may not cost ---

/// A complete stream holding the given `(format identifier, section body)`
/// sections in order.
fn sections_stream(sections: &[(Guid, Vec<u8>)]) -> Vec<u8> {
    let mut data = Vec::new();
    data.extend_from_slice(&u16le(0xfffe));
    data.extend_from_slice(&u16le(0));
    data.extend_from_slice(&u32le(0));
    data.extend_from_slice(&[0; 16]);
    data.extend_from_slice(&u32le(u32::try_from(sections.len()).unwrap()));
    let mut offset = 28 + 20 * sections.len();
    for (format_identifier, body) in sections {
        data.extend_from_slice(format_identifier.as_bytes());
        data.extend_from_slice(&u32le(u32::try_from(offset).unwrap()));
        offset += body.len();
    }
    for (_, body) in sections {
        data.extend_from_slice(body);
    }
    data
}

/// One more than the parser's property and dictionary safety ceiling.
const OVER_LIMIT: u32 = 16_385;

/// A one-section stream with [`OVER_LIMIT`] real `VT_I4` properties, each
/// with its own descriptor (about 260 KB).
fn over_limit_property_stream() -> Vec<u8> {
    let properties: Vec<(u32, Vec<u8>)> = (2..2 + OVER_LIMIT)
        .map(|identifier| (identifier, typed(VT_I4, &u32le(identifier))))
        .collect();
    one_section_stream(DOCUMENT_SUMMARY_INFORMATION_FMTID, &properties)
}

/// A user-defined section whose dictionary holds [`OVER_LIMIT`] real
/// entries.
fn over_limit_dictionary_stream() -> Vec<u8> {
    let mut dictionary = u32le(OVER_LIMIT).to_vec();
    for identifier in 2..2 + OVER_LIMIT {
        let name = format!("p{identifier:05}\0");
        dictionary.extend_from_slice(&u32le(identifier));
        dictionary.extend_from_slice(&u32le(u32::try_from(name.len()).unwrap()));
        dictionary.extend_from_slice(name.as_bytes());
    }
    while dictionary.len() % 4 != 0 {
        dictionary.push(0);
    }
    one_section_stream(
        USER_DEFINED_PROPERTIES_FMTID,
        &[(0, dictionary), codepage_property(1252)],
    )
}

fn is_limit(error: &crate::Error) -> bool {
    matches!(error, crate::Error::Cfb(OleError::LimitExceeded { .. }))
}

fn junk() -> Vec<u8> {
    vec![b'*'; 512]
}

/// The section and dictionary safety limits are typed resource limits:
/// metadata reads and the metadata editor fail on them instead of reading
/// the stream as absent.
#[test]
fn over_limit_counts_stay_errors_for_metadata_reads_and_edits() {
    let summary = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"T\0"))]);
    for document_summary in [over_limit_property_stream(), over_limit_dictionary_stream()] {
        assert!(matches!(
            Stream::parse(&document_summary),
            Err(OleError::LimitExceeded { .. })
        ));
        let file = compound_file_with(&[
            (Binding::SummaryInformation, &summary),
            (Binding::DocumentSummaryInformation, &document_summary),
        ]);
        let mut ole =
            OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
        assert!(is_limit(&ole.get_metadata().unwrap_err()));
        let editor = Edit::new(file.clone(), OleFileLimits::default()).unwrap();
        assert!(is_limit(
            &SummaryProperties::from_editor(&editor).unwrap_err()
        ));
        assert!(is_limit(&set_title(file, "New").unwrap_err()));
    }
}

/// Only grammar errors read as an unreadable stream; an allocation failure
/// propagates unchanged.
#[test]
fn allocation_failures_are_not_read_past() {
    let source = Vec::<u8>::new().try_reserve(usize::MAX).unwrap_err();
    let mut report = ToleranceReport::default();
    let read = codec::readable_stream(
        Some(Err(OleError::Allocation {
            resource: "test",
            source,
        })),
        StreamDefect::UnreadableSummaryInformation,
        &mut report,
    );
    assert!(matches!(read, Err(OleError::Allocation { .. })));
    assert!(report.is_clean());

    let read = codec::readable_stream(
        Some(Stream::parse(&junk())),
        StreamDefect::UnreadableSummaryInformation,
        &mut report,
    );
    assert!(matches!(read, Ok(None)));
    assert_eq!(
        recorded(&report),
        [(StreamDefect::UnreadableSummaryInformation.into(), 0)]
    );
}

/// A junk `SummaryInformation` reads as absent and is recorded, but the
/// title edit that would replace it is refused, and the stream stays as it
/// was.
#[test]
fn a_junk_summary_information_refuses_the_title() {
    let document_summary = one_section_stream(
        DOCUMENT_SUMMARY_INFORMATION_FMTID,
        &[codepage_property(1252), (15, lpstr(b"Company\0"))],
    );
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &junk()),
        (Binding::DocumentSummaryInformation, &document_summary),
    ]);
    let mut ole = OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
    let (metadata, report) = ole.metadata_with_report().unwrap();
    assert_eq!(metadata.company.as_deref(), Some("Company"));
    assert_eq!(
        recorded(&report),
        [(StreamDefect::UnreadableSummaryInformation.into(), 0)]
    );

    let mut editor = Edit::new(file.clone(), OleFileLimits::default()).unwrap();
    let initial = SummaryProperties::from_editor(&editor).unwrap();
    assert_eq!(
        recorded(initial.tolerance_report()),
        [(StreamDefect::UnreadableSummaryInformation.into(), 0)]
    );
    let mut properties = initial.clone();
    properties.set("Title", "New").unwrap();
    let refused = properties.stage_changes(&initial, &mut editor).unwrap_err();
    assert!(refused.to_string().contains("not a readable"), "{refused}");
    // A change to the readable stream is still allowed.
    let mut company = initial.clone();
    company.set("Company", "Other").unwrap();
    company.stage_changes(&initial, &mut editor).unwrap();
    let edited = editor.finish().unwrap();
    assert_eq!(read_stream(&edited, Binding::SummaryInformation), junk());
}

/// A junk `DocumentSummaryInformation` refuses every edit that would
/// replace it: a PIDDSI property or a custom one.
#[test]
fn a_junk_document_summary_information_refuses_its_properties() {
    let summary = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"Old\0"))]);
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &summary),
        (Binding::DocumentSummaryInformation, &junk()),
    ]);
    for (name, value) in [("Company", "Company"), ("Department", "Research")] {
        let mut editor = Edit::new(file.clone(), OleFileLimits::default()).unwrap();
        let initial = SummaryProperties::from_editor(&editor).unwrap();
        let mut properties = initial.clone();
        properties.set(name, value).unwrap();
        let refused = properties.stage_changes(&initial, &mut editor).unwrap_err();
        assert!(
            refused.to_string().contains("not a readable"),
            "{name}: {refused}"
        );
        assert_eq!(editor.finish().unwrap(), file, "{name}");
    }
}

/// Properties read from a stream that needed a content-changing repair are
/// not written into a new file as if they were the source; a section read
/// without a code page is written with Windows-1252.
#[test]
fn written_properties_follow_the_source_read() {
    let lossy = summary_stream(&[codepage_property(1252), (PID_SUBJECT, lpwstr(&[0xd800, 0]))]);
    let editor = Edit::new(compound_file(&lossy), OleFileLimits::default()).unwrap();
    let properties = SummaryProperties::from_editor(&editor).unwrap();
    assert!(properties.to_streams().is_err());

    let no_page = summary_stream(&[(PID_TITLE, lpstr(b"Title\0"))]);
    let editor = Edit::new(compound_file(&no_page), OleFileLimits::default()).unwrap();
    let properties = SummaryProperties::from_editor(&editor).unwrap();
    let streams = properties.to_streams().unwrap().unwrap();
    let written = Stream::parse(streams.summary_information()).unwrap();
    assert_eq!(section_of(&written).page(), Some(CodePage::WINDOWS_1252));
    assert_eq!(
        section_of(&written).property(PID_TITLE),
        Some(&Value::Lpstr("Title".into()))
    );
}

/// A section-less header keeps its version, system identifier and class
/// identifier when the editor adds the section to it.
#[test]
fn a_section_less_header_keeps_its_fields_when_rewritten() {
    let mut header = summary_stream(&[codepage_property(1252)]);
    header.truncate(28);
    header[2..4].copy_from_slice(&u16le(1));
    header[4..8].copy_from_slice(&u32le(0x0002_0005));
    header[8..24].copy_from_slice(&[0x5a; 16]);
    header[24..28].copy_from_slice(&u32le(0));
    let edited = set_title(compound_file(&header), "Title").unwrap();
    let written = read_stream(&edited, Binding::SummaryInformation);
    assert_eq!(written[..24], header[..24]);
    let parsed = Stream::parse(&written).unwrap();
    assert_eq!(
        section_of(&parsed).property(PID_TITLE),
        Some(&Value::Lpstr("Title".into()))
    );
}

#[test]
fn section_size_short_of_its_header_or_table_is_extended() {
    let clean = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"Sized\0"))]);
    let expected = Stream::parse(&clean).unwrap();
    // Under the 8-byte header, and ending inside the descriptor table.
    for size in [0u32, 4, 12] {
        let mut short = clean.clone();
        short[48..52].copy_from_slice(&u32le(size));
        let parsed = Stream::parse(&short).unwrap();
        assert_eq!(
            recorded(parsed.tolerance_report()),
            [(StreamDefect::SectionSizeShort.into(), 0)],
            "{size}"
        );
        assert_eq!(parsed, expected, "{size}");
    }
}

/// The extension of a short first section stops at the second section's
/// offset, which stays readable.
#[test]
fn a_short_first_section_extends_only_to_the_second() {
    let first = section_body(&[codepage_property(1252), (PID_TITLE, lpstr(b"One\0"))]);
    let second_id = Guid::from_bytes([0x7c; 16]);
    let second = section_body(&[
        codepage_property(1252),
        (PID_TITLE, typed(VT_I4, &u32le(2))),
    ]);
    let clean = sections_stream(&[
        (SUMMARY_INFORMATION_FMTID, first.clone()),
        (second_id, second.clone()),
    ]);
    let mut short_first = first;
    short_first[0..4].copy_from_slice(&u32le(8 + 2 * 8));
    let short = sections_stream(&[
        (SUMMARY_INFORMATION_FMTID, short_first),
        (second_id, second),
    ]);
    let parsed = Stream::parse(&short).unwrap();
    assert_eq!(
        recorded(parsed.tolerance_report()),
        [(StreamDefect::SectionSizeShort.into(), 0)]
    );
    assert_eq!(parsed, Stream::parse(&clean).unwrap());
    assert_eq!(
        parsed.section(second_id).unwrap().property(PID_TITLE),
        Some(&Value::I4(2))
    );
}

/// Names cannot be added next to an opaque PID 0, and the code page its
/// bytes are tied to cannot change.
#[test]
fn an_opaque_pid_0_refuses_names_and_code_page_changes() {
    let user_defined = one_section_stream(
        USER_DEFINED_PROPERTIES_FMTID,
        &[
            codepage_property(1252),
            (0, lpstr(b"\0")),
            (2, lpstr(b"value\0")),
        ],
    );
    let parsed = Stream::parse(&user_defined).unwrap();
    let section = parsed.section(USER_DEFINED_PROPERTIES_FMTID).unwrap();
    assert!(section.opaque_dictionary.is_some());
    let mut renamed = section.clone();
    assert!(renamed.rename(2, "Name".into()).is_err());

    let document_summary = sections_stream(&[
        (
            DOCUMENT_SUMMARY_INFORMATION_FMTID,
            section_body(&[codepage_property(1252)]),
        ),
        (USER_DEFINED_PROPERTIES_FMTID, user_defined[48..].to_vec()),
    ]);
    let editor = Edit::new(
        compound_file_with(&[(Binding::DocumentSummaryInformation, &document_summary)]),
        OleFileLimits::default(),
    )
    .unwrap();
    let mut properties = SummaryProperties::from_editor(&editor).unwrap();
    let refused = properties
        .set_user_defined("Department", Value::Lpstr("Research".into()))
        .unwrap_err();
    assert!(refused.to_string().contains("PID 0"), "{refused}");
    assert!(
        renamed
            .rename(2, "Name".into())
            .unwrap_err()
            .to_string()
            .contains("PID 0")
    );

    let mut repaged = section.clone();
    repaged.set_page(CodePage::Utf16Le);
    let mut stream = Stream::new(repaged);
    stream.sections[0].format_identifier = USER_DEFINED_PROPERTIES_FMTID;
    assert!(stream.to_bytes().is_err());

    let summary = summary_stream(&[codepage_property(1252), (0, lpstr(b"\0"))]);
    let source = section_of(&Stream::parse(&summary).unwrap()).clone();
    let snapshot = summary_information::Snapshot::from_section(&source).unwrap();
    let mut edit = snapshot.edit().unwrap();
    assert!(edit.set_codepage(CodePage::Utf16Le).is_err());
    // A title the code page cannot represent would need UTF-16.
    let file = compound_file(&summary);
    let refused = set_title(file.clone(), "\u{754c}").unwrap_err();
    assert!(refused.to_string().contains("PID 0"), "{refused}");
    assert!(set_title(file, "Latin").is_ok());
}

/// Metadata reads each section by its format identifier, whatever its
/// position: a `DocumentSummaryInformation` stream whose only section is
/// the user-defined one has no document-summary fields, and its named
/// property is a custom property.
#[test]
fn metadata_sections_are_chosen_by_format_identifier() {
    let mut dictionary = u32le(1).to_vec();
    dictionary.extend_from_slice(&u32le(2));
    dictionary.extend_from_slice(&u32le(5));
    dictionary.extend_from_slice(b"Dept\0");
    while dictionary.len() % 4 != 0 {
        dictionary.push(0);
    }
    let user_defined = section_body(&[
        (0, dictionary),
        codepage_property(1252),
        (2, lpstr(b"Research\0")),
    ]);
    let document_summary = section_body(&[codepage_property(1252), (2, lpstr(b"Category\0"))]);
    for (stream, category) in [
        (
            sections_stream(&[(USER_DEFINED_PROPERTIES_FMTID, user_defined.clone())]),
            None,
        ),
        (
            sections_stream(&[
                (USER_DEFINED_PROPERTIES_FMTID, user_defined.clone()),
                (DOCUMENT_SUMMARY_INFORMATION_FMTID, document_summary.clone()),
            ]),
            Some("Category"),
        ),
    ] {
        let file = compound_file_with(&[(Binding::DocumentSummaryInformation, &stream)]);
        let mut ole =
            OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
        let metadata = ole.get_metadata().unwrap();
        assert_eq!(metadata.category.as_deref(), category);
        assert_eq!(
            metadata.custom_properties.get("Dept"),
            Some(&Value::Lpstr("Research".into()))
        );
    }
}

// --- Counts the bytes cannot hold, and what litchi writes back ---

/// A count that the section's bytes cannot hold is a grammar error, read
/// past as an unreadable stream, not a resource limit: there is no limit a
/// caller could raise for it.
#[test]
fn impossible_counts_are_grammar_errors_not_limits() {
    // A 60-byte section that declares 0x41414141 properties.
    let mut junk_count = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"T\0"))]);
    junk_count[52..56].copy_from_slice(&u32le(0x4141_4141));
    assert!(matches!(
        Stream::parse(&junk_count),
        Err(OleError::InvalidFormat(_))
    ));
    // A PID 0 whose count the dictionary range cannot hold is kept opaque.
    let pid0 = summary_stream(&[codepage_property(1252), (0, u32le(0x4141).to_vec())]);
    let parsed = Stream::parse(&pid0).unwrap();
    assert!(
        parsed
            .tolerance_report()
            .contains(PropertyDefect::OpaqueDictionary)
    );

    let document_summary = one_section_stream(
        DOCUMENT_SUMMARY_INFORMATION_FMTID,
        &[codepage_property(1252), (15, lpstr(b"Company\0"))],
    );
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &junk_count),
        (Binding::DocumentSummaryInformation, &document_summary),
    ]);
    let mut ole = OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
    let (metadata, report) = ole.metadata_with_report().unwrap();
    assert_eq!(metadata.company.as_deref(), Some("Company"));
    assert_eq!(
        recorded(&report),
        [(StreamDefect::UnreadableSummaryInformation.into(), 0)]
    );
    let mut editor = Edit::new(file.clone(), OleFileLimits::default()).unwrap();
    let initial = SummaryProperties::from_editor(&editor).unwrap();
    let mut properties = initial.clone();
    properties.set("Title", "New").unwrap();
    let refused = properties.stage_changes(&initial, &mut editor).unwrap_err();
    assert!(refused.to_string().contains("not a readable"), "{refused}");
    assert_eq!(editor.finish().unwrap(), file);
}

/// A 2-byte opaque PID 0 is padded to 4 bytes when written. Written as
/// `88 59 00 00` it reads back as an impossible dictionary count, so it stays
/// opaque and the edited file reads back through every path.
#[test]
fn a_padded_opaque_pid_0_reads_back() {
    let summary = summary_stream(&[
        codepage_property(1252),
        (0, vec![0x88, 0x59]),
        (PID_TITLE, lpstr(b"Old\0")),
    ]);
    let parsed = Stream::parse(&summary).unwrap();
    assert!(
        parsed
            .tolerance_report()
            .contains(PropertyDefect::OpaqueDictionary)
    );
    let document_summary = one_section_stream(
        DOCUMENT_SUMMARY_INFORMATION_FMTID,
        &[codepage_property(1252), (15, lpstr(b"Company\0"))],
    );
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &summary),
        (Binding::DocumentSummaryInformation, &document_summary),
    ]);
    let edited = set_title(file, "New").unwrap();

    let raw = read_stream(&edited, Binding::SummaryInformation);
    let reread = Stream::parse(&raw).unwrap();
    assert_eq!(
        section_of(&reread)
            .opaque_dictionary
            .as_ref()
            .map(|opaque| opaque.bytes.clone()),
        Some(vec![0x88, 0x59, 0, 0])
    );
    let mut ole = OleFile::open(Cursor::new(edited.as_slice()), OleFileLimits::default()).unwrap();
    let (metadata, report) = ole.metadata_with_report().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("New"));
    assert!(report.preserves_content());
    let editor = Edit::new(edited.clone(), OleFileLimits::default()).unwrap();
    let properties = SummaryProperties::from_editor(&editor).unwrap();
    assert!(properties.tolerance_report().preserves_content());
    // A second edit of the output works as well.
    assert!(set_title(edited, "Again").is_ok());
}

/// Padding can also turn opaque bytes into a real dictionary: `00 00`
/// written as `00 00 00 00` reads back as an empty dictionary. Such a
/// stream would not read back as written, so the edit is refused instead.
#[test]
fn a_stream_that_would_not_read_back_is_not_written() {
    let summary = summary_stream(&[
        codepage_property(1252),
        (0, vec![0, 0]),
        (PID_TITLE, lpstr(b"Old\0")),
    ]);
    let parsed = Stream::parse(&summary).unwrap();
    assert!(
        parsed
            .tolerance_report()
            .contains(PropertyDefect::OpaqueDictionary)
    );
    let file = compound_file(&summary);
    let refused = set_title(file.clone(), "New").unwrap_err();
    assert!(refused.to_string().contains("read back"), "{refused}");

    let mut editor = Edit::new(file.clone(), OleFileLimits::default()).unwrap();
    let mut section = section_of(&parsed).clone();
    section
        .update(PID_TITLE, Value::Lpstr("New".into()))
        .unwrap();
    assert!(
        editor
            .replace(Binding::SummaryInformation, section)
            .is_err()
    );
    assert_eq!(editor.finish().unwrap(), file);
}

/// A `DocumentSummaryInformation` stream that holds only the user-defined
/// section gets its document-summary section first ([MS-OLEPS] 2.21).
#[test]
fn a_document_summary_section_is_written_before_the_user_defined_one() {
    let user_defined = section_body(&[codepage_property(1252), (2, lpstr(b"x\0"))]);
    let stream = sections_stream(&[(USER_DEFINED_PROPERTIES_FMTID, user_defined)]);
    let file = compound_file_with(&[(Binding::DocumentSummaryInformation, &stream)]);
    let mut editor = Edit::new(file, OleFileLimits::default()).unwrap();
    let initial = SummaryProperties::from_editor(&editor).unwrap();
    let mut properties = initial.clone();
    properties.set("Company", "Company").unwrap();
    properties.stage_changes(&initial, &mut editor).unwrap();
    let edited = editor.finish().unwrap();
    let written =
        Stream::parse(&read_stream(&edited, Binding::DocumentSummaryInformation)).unwrap();
    let order: Vec<Guid> = written
        .sections
        .iter()
        .map(|section| section.format_identifier)
        .collect();
    assert_eq!(
        order,
        [
            DOCUMENT_SUMMARY_INFORMATION_FMTID,
            USER_DEFINED_PROPERTIES_FMTID
        ]
    );
    assert_eq!(
        written.sections[1].property(2),
        Some(&Value::Lpstr("x".into()))
    );
}

// --- Typed refusals, atomic staging and the non-simple editor ---

fn is_content_refusal(error: &crate::Error) -> bool {
    matches!(
        error,
        crate::Error::Refused(refusal)
            if refusal.kind() == litchi_core::edit::RefusalKind::UnsupportedContent
    )
}

/// A stream that would not read back as written, and a stream read with a
/// content-changing repair, are refused as content the edit cannot carry,
/// not as a malformed file.
#[test]
fn read_back_and_lossy_refusals_are_typed_content_refusals() {
    let opaque = summary_stream(&[
        codepage_property(1252),
        (0, vec![0, 0]),
        (PID_TITLE, lpstr(b"Old\0")),
    ]);
    let refused = set_title(compound_file(&opaque), "New").unwrap_err();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert!(refused.to_string().contains("read back"), "{refused}");

    let mut overrun = typed(VT_LPSTR, &u32le(u32::MAX));
    overrun.extend_from_slice(b"xx\0\0");
    let lossy = summary_stream(&[
        codepage_property(1252),
        (PID_TITLE, lpstr(b"Old\0")),
        (PID_SUBJECT, overrun),
    ]);
    let refused = set_title(compound_file(&lossy), "New").unwrap_err();
    assert!(is_content_refusal(&refused), "{refused:?}");
    let mut editor = Edit::new(compound_file(&lossy), OleFileLimits::default()).unwrap();
    let section = editor
        .property_set(Binding::SummaryInformation)
        .unwrap()
        .unwrap();
    let refused = editor
        .replace(Binding::SummaryInformation, section)
        .unwrap_err();
    assert!(is_content_refusal(&refused), "{refused:?}");
}

/// When a later replacement is refused, `stage_changes` takes back the ones
/// it already staged: the editor is left as it was.
#[test]
fn stage_changes_stages_nothing_when_a_replacement_is_refused() {
    let summary = summary_stream(&[codepage_property(1252), (PID_TITLE, lpstr(b"Old\0"))]);
    // The user-defined section's PID 0 `00 00` cannot be written back, so
    // rewriting the DocumentSummaryInformation stream is refused after the
    // SummaryInformation one is staged.
    let user_defined = one_section_stream(
        USER_DEFINED_PROPERTIES_FMTID,
        &[codepage_property(1252), (0, vec![0, 0]), (2, lpstr(b"v\0"))],
    );
    let document_summary = sections_stream(&[
        (
            DOCUMENT_SUMMARY_INFORMATION_FMTID,
            section_body(&[codepage_property(1252)]),
        ),
        (USER_DEFINED_PROPERTIES_FMTID, user_defined[48..].to_vec()),
    ]);
    let file = compound_file_with(&[
        (Binding::SummaryInformation, &summary),
        (Binding::DocumentSummaryInformation, &document_summary),
    ]);
    let mut editor = Edit::new(file.clone(), OleFileLimits::default()).unwrap();
    let initial = SummaryProperties::from_editor(&editor).unwrap();
    let mut properties = initial.clone();
    properties.set("Title", "New").unwrap();
    properties.set("Company", "Company").unwrap();
    let refused = properties.stage_changes(&initial, &mut editor).unwrap_err();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert_eq!(editor.finish().unwrap(), file);
}

/// A non-simple property set holding `contents` as its `CONTENTS` stream.
fn non_simple_snapshot(contents: &[u8]) -> non_simple::Snapshot {
    let mut writer = OleWriter::new();
    writer.create_stream(&["CONTENTS"], contents).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    non_simple::Snapshot::open(output.into_inner(), non_simple::Limits::default()).unwrap()
}

/// The non-simple editor refuses, as the simple one does, to write a
/// `CONTENTS` stream that would not read back as written, and to rewrite
/// one read with a content-changing repair.
#[test]
fn the_non_simple_editor_refuses_what_would_not_read_back_or_was_read_lossily() {
    let custom = Guid::from_bytes([0x11; 16]);
    let opaque = non_simple_snapshot(&one_section_stream(
        custom,
        &[
            codepage_property(1252),
            (0, vec![0, 0]),
            (2, typed(VT_I4, &u32le(1))),
        ],
    ));
    assert!(
        opaque
            .contents()
            .unwrap()
            .tolerance_report()
            .contains(PropertyDefect::OpaqueDictionary)
    );
    let mut edit = opaque.edit();
    edit.set_property(custom, 3, Value::I4(2)).unwrap();
    let refused = edit.commit().err().unwrap();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert!(refused.to_string().contains("read back"), "{refused}");

    let mut overrun = typed(VT_LPSTR, &u32le(u32::MAX));
    overrun.extend_from_slice(b"xx\0\0");
    let lossy = non_simple_snapshot(&one_section_stream(
        custom,
        &[
            codepage_property(1252),
            (2, typed(VT_I4, &u32le(1))),
            (3, overrun),
        ],
    ));
    assert!(
        !lossy
            .contents()
            .unwrap()
            .tolerance_report()
            .preserves_content()
    );
    let mut edit = lossy.edit();
    edit.set_property(custom, 4, Value::I4(2)).unwrap();
    let refused = edit.commit().err().unwrap();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert!(
        refused.to_string().contains("content-changing repairs"),
        "{refused}"
    );

    // A clean CONTENTS stream still takes the edit.
    let clean = non_simple_snapshot(&one_section_stream(
        custom,
        &[codepage_property(1252), (2, typed(VT_I4, &u32le(1)))],
    ));
    let mut edit = clean.edit();
    edit.set_property(custom, 3, Value::I4(2)).unwrap();
    let committed = edit.commit().unwrap();
    assert_eq!(
        committed
            .package()
            .contents()
            .unwrap()
            .section(custom)
            .unwrap()
            .property(3),
        Some(&Value::I4(2))
    );
}

// --- Values at unaligned offsets and byte-swapped FMTIDs ---

/// The canonical `SummaryInformation` stream litchi writes for a code page,
/// a title that needs one padding byte, and an author.
fn written_summary_stream() -> Vec<u8> {
    let mut section = Section::new(SUMMARY_INFORMATION_FMTID);
    section.set_page(CodePage::WINDOWS_1252);
    section
        .add(PID_TITLE, Value::Lpstr("Title page".into()))
        .unwrap();
    section
        .add(4, Value::Lpstr("J. T. Anderson".into()))
        .unwrap();
    Stream::new(section).to_bytes().unwrap()
}

/// `stream` with the padding byte after property `identifier` removed, and
/// the property table and section size moved to match: every later value
/// then starts at an offset that is not a multiple of 4.
fn without_padding_after(stream: &[u8], identifier: u32) -> Vec<u8> {
    let word = |at: usize| u32::from_le_bytes(stream[at..at + 4].try_into().unwrap());
    let section = usize::try_from(word(44)).unwrap();
    let count = usize::try_from(word(section + 4)).unwrap();
    let descriptors = (0..count)
        .map(|index| section + 8 + index * 8)
        .collect::<Vec<_>>();
    let start = descriptors
        .iter()
        .find(|descriptor| word(**descriptor) == identifier)
        .map(|descriptor| word(descriptor + 4))
        .unwrap();
    let next = descriptors
        .iter()
        .map(|descriptor| word(descriptor + 4))
        .filter(|offset| *offset > start)
        .min()
        .unwrap();
    let padding = section + usize::try_from(next).unwrap() - 1;
    assert_eq!(stream[padding], 0, "the removed byte must be padding");
    let mut adjusted = stream.to_vec();
    adjusted.remove(padding);
    for descriptor in descriptors {
        let offset = word(descriptor + 4);
        if offset > start {
            adjusted[descriptor + 4..descriptor + 8].copy_from_slice(&u32le(offset - 1));
        }
    }
    adjusted[section..section + 4].copy_from_slice(&u32le(word(section) - 1));
    adjusted
}

/// `stream` with its first section's FMTID stored with big-endian `Data1`,
/// `Data2` and `Data3` fields, as Macintosh Word 6 writes it.
fn with_byte_swapped_format_identifier(stream: &[u8]) -> Vec<u8> {
    let mut swapped = stream.to_vec();
    swapped[28..32].reverse();
    swapped[32..34].reverse();
    swapped[34..36].reverse();
    swapped
}

/// Sets nothing through the metadata editor, as a no-op save does.
fn save_unchanged(file: Vec<u8>) -> Vec<u8> {
    let mut editor = Edit::new(file, OleFileLimits::default()).unwrap();
    let initial = SummaryProperties::from_editor(&editor).unwrap();
    assert!(
        !initial
            .clone()
            .stage_changes(&initial, &mut editor)
            .unwrap()
    );
    editor.finish().unwrap()
}

/// [MS-OLEPS] 2.19 asks for offsets that are multiples of 4; Office and
/// Macintosh Word 6 write others. The offset table locates every value, so
/// it is read where it points with nothing substituted or recorded.
#[test]
fn values_at_unaligned_offsets_are_read_where_they_point() {
    let written = written_summary_stream();
    let source = Stream::parse(&written).unwrap();
    let unaligned = without_padding_after(&written, PID_TITLE);
    assert_eq!(unaligned.len(), written.len() - 1);

    let stream = Stream::parse(&unaligned).unwrap();
    assert!(stream.tolerance_report().is_clean());
    assert_eq!(section_of(&stream), section_of(&source));
    // A rewrite places every value at a multiple of 4 again.
    assert_eq!(stream.to_bytes().unwrap(), written);

    let file = compound_file(&unaligned);
    let mut ole = OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
    let (metadata, report) = ole.metadata_with_report().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Title page"));
    assert_eq!(metadata.author.as_deref(), Some("J. T. Anderson"));
    assert!(report.is_clean());
}

#[test]
fn a_malformed_value_at_an_unaligned_offset_is_still_dropped() {
    let unaligned = without_padding_after(&written_summary_stream(), PID_TITLE);
    let section = 48;
    let author = section + usize::try_from(stream_offset_of(&unaligned, 4)).unwrap();
    let mut malformed = unaligned.clone();
    // A string length that runs past the stream end.
    malformed[author + 4..author + 8].copy_from_slice(&u32le(0x1000));

    let stream = Stream::parse(&malformed).unwrap();
    assert_eq!(
        recorded(stream.tolerance_report()),
        vec![(Defect::Property(PropertyDefect::MalformedValue), 4)]
    );
    assert_eq!(
        section_of(&stream).property(PID_TITLE),
        Some(&Value::Lpstr("Title page".into()))
    );
    assert_eq!(section_of(&stream).property(4), None);
}

/// The offset of property `identifier` in the first section's table.
fn stream_offset_of(stream: &[u8], identifier: u32) -> u32 {
    let word = |at: usize| u32::from_le_bytes(stream[at..at + 4].try_into().unwrap());
    let count = usize::try_from(word(52)).unwrap();
    (0..count)
        .map(|index| 56 + index * 8)
        .find(|descriptor| word(*descriptor) == identifier)
        .map(|descriptor| word(descriptor + 4))
        .unwrap()
}

/// The repair keeps every value, so an edit rewrites the stream aligned and
/// a save without changes keeps the source bytes.
#[test]
fn a_stream_read_at_unaligned_offsets_is_rewritten_aligned() {
    let unaligned = without_padding_after(&written_summary_stream(), PID_TITLE);
    let file = compound_file_with(&[(Binding::SummaryInformation, &unaligned)]);
    assert_eq!(save_unchanged(file.clone()), file);

    let edited = set_title(file, "New title").unwrap();
    let after = reread_summary(&edited);
    assert_eq!(
        after.property(PID_TITLE),
        Some(&Value::Lpstr("New title".into()))
    );
    assert_eq!(
        after.property(4),
        Some(&Value::Lpstr("J. T. Anderson".into()))
    );

    // The non-simple editor rewrites such a `CONTENTS` stream as well.
    let custom = Guid::from_bytes([0x11; 16]);
    let mut contents = unaligned.clone();
    contents[28..44].copy_from_slice(custom.as_bytes());
    let snapshot = non_simple_snapshot(&contents);
    let mut edit = snapshot.edit();
    edit.set_property(custom, 5, Value::I4(2)).unwrap();
    let committed = edit.commit().unwrap();
    let section = committed.package().contents().unwrap();
    let section = section.section(custom).unwrap();
    assert_eq!(
        section.property(4),
        Some(&Value::Lpstr("J. T. Anderson".into()))
    );
    assert_eq!(section.property(5), Some(&Value::I4(2)));
}

#[test]
fn a_byte_swapped_summary_format_identifier_is_read_as_the_standard_one() {
    let written = written_summary_stream();
    let swapped = with_byte_swapped_format_identifier(&written);
    assert_ne!(swapped, written);

    let stream = Stream::parse(&swapped).unwrap();
    assert_eq!(
        recorded(stream.tolerance_report()),
        vec![(Defect::Stream(StreamDefect::ByteSwappedFormatIdentifier), 0)]
    );
    assert!(stream.tolerance_report().preserves_content());
    assert_eq!(stream, {
        let mut source = Stream::parse(&written).unwrap();
        source.tolerance = stream.tolerance_report().clone();
        source
    });
    // A rewrite stores the FMTID little-endian.
    assert_eq!(stream.to_bytes().unwrap(), written);

    // Macintosh Word 6 combines it with unaligned offsets.
    let mac = with_byte_swapped_format_identifier(&without_padding_after(&written, PID_TITLE));
    let file = compound_file(&mac);
    let mut ole = OleFile::open(Cursor::new(file.as_slice()), OleFileLimits::default()).unwrap();
    let (metadata, report) = ole.metadata_with_report().unwrap();
    assert_eq!(metadata.title.as_deref(), Some("Title page"));
    assert_eq!(metadata.author.as_deref(), Some("J. T. Anderson"));
    assert_eq!(
        recorded(&report),
        vec![(Defect::Stream(StreamDefect::ByteSwappedFormatIdentifier), 0)]
    );

    assert_eq!(save_unchanged(file.clone()), file);
    let edited = set_title(file, "New title").unwrap();
    let rewritten = read_stream(&edited, Binding::SummaryInformation);
    assert_eq!(&rewritten[28..44], SUMMARY_INFORMATION_FMTID.as_bytes());
    let after = reread_summary(&edited);
    assert_eq!(
        after.property(PID_TITLE),
        Some(&Value::Lpstr("New title".into()))
    );
    assert_eq!(
        after.property(4),
        Some(&Value::Lpstr("J. T. Anderson".into()))
    );
}

/// The other metadata FMTIDs are read the same way; a byte-swapped FMTID
/// next to the standard one, or a byte-swapped FMTID that is not a metadata
/// FMTID, is read as stored.
#[test]
fn byte_swapped_format_identifiers_are_repaired_only_when_unambiguous() {
    let body = section_body(&[codepage_property(1252), (2, lpstr(b"Category\0"))]);
    let swap = |guid: Guid| {
        let mut bytes = *guid.as_bytes();
        bytes[..4].reverse();
        bytes[4..6].reverse();
        bytes[6..8].reverse();
        Guid::from_bytes(bytes)
    };
    for standard in [
        DOCUMENT_SUMMARY_INFORMATION_FMTID,
        USER_DEFINED_PROPERTIES_FMTID,
    ] {
        let stream = Stream::parse(&sections_stream(&[(swap(standard), body.clone())])).unwrap();
        assert!(stream.section(standard).is_some());
        assert_eq!(
            recorded(stream.tolerance_report()),
            vec![(Defect::Stream(StreamDefect::ByteSwappedFormatIdentifier), 0)]
        );
    }

    let both = sections_stream(&[
        (DOCUMENT_SUMMARY_INFORMATION_FMTID, body.clone()),
        (swap(DOCUMENT_SUMMARY_INFORMATION_FMTID), body.clone()),
    ]);
    let stream = Stream::parse(&both).unwrap();
    assert!(stream.tolerance_report().is_clean());
    assert!(
        stream
            .section(swap(DOCUMENT_SUMMARY_INFORMATION_FMTID))
            .is_some()
    );

    let custom = Guid::from_bytes([
        0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0a, 0x0b, 0x0c, 0x0d, 0x0e, 0x0f,
        0x10,
    ]);
    let stream = Stream::parse(&sections_stream(&[(swap(custom), body)])).unwrap();
    assert!(stream.tolerance_report().is_clean());
    assert!(stream.section(swap(custom)).is_some());
}

/// An element-only edit (no `CONTENTS` change) re-serializes the source
/// `CONTENTS`, so it is refused typed when that stream would not read back
/// as written (an opaque PID 0) or was read with content-changing repairs,
/// and the source stays unchanged.
#[test]
fn the_non_simple_editor_refuses_element_only_edits_of_unwritable_contents() {
    let custom = Guid::from_bytes([0x11; 16]);
    let opaque = non_simple_snapshot(&one_section_stream(
        custom,
        &[
            codepage_property(1252),
            (0, vec![0, 0]),
            (2, typed(VT_I4, &u32le(1))),
        ],
    ));
    let mut edit = opaque.edit();
    edit.set_stream(&["Extra"], b"payload".to_vec()).unwrap();
    let refused = edit.commit().err().unwrap();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert!(refused.to_string().contains("read back"), "{refused}");
    // The no-op commit still publishes the exact source.
    let noop = opaque.edit().commit().unwrap();
    assert_eq!(noop.package().source_shared(), opaque.source_shared());

    let mut overrun = typed(VT_LPSTR, &u32le(u32::MAX));
    overrun.extend_from_slice(b"xx\0\0");
    let lossy = non_simple_snapshot(&one_section_stream(
        custom,
        &[
            codepage_property(1252),
            (2, typed(VT_I4, &u32le(1))),
            (3, overrun),
        ],
    ));
    let mut edit = lossy.edit();
    edit.set_stream(&["Extra"], b"payload".to_vec()).unwrap();
    let refused = edit.commit().err().unwrap();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert!(
        refused.to_string().contains("content-changing repairs"),
        "{refused}"
    );
}

/// `replace_contents` on a source whose `CONTENTS` was read with
/// content-changing repairs is refused typed at commit, even with a clean
/// candidate.
#[test]
fn the_non_simple_editor_refuses_replacing_lossy_contents() {
    let custom = Guid::from_bytes([0x11; 16]);
    let mut overrun = typed(VT_LPSTR, &u32le(u32::MAX));
    overrun.extend_from_slice(b"xx\0\0");
    let lossy = non_simple_snapshot(&one_section_stream(
        custom,
        &[
            codepage_property(1252),
            (2, typed(VT_I4, &u32le(1))),
            (3, overrun),
        ],
    ));
    let mut candidate = lossy.contents().unwrap();
    candidate.sections[0].remove(3);
    let mut edit = lossy.edit();
    edit.replace_contents(candidate).unwrap();
    let refused = edit.commit().err().unwrap();
    assert!(is_content_refusal(&refused), "{refused:?}");
    assert!(
        refused.to_string().contains("content-changing repairs"),
        "{refused}"
    );
}
