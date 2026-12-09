//! Excel 4.0 worksheets and Excel 5.0/95 workbooks through the unified API:
//! they open as XLS, read like any other XLS, refuse every edit by name,
//! save their untouched source byte for byte, and convert to XLSX.
#![cfg(feature = "xls")]

use std::path::PathBuf;

use litchi_core::FileFormat;
use litchi_ops::capabilities::{Support, Verb};
use litchi_ops::{Code, ToleranceReport, open, open_bytes, props};

/// The Excel 4.0 worksheets and the Excel 5.0/95 workbook of the fixtures,
/// each with a phrase of its text and its version's name.
const FIXTURES: [(&str, &str, &str); 3] = [
    ("107188.xls", "FAA BUDGET AUTHORITY", "Excel 4.0"),
    ("618148.xls", "Ka predicted", "Excel 4.0"),
    ("600796.xls", "SPTR S-BAND ANTENNA", "Excel 5.0/95"),
];

fn fixture(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/xls")
        .join(name)
}

fn record(kind: u16, payload: &[u8]) -> Vec<u8> {
    let mut out = kind.to_le_bytes().to_vec();
    out.extend_from_slice(&u16::try_from(payload.len()).unwrap().to_le_bytes());
    out.extend_from_slice(payload);
    out
}

/// An Excel 4.0 worksheet with a number in B3 and a note on it.
fn worksheet_with_note() -> Vec<u8> {
    let mut bytes = record(0x0409, &[0, 0, 0x10, 0, 0, 0]);
    let mut number = vec![2, 0, 1, 0, 0, 0];
    number.extend_from_slice(&1.5_f64.to_le_bytes());
    bytes.extend(record(0x0203, &number));
    let mut note = vec![2, 0, 1, 0];
    note.extend_from_slice(&9_u16.to_le_bytes());
    note.extend_from_slice(b"Checked.\n");
    bytes.extend(record(0x001C, &note));
    bytes.extend(record(0x000A, &[]));
    bytes
}

fn note_prop(file: &litchi_ops::File, key: &str) -> Option<String> {
    file.get("/sheet[1]/comment[1]")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

fn assert_read_only(error: &litchi_ops::Error, version: &str) {
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    let message = error.message();
    assert!(message.contains(version), "{message}");
    assert!(message.contains("read-only"), "{message}");
    assert!(message.contains("BIFF8"), "{message}");
    assert!(!message.contains("--upgrade-biff8"), "{message}");
    assert!(
        error.suggestion().is_some_and(|text| text.contains("XLSX")),
        "the refusal names the conversion: {error}"
    );
    assert_eq!(
        error.remedy(),
        Some(litchi_ops::error::Remedy::Convert(FileFormat::Xlsx)),
        "{error}"
    );
}

#[test]
fn legacy_workbooks_open_as_xls_and_read() {
    for (name, phrase, _) in FIXTURES {
        for file in [
            open(fixture(name)).unwrap(),
            open_bytes(std::fs::read(fixture(name)).unwrap()).unwrap(),
        ] {
            assert_eq!(file.format(), Some(FileFormat::Xls), "{name}");
            assert!(file.text().unwrap().contains(phrase), "{name}");
            assert!(file.get("/sheet[1]/A1").is_ok(), "{name}");
            let ToleranceReport::Xls(report) = file.tolerance_report().unwrap() else {
                panic!("{name}: an XLS report");
            };
            assert!(
                report.defects().iter().any(|entry| matches!(
                    entry.defect(),
                    litchi_xls::Defect::Biff4(_) | litchi_xls::Defect::Biff5(_)
                )),
                "{name}: the legacy read findings reach the unified report"
            );
            let capabilities = file.capabilities();
            for verb in [Verb::Set, Verb::Add, Verb::Remove] {
                assert!(
                    !matches!(capabilities.verb(verb), Support::Supported),
                    "{name}: {verb:?} is refused"
                );
            }
            assert!(
                matches!(capabilities.verb(Verb::Save), Support::Supported),
                "{name}: a no-op save is offered"
            );
        }
    }
    let detected = litchi_ops::detect::detect_file_format_from_bytes(
        &std::fs::read(fixture("107188.xls")).unwrap(),
        &litchi_ops::detect::SourceLimits::default(),
    );
    assert_eq!(detected, Some(FileFormat::Xls));
}

#[test]
fn legacy_edits_refuse_by_version_and_saves_keep_the_source() {
    for (name, _, version) in FIXTURES {
        let original = std::fs::read(fixture(name)).unwrap();
        let file = open(fixture(name)).unwrap();
        let directory = tempfile::tempdir().unwrap();
        assert_eq!(file.to_bytes().unwrap(), original, "{name}");
        let mut written = Vec::new();
        file.write_to(&mut written).unwrap();
        assert_eq!(written, original, "{name}");
        let copy = directory.path().join("copy.xls");
        file.save_as(&copy).unwrap();
        assert_eq!(std::fs::read(&copy).unwrap(), original, "{name}");
        assert_read_only(
            &file
                .set(
                    "/sheet[1]/A1",
                    props! { litchi_ops::Key::wire("value") => "changed" },
                )
                .unwrap_err(),
            version,
        );
        assert_read_only(
            &file
                .set(
                    "/metadata",
                    props! { litchi_ops::Key::wire("title") => "changed" },
                )
                .unwrap_err(),
            version,
        );
        assert_read_only(&file.remove("/sheet[1]/A1").unwrap_err(), version);
        assert_eq!(std::fs::read(fixture(name)).unwrap(), original, "{name}");
    }
}

#[test]
fn bare_biff_streams_other_than_excel4_worksheets_refuse_by_version() {
    // An Excel 3.0 worksheet BOF and an Excel 4.0 workbook BOF.
    for bof in [
        [0x09, 0x02, 0x06, 0x00, 0x00, 0x00, 0x10, 0x00, 0x00, 0x00],
        [0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00],
    ] {
        let mut bytes = bof.to_vec();
        bytes.extend_from_slice(&[0x0A, 0x00, 0x00, 0x00]);
        let error = open_bytes(bytes).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedFormat, "{error}");
    }
}

#[test]
fn legacy_notes_read_without_an_author() {
    let file = open_bytes(worksheet_with_note()).unwrap();
    assert_eq!(file.query("comment").unwrap().count(), 1);
    assert_eq!(note_prop(&file, "ref").as_deref(), Some("B3"));
    assert_eq!(note_prop(&file, "text").as_deref(), Some("Checked.\n"));
    assert_eq!(note_prop(&file, "author"), None);
}

#[cfg(feature = "conversion")]
#[test]
fn legacy_notes_convert_with_an_empty_author() {
    let file = open_bytes(worksheet_with_note()).unwrap();
    let converted = file.convert_to(FileFormat::Xlsx).unwrap();
    let xlsx = open_bytes(converted.output).unwrap();
    assert_eq!(xlsx.query("comment").unwrap().count(), 1);
    assert_eq!(note_prop(&xlsx, "text").as_deref(), Some("Checked.\n"));
    assert_eq!(note_prop(&xlsx, "author").as_deref(), Some(""));
}

#[cfg(feature = "conversion")]
#[test]
fn legacy_workbooks_convert_to_xlsx() {
    for (name, phrase, version) in FIXTURES {
        let file = open(fixture(name)).unwrap();
        // Conversion back to XLS would re-serialize the workbook.
        assert_read_only(&file.convert_to(FileFormat::Xls).unwrap_err(), version);
        let converted = file.convert_to(FileFormat::Xlsx).unwrap();
        let xlsx = open_bytes(converted.output).unwrap();
        assert_eq!(xlsx.format(), Some(FileFormat::Xlsx), "{name}");
        assert!(xlsx.text().unwrap().contains(phrase), "{name}");
    }
}

/// Each read-only format's capability refusal names its own conversion: XLSX
/// for a legacy `.xls`, DOCX for a Word 6.0/95 `.doc`.
#[cfg(feature = "doc")]
#[test]
fn read_only_capability_follow_ups_name_each_formats_conversion() {
    let doc =
        PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../test-data/govdocs1/doc/894533.doc");
    for (path, follow_up, reason) in [
        (fixture("107188.xls"), "XLSX", "Excel 4.0"),
        (fixture("600796.xls"), "XLSX", "Excel 5.0/95"),
        (doc, "DOCX", "Word 6.0"),
    ] {
        let file = open(&path).unwrap();
        for verb in [Verb::Set, Verb::Add, Verb::Remove] {
            let Support::Unsupported {
                code,
                follow_up: found,
                reason: why,
            } = file.capabilities().verb(verb)
            else {
                panic!("{}: {verb:?} is refused", path.display());
            };
            assert_eq!(code, Code::UnsupportedCapability, "{}", path.display());
            assert!(found.contains(follow_up), "{}: {found}", path.display());
            assert!(
                why.contains(reason) && why.contains("read-only"),
                "{}: {why}",
                path.display()
            );
        }
    }
}

/// The refusal text names the version and what was refused, at the top
/// level of the error.
#[test]
fn legacy_refusals_name_the_version_and_the_refused_action() {
    let file = open(fixture("600796.xls")).unwrap();
    let error = file
        .set(
            "/metadata",
            props! { litchi_ops::Key::wire("title") => "changed" },
        )
        .unwrap_err();
    let text = error.to_string();
    assert!(text.contains("Excel 5.0/95"), "{text}");
    assert!(text.contains("document properties"), "{text}");
    assert!(!text.contains("editing the workbook"), "{text}");
    let text = file
        .set(
            "/sheet[1]/A1",
            props! { litchi_ops::Key::wire("value") => "changed" },
        )
        .unwrap_err()
        .to_string();
    assert!(
        text.contains("Excel 5.0/95") && text.contains("editing the workbook"),
        "{text}"
    );
}

/// Removing the signature of a signed Excel 5.0/95 workbook would rewrite
/// it, so its publication is refused as read-only; the signed file itself
/// still saves its exact bytes.
#[test]
fn a_signed_legacy_workbook_refuses_signature_removal() {
    let original = std::fs::read(fixture("600796.xls")).unwrap();
    let book = litchi_cfb::OleFile::open(
        std::io::Cursor::new(original.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap()
    .open_stream(&["Book"])
    .unwrap();
    let mut ole = litchi_cfb::writer::OleWriter::new();
    ole.create_stream_owned(&["Book"], book).unwrap();
    ole.create_stream_owned(&["_xmlsignatures"], vec![0; 16])
        .unwrap();
    let mut signed = std::io::Cursor::new(Vec::new());
    ole.write_to(&mut signed).unwrap();
    let signed = signed.into_inner();
    let file = open_bytes(signed.clone()).unwrap();
    let litchi_ops::File::Signed(handle) = file else {
        panic!("a signed workbook");
    };
    assert_eq!(handle.file().to_bytes().unwrap(), signed);
    let unsigned = handle.unsign();
    assert_eq!(
        unsigned.capabilities().verb(Verb::Save).code(),
        Some(Code::UnsupportedCapability)
    );
    let error = unsigned.to_bytes().unwrap_err();
    assert_read_only(&error, "Excel 5.0/95");
    assert!(error.message().contains("signature"), "{error}");
}

/// The Excel 5.0/95 "sheet displayed" flag does not become page-break
/// preview in the XLSX conversion.
#[cfg(feature = "conversion")]
#[test]
fn legacy_conversion_keeps_the_normal_view() {
    use std::io::Read as _;
    let converted = open(fixture("600796.xls"))
        .unwrap()
        .convert_to(FileFormat::Xlsx)
        .unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(converted.output)).unwrap();
    let mut sheets = 0;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().to_string();
        if !name.starts_with("xl/worksheets/sheet") {
            continue;
        }
        let mut xml = String::new();
        entry.read_to_string(&mut xml).unwrap();
        assert!(!xml.contains("pageBreakPreview"), "{name}");
        sheets += 1;
    }
    assert!(sheets > 0);
}

#[cfg(feature = "conversion")]
#[test]
fn biff8_upgrade_is_explicit_and_creates_a_separate_editable_file() {
    use litchi_ops::conversion::{Limits, OnLoss, Options};
    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("input.xls");
    let output = dir.path().join("output.xls");
    let original = worksheet_with_note();
    std::fs::write(&input, &original).unwrap();
    let file = open(&input).unwrap();
    let options = Options::new().upgrade_biff8(true);
    assert!(file.export_with(&input, &options).is_err());
    assert_eq!(std::fs::read(&input).unwrap(), original);
    assert!(
        file.export_with(&output, &options.clone().on_loss(OnLoss::Fail))
            .is_err()
    );
    assert!(!output.exists());
    assert!(file.convert_to_with(FileFormat::Xlsx, &options).is_err());
    assert!(
        file.convert_to_with(
            FileFormat::Xls,
            &options.clone().limits(Limits::new().max_output_bytes(8))
        )
        .is_err()
    );
    let exported = file.export_with(&output, &options).unwrap();
    assert!(
        exported
            .report
            .findings()
            .iter()
            .any(|f| matches!(f.reason, litchi_convert::Reason::CommentAuthorNormalized))
    );
    let copy = open(&output).unwrap();
    assert_eq!(note_prop(&copy, "text").as_deref(), Some("Checked.\n"));
    let edited = copy
        .set(
            "/sheet[1]/B3",
            props! { litchi_ops::Key::wire("value") => "9" },
        )
        .unwrap();
    assert!(
        open_bytes(edited.to_bytes().unwrap())
            .unwrap()
            .text()
            .unwrap()
            .contains('9')
    );
    assert!(copy.convert_to_with(FileFormat::Xls, &options).is_err());
    assert_eq!(std::fs::read(&input).unwrap(), original);
}
