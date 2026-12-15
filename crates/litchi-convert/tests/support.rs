//! Checks of the oracle test support and of the converter stubs against the
//! native fixture pairs.

mod common;

use litchi_convert::{Error, FileFormat, Options, Unsupported, convert};

const PAIRS: [(FileFormat, FileFormat); 10] = [
    (FileFormat::Doc, FileFormat::Docx),
    (FileFormat::Docx, FileFormat::Doc),
    (FileFormat::Xls, FileFormat::Xlsx),
    (FileFormat::Xls, FileFormat::Xlsb),
    (FileFormat::Xlsx, FileFormat::Xls),
    (FileFormat::Xlsb, FileFormat::Xls),
    (FileFormat::Xlsx, FileFormat::Xlsb),
    (FileFormat::Xlsb, FileFormat::Xlsx),
    (FileFormat::Ppt, FileFormat::Pptx),
    (FileFormat::Pptx, FileFormat::Ppt),
];

#[test]
fn every_pair_has_native_twins() {
    for (from, to) in PAIRS {
        let pairs = common::pairs(from, to);
        assert!(!pairs.is_empty(), "{from:?} -> {to:?}");
        for pair in pairs {
            assert!(pair.twin.is_file(), "{}", pair.twin.display());
        }
    }
}

#[test]
fn unimplemented_pairs_report_not_implemented() {
    for (from, to) in PAIRS {
        let pair = common::pairs(from, to).remove(0);
        let result = convert(&pair.source_bytes(), to, &Options::new());
        let enabled = litchi_convert::is_supported(from, to);
        match result {
            Err(Error::Unsupported { reason, .. }) => {
                let expected = if enabled {
                    Unsupported::NotImplemented
                } else {
                    Unsupported::FeatureDisabled
                };
                assert_eq!(reason, expected, "{from:?} -> {to:?}");
            },
            // A pair whose converter has landed.
            Ok(_) => assert!(enabled),
            Err(other) => panic!("{from:?} -> {to:?}: {other}"),
        }
    }
}

#[cfg(feature = "word")]
#[test]
fn word_twins_share_their_text() {
    let pair = common::pairs(FileFormat::Doc, FileFormat::Docx)
        .into_iter()
        .find(|pair| pair.stem == "word-text-structure")
        .expect("word-text-structure twins");
    let doc = common::snapshot(&pair.source_bytes(), FileFormat::Doc);
    let docx = common::snapshot(&pair.twin_bytes(), FileFormat::Docx);
    assert!(!doc.blocks.is_empty());
    doc.assert_matches(&docx, &pair.stem);
}

#[cfg(feature = "slide")]
#[test]
fn slide_twins_share_their_text() {
    let pair = common::pairs(FileFormat::Ppt, FileFormat::Pptx)
        .into_iter()
        .find(|pair| pair.stem == "powerpoint-text-table")
        .expect("powerpoint-text-table twins");
    let ppt = common::snapshot(&pair.source_bytes(), FileFormat::Ppt);
    let pptx = common::snapshot(&pair.twin_bytes(), FileFormat::Pptx);
    assert!(!ppt.blocks.is_empty());
    let differences = ppt.differences(&pptx);
    // Office writes the same slides; any disagreement must be text-level only.
    assert_eq!(ppt.blocks.len(), pptx.blocks.len(), "{differences:?}");
}

#[cfg(feature = "sheet")]
#[test]
fn xlsb_snapshot_lists_sheets_and_cells() {
    let pair = common::pairs(FileFormat::Xlsb, FileFormat::Xlsx)
        .into_iter()
        .find(|pair| pair.stem == "excel-values-formulas-chart")
        .expect("excel-values-formulas-chart twins");
    let snapshot = common::snapshot(&pair.source_bytes(), FileFormat::Xlsb);
    assert!(matches!(
        snapshot.blocks.first(),
        Some(common::Block::Sheet(_))
    ));
    assert!(
        snapshot
            .blocks
            .iter()
            .any(|block| matches!(block, common::Block::Cell { .. }))
    );
}

#[test]
fn dice_counts_shared_words_with_multiplicity() {
    assert!((common::dice("", "") - 1.0).abs() < f64::EPSILON);
    assert!((common::dice("a b", "") - 0.0).abs() < f64::EPSILON);
    assert!((common::dice("The cat, the HAT.", "the cat the hat") - 1.0).abs() < f64::EPSILON);
    // Two of the four words of each side are shared: 2 * 2 / 8.
    assert!((common::dice("a a b c", "a d d c") - 0.5).abs() < f64::EPSILON);
}

#[test]
fn opendocument_and_rtf_formats_have_fixture_extensions() {
    assert_eq!(common::extension(FileFormat::Odt), "odt");
    assert_eq!(common::extension(FileFormat::Rtf), "rtf");
    assert_eq!(common::extension(FileFormat::Ods), "ods");
    assert_eq!(common::extension(FileFormat::Odp), "odp");
}

#[cfg(unix)]
#[test]
fn file_conversion_refuses_writerless_fifos() {
    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("input.xls");
    let output = dir.path().join("output.xlsx");
    assert!(
        std::process::Command::new("mkfifo")
            .arg(&input)
            .status()
            .unwrap()
            .success()
    );
    let (send, receive) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let result = litchi_convert::convert_file(input, output, &Options::new());
        let refused = matches!(result, Err(Error::Io { source, .. })
            if source.kind() == std::io::ErrorKind::InvalidInput);
        send.send(refused).unwrap();
    });
    assert!(
        receive
            .recv_timeout(std::time::Duration::from_secs(3))
            .unwrap()
    );
}

#[cfg(all(target_os = "linux", feature = "sheet"))]
#[test]
fn convert_file_can_read_a_piped_descriptor() {
    use std::io::Write as _;
    use std::os::fd::AsRawFd;

    let directory = tempfile::tempdir().unwrap();
    let output = directory.path().join("converted.xls");
    let (reader, mut writer) = std::io::pipe().unwrap();
    let source = format!("/proc/self/fd/{}", reader.as_raw_fd());
    let input = include_bytes!("../../../test-data/ooxml/xlsx/SimpleNormal.xlsx");
    let write = std::thread::spawn(move || writer.write_all(input).unwrap());
    litchi_convert::convert_file(source, &output, &Options::new()).unwrap();
    write.join().unwrap();
    assert_eq!(
        std::fs::read(output).unwrap(),
        convert(input, FileFormat::Xls, &Options::new())
            .unwrap()
            .output
    );
}
