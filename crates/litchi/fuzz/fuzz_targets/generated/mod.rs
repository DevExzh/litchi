//! Facade checks for documents constructed by the format writers.

use litchi::{Code, FileFormat, OpenOptions, open_bytes_with};
use litchi_convert::{Limits, Options, ReopenLimits};

pub fn round_trip(bytes: &[u8], format: FileFormat, sibling: FileFormat) {
    const OUTPUT_LIMIT: u64 = 2 << 20;
    let size = bytes.len() as u64;
    let under = OpenOptions::new().max_input_bytes(size - 1);
    assert_eq!(
        open_bytes_with(bytes, &under).unwrap_err().code(),
        Code::LimitExceeded
    );

    let doc = open_bytes_with(bytes, &OpenOptions::new().max_input_bytes(size)).unwrap();
    assert_eq!(doc.format(), Some(format));
    let text = doc.text().unwrap();
    let metadata = doc.metadata().unwrap();
    let saved = doc.to_bytes().unwrap();
    assert!(saved.len() as u64 <= OUTPUT_LIMIT);
    let published = OpenOptions::new().max_input_bytes(OUTPUT_LIMIT);
    let reopened = open_bytes_with(saved, &published).unwrap();
    assert_eq!(reopened.format(), Some(format));
    assert_eq!(reopened.text().unwrap(), text);
    assert_eq!(reopened.metadata().unwrap(), metadata);

    let options = Options::new()
        .limits(
            Limits::new()
                .max_input_bytes(OUTPUT_LIMIT)
                .max_output_bytes(OUTPUT_LIMIT)
                .max_findings(128),
        )
        .reopen_limits(ReopenLimits::new().max_input_bytes(OUTPUT_LIMIT));
    match doc.convert_to_with(sibling, &options) {
        Ok(converted) => {
            assert_eq!(converted.target, sibling);
            assert!(converted.output.len() as u64 <= OUTPUT_LIMIT);
            assert!(converted.report.findings().len() <= 128);
            assert_eq!(
                open_bytes_with(converted.output, &published)
                    .unwrap()
                    .format(),
                Some(sibling)
            );
        },
        Err(error) if matches!(format, FileFormat::Rtf | FileFormat::Ods) => {
            assert_eq!(error.code(), Code::UnsupportedCapability);
        },
        Err(error) => panic!("generated {format:?} conversion failed: {error}"),
    }
}
