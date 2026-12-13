//! The input-validation contract shared by the structure targets: any input
//! yields a typed error, or a document whose reads, publication and
//! conversion stay within the configured limits.

#![allow(dead_code)]

use litchi::{FileFormat, OpenOptions, open_bytes_with};
use litchi_convert::{Limits, Options, ReopenLimits};

#[path = "../unified/mod.rs"]
mod unified;

/// Ceiling for published and converted output.
pub const OUTPUT_LIMIT: u64 = 8 << 20;

/// Opens `bytes` through the facade and, if it opens, reads, publishes and
/// converts it. Returns whether the facade accepted the input.
pub fn facade(bytes: &[u8], options: &OpenOptions, sibling: FileFormat) -> bool {
    let Ok(file) = open_bytes_with(bytes, options) else {
        return false;
    };
    let format = file.format();
    unified::read(&file);
    if let Ok(saved) = file.to_bytes() {
        assert!(
            saved.len() as u64 <= OUTPUT_LIMIT,
            "published {} bytes",
            saved.len()
        );
        let published = OpenOptions::new().max_input_bytes(OUTPUT_LIMIT);
        match open_bytes_with(saved.as_slice(), &published) {
            Ok(reopened) => {
                assert_eq!(reopened.format(), format, "format changed on reopen");
                let _ = reopened.text();
            },
            Err(error) => panic!("published {format:?} bytes do not reopen: {error}"),
        }
    }
    let options = Options::new()
        .limits(
            Limits::new()
                .max_input_bytes(OUTPUT_LIMIT)
                .max_output_bytes(OUTPUT_LIMIT)
                .max_findings(128),
        )
        .reopen_limits(ReopenLimits::new().max_input_bytes(OUTPUT_LIMIT));
    if let Ok(converted) = file.convert_to_with(sibling, &options) {
        assert_eq!(converted.target, sibling);
        assert!(converted.output.len() as u64 <= OUTPUT_LIMIT);
        assert!(converted.report.findings().len() <= 128);
    }
    true
}

/// Opens `bytes` with the format's own package reader.
pub fn format_reader(bytes: &[u8], format: FileFormat) -> bool {
    match format {
        FileFormat::Doc => litchi::doc::Package::from_bytes(bytes).is_ok(),
        FileFormat::Xls => litchi::xls::Package::from_bytes(bytes).is_ok(),
        FileFormat::Ppt => litchi::ppt::Package::from_bytes(bytes).is_ok(),
        FileFormat::Docx => litchi::docx::Package::from_bytes(bytes).is_ok(),
        FileFormat::Xlsx => litchi::xlsx::Package::from_bytes(bytes).is_ok(),
        FileFormat::Xlsb => litchi::xlsb::Package::from_bytes(bytes).is_ok(),
        FileFormat::Pptx => litchi::pptx::Package::from_bytes(bytes).is_ok(),
        FileFormat::Odt => litchi::odt::Package::from_bytes(bytes).is_ok(),
        FileFormat::Ods => litchi::ods::Package::from_bytes(bytes).is_ok(),
        FileFormat::Odp => litchi::odp::Package::from_bytes(bytes).is_ok(),
        FileFormat::Rtf => litchi::rtf::Package::from_bytes(bytes).is_ok(),
        _ => unreachable!("no format reader for {format:?}"),
    }
}
