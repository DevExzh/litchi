#![no_main]

//! Fuzz normal Office-family conversion through the public converter.

use libfuzzer_sys::fuzz_target;
use litchi_convert::{Limits, Options, ReopenLimits, convert};
use litchi::FileFormat;

const MAX_INPUT: u64 = 16 * 1024 * 1024;
const MAX_OUTPUT: u64 = 32 * 1024 * 1024;

fn options() -> Options {
    Options::new()
        .limits(
            Limits::new()
                .max_input_bytes(MAX_INPUT)
                .max_output_bytes(MAX_OUTPUT)
                .max_findings(256)
                .max_xml_attributes(50_000),
        )
        .reopen_limits(
            ReopenLimits::new()
                .max_input_bytes(MAX_OUTPUT)
                .max_entry_bytes(MAX_OUTPUT)
                .max_aggregate_bytes(64 * 1024 * 1024),
        )
}

fn targets_for(source: FileFormat) -> &'static [FileFormat] {
    match source {
        FileFormat::Doc => &[FileFormat::Docx],
        FileFormat::Docx => &[FileFormat::Doc],
        FileFormat::Ppt => &[FileFormat::Pptx],
        FileFormat::Pptx => &[FileFormat::Ppt],
        FileFormat::Xls => &[FileFormat::Xlsx, FileFormat::Xlsb],
        FileFormat::Xlsx => &[FileFormat::Xls, FileFormat::Xlsb],
        FileFormat::Xlsb => &[FileFormat::Xls, FileFormat::Xlsx],
        _ => &[],
    }
}

fuzz_target!(|data: &[u8]| {
    if data.is_empty() || data.len() as u64 > MAX_INPUT {
        return;
    }
    let open_options = litchi::OpenOptions::new().max_input_bytes(MAX_INPUT);
    let Ok(source) = litchi::open_bytes_with(data.to_vec(), &open_options) else {
        return;
    };
    let Some(source_format) = source.format() else {
        return;
    };
    let targets = targets_for(source_format);
    if targets.is_empty() {
        return;
    }
    let readback_options = litchi::OpenOptions::new().max_input_bytes(MAX_OUTPUT);
    for &target in targets {
        let converted = match convert(data, target, &options()) {
            Ok(converted) => converted,
            Err(_typed_refusal) => continue,
        };
        assert!(converted.output.len() as u64 <= MAX_OUTPUT);
        assert!(converted.report.findings().len() <= 256);
        let reopened = litchi::open_bytes_with(converted.output.clone(), &readback_options)
            .unwrap_or_else(|error| {
                panic!("successful conversion {source_format:?}->{target:?} did not reopen: {error}")
            });
        assert_eq!(
            reopened.format(),
            Some(target),
            "successful conversion source {source_format:?} target {target:?}"
        );
        let _ = reopened.metadata();
    }
});
