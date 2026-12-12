#![no_main]

//! Raw bytes through the facade under tight source limits, then the shared
//! read surface, a recalculated cell, a one-item batch and publication.
//!
//! The input length picks the limit profile (package members and XML,
//! RTF events, ODF XML, or input size), so every seed stays a plain
//! document. Each step returns a result or a typed error.

use std::hint::black_box;

use libfuzzer_sys::fuzz_target;
use litchi::{
    BatchItem, BatchMode, Family, Key, OpenOptions, Props, calc, odf_common, open_bytes_with,
    props, rtf,
};

#[path = "unified/mod.rs"]
mod unified;

fn options(len: usize) -> OpenOptions {
    let options = OpenOptions::new().max_input_bytes(unified::MAX_INPUT as u64);
    match len % 4 {
        0 => options.ooxml_limits(
            litchi::opc::SourceLimits::builder()
                .max_members(24)
                .unwrap()
                .max_parts(24)
                .unwrap()
                .max_relationship_parts(12)
                .unwrap()
                .max_depth(24)
                .unwrap()
                .max_xml_attribute_bytes(512)
                .unwrap()
                .max_relationship_target_bytes(256)
                .unwrap()
                .build()
                .unwrap(),
        ),
        1 => options.rtf_options(
            rtf::OpenOptions::new().source_limits(
                rtf::SourceLimits::builder()
                    .max_events(256)
                    .unwrap()
                    .build()
                    .unwrap(),
            ),
        ),
        2 => options
            .odf_options(odf_common::OpenOptions::new().xml_limits(
                odf_common::XmlStreamLimits::new(64 << 10, 24, 256, 64, 4096).unwrap(),
            )),
        _ => options.max_input_bytes(len as u64),
    }
}

fuzz_target!(|data: &[u8]| {
    if data.len() > unified::MAX_INPUT {
        return;
    }
    let options = options(data.len());
    let Ok(file) = open_bytes_with(data, &options) else {
        return;
    };
    black_box(unified::read(&file));
    if file.family() == Some(Family::Workbook) {
        let calc = calc::Options::new()
            .recalculate(true)
            .max_cells(64)
            .max_depth(8);
        black_box(file.evaluate("/sheet[1]/A1", &calc).is_ok());
    }
    let mut item = BatchItem::new("set");
    item.path = Some("/metadata".into());
    item.props = Some(Props::from_props(props! { Key::wire("title") => "Fuzz" }).unwrap());
    if let Ok(commit) = file.batch(&[item], BatchMode::Atomic) {
        if let Ok(output) = commit.file().to_bytes() {
            black_box(open_bytes_with(output, &options).is_ok());
        }
    }
});
