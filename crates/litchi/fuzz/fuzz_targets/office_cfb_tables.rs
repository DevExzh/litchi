#![no_main]

//! Word, Excel and PowerPoint compound files whose allocation tables,
//! directory links, stream sizes and header disagree, opened, read, published
//! and converted through the facade and read by each format's package reader.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;
#[path = "../../../litchi-cfb/fuzz/fuzz_targets/structure/cfb.rs"]
mod cfb;
#[path = "structure/contract.rs"]
mod contract;

use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use litchi::{
    FileFormat, OpenOptions,
    cfb::{OleFile, OleFileLimits, OleWriter},
};
use std::io::Cursor;

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

const SAMPLES: &[(FileFormat, FileFormat, &[u8])] = &[
    (
        FileFormat::Doc,
        FileFormat::Docx,
        include_bytes!("../../../../test-data/ole/doc/empty.doc"),
    ),
    (
        FileFormat::Xls,
        FileFormat::Xlsx,
        include_bytes!("../../../../test-data/ole/xls/Simple.xls"),
    ),
    (
        FileFormat::Ppt,
        FileFormat::Pptx,
        include_bytes!("../../../../test-data/ole/ppt/empty.ppt"),
    ),
];

/// Rewrites `source` with the chosen sector size and extra padding streams.
fn rewrite(source: &[u8], sector_size: usize, padding: usize) -> Vec<u8> {
    let mut source = OleFile::open(Cursor::new(source), OleFileLimits::default()).unwrap();
    let mut writer = OleWriter::with_sector_size(sector_size).unwrap();
    for path in source.list_streams() {
        let path: Vec<_> = path.iter().map(String::as_str).collect();
        writer
            .create_stream_owned(&path, source.open_stream(&path).unwrap())
            .unwrap();
    }
    for i in 0..padding {
        writer
            .create_stream(&[&format!("Pad{i}")], &vec![b'p'; 300 + 700 * (i % 9)])
            .unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let (Ok(&(format, sibling, source)), Ok(large), Ok(padding)) = (
        u.choose(SAMPLES),
        u.arbitrary::<bool>(),
        u.int_in_range(0..=24usize),
    ) else {
        return;
    };
    let Ok(defects) = cfb::defects(&mut u, 3) else {
        return;
    };
    let original = rewrite(source, if large { 4096 } else { 512 }, padding);
    let mut compound = cfb::Compound::parse(original.clone()).unwrap();
    for defect in &defects {
        compound.apply(*defect);
    }
    let bytes = compound.encode();
    let bound = (64 << 20) + 64 * bytes.len();
    budget::within(bound, "compound tables", || {
        let size = bytes.len() as u64;
        let options = OpenOptions::new().max_input_bytes(size.max(1));
        let opened = contract::facade(&bytes, &options, sibling);
        if defects.is_empty() {
            assert!(opened, "consistent {format:?} compound file refused");
        }
        let _ = contract::format_reader(&bytes, format);
    });
});
