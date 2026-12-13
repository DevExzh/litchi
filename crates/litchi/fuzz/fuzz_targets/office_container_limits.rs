#![no_main]

mod generated;

use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use litchi::{
    FileFormat,
    cfb::{OleError, OleFile, OleFileLimits, OleWriter, consts::DIRENTRY_SIZE},
};
use soapberry_zip::{
    ErrorKind, LimitResource,
    office::{ArchiveLimits, ArchiveReader, StreamingArchiveWriter},
};
use std::io::Cursor;

fn zip_package(source: &[u8], padding: usize, deflate: bool) -> Vec<u8> {
    let source = ArchiveReader::new(source, ArchiveLimits::default()).unwrap();
    let mut writer = StreamingArchiveWriter::new(Default::default());
    let mut expanded = 0;
    for name in source.file_names() {
        let mut data = source.read(name).unwrap();
        if name == "[Content_Types].xml" {
            // Whitespace after the root changes the expanded size without changing the catalog.
            data.resize(data.len() + padding, b' ');
        }
        expanded += data.len() as u64;
        if deflate {
            writer.write_deflated_sized(name, &data).unwrap();
        } else {
            writer.write_stored(name, &data).unwrap();
        }
    }
    let bytes = writer.finish_to_bytes().unwrap();
    let limits = ArchiveLimits {
        max_total_size: expanded,
        max_files: source.file_names().len(),
        ..ArchiveLimits::default()
    };
    let indexed = ArchiveReader::new(&bytes, limits).unwrap();
    let decoded = indexed
        .file_names()
        .map(|name| indexed.read(name).unwrap().len() as u64)
        .sum::<u64>();
    assert_eq!(decoded, expanded);
    let under = ArchiveLimits {
        max_total_size: expanded - 1,
        ..limits
    };
    let error = ArchiveReader::new(&bytes, under).unwrap_err();
    assert!(matches!(error.kind(), ErrorKind::LimitExceeded {
        resource: LimitResource::TotalSize, actual, maximum
    } if *actual == expanded && *maximum == expanded - 1));
    bytes
}

fn compound_package(source: &[u8], padding: usize, sector_size: usize) -> Vec<u8> {
    let mut source = OleFile::open(Cursor::new(source), OleFileLimits::default()).unwrap();
    let mut writer = OleWriter::with_sector_size(sector_size).unwrap();
    for path in source.list_streams() {
        let path: Vec<_> = path.iter().map(String::as_str).collect();
        writer
            .create_stream_owned(&path, source.open_stream(&path).unwrap())
            .unwrap();
    }
    let note = vec![b'x'; padding];
    writer.create_stream(&["Notes"], &note).unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    let bytes = output.into_inner();
    let opened = OleFile::open(Cursor::new(&bytes), OleFileLimits::default()).unwrap();
    assert_eq!(opened.sector_size(), sector_size);
    let directory_bytes = (opened.directory_entry_count() * DIRENTRY_SIZE) as u64;
    let limits = |size| {
        OleFileLimits::new(bytes.len() as u64)
            .unwrap()
            .with_max_directory_bytes(size)
            .unwrap()
    };
    let mut exact = OleFile::open(Cursor::new(&bytes), limits(directory_bytes)).unwrap();
    assert_eq!(exact.open_stream(&["Notes"]).unwrap(), note);
    assert!(
        matches!(OleFile::open(Cursor::new(&bytes), limits(directory_bytes - 1)),
        Err(OleError::LimitExceeded { resource: "directory bytes", observed, maximum })
        if observed == directory_bytes && maximum == directory_bytes - 1)
    );
    bytes
}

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
    (
        FileFormat::Docx,
        FileFormat::Doc,
        include_bytes!("../../../../test-data/ooxml/docx/documentProperties.docx"),
    ),
    (
        FileFormat::Xlsx,
        FileFormat::Xls,
        include_bytes!("../../../../test-data/ooxml/xlsx/SimpleNormal.xlsx"),
    ),
    (
        FileFormat::Xlsb,
        FileFormat::Xlsx,
        include_bytes!("../../../../test-data/ooxml/xlsb/Simple.xlsb"),
    ),
    (
        FileFormat::Pptx,
        FileFormat::Ppt,
        include_bytes!("../../../../test-data/ooxml/pptx/sample.pptx"),
    ),
];

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let (Ok(&(format, sibling, source)), Ok(padding), Ok(mode)) = (
        u.choose(SAMPLES),
        u.int_in_range(0..=8192usize),
        u.arbitrary::<bool>(),
    ) else {
        return;
    };
    let bytes = match format {
        FileFormat::Doc | FileFormat::Xls | FileFormat::Ppt => {
            compound_package(source, padding, if mode { 4096 } else { 512 })
        },
        _ => zip_package(source, padding, mode),
    };
    match format {
        FileFormat::Doc => drop(litchi::doc::Package::from_bytes(&bytes).unwrap()),
        FileFormat::Xls => drop(litchi::xls::Package::from_bytes(&bytes).unwrap()),
        FileFormat::Ppt => drop(litchi::ppt::Package::from_bytes(&bytes).unwrap()),
        FileFormat::Docx => drop(litchi::docx::Package::from_bytes(&bytes).unwrap()),
        FileFormat::Xlsx => drop(litchi::xlsx::Package::from_bytes(&bytes).unwrap()),
        FileFormat::Xlsb => drop(litchi::xlsb::Package::from_bytes(&bytes).unwrap()),
        FileFormat::Pptx => drop(litchi::pptx::Package::from_bytes(&bytes).unwrap()),
        _ => unreachable!(),
    }
    generated::round_trip(&bytes, format, sibling);
});
