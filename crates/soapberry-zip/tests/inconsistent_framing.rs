//! Local headers, central records, data descriptors, ZIP64 fields and the
//! end-of-central-directory record that disagree with one another. Each test
//! writes a small archive by hand with one disagreement and pins the reader's
//! answer for both the borrowed and the positional reader.

#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    reason = "focused reader tests use panic-on-failure assertions"
)]

use soapberry_zip::office::{ArchiveLimits, ArchiveReader, IndexedArchive};
use soapberry_zip::{Error, ErrorKind, LimitResource, crc32};
use std::io::Write as _;

#[derive(Clone)]
struct Entry {
    name: &'static str,
    method: u16,
    crc: u32,
    compressed: u64,
    expanded: u64,
    payload: Vec<u8>,
}

fn stored(name: &'static str, data: &[u8]) -> Entry {
    Entry {
        name,
        method: 0,
        crc: crc32(data),
        compressed: data.len() as u64,
        expanded: data.len() as u64,
        payload: data.to_vec(),
    }
}

fn deflated(name: &'static str, data: &[u8]) -> Entry {
    let mut encoder =
        flate2::write::DeflateEncoder::new(Vec::new(), flate2::Compression::default());
    encoder.write_all(data).unwrap();
    let payload = encoder.finish().unwrap();
    Entry {
        name,
        method: 8,
        crc: crc32(data),
        compressed: payload.len() as u64,
        expanded: data.len() as u64,
        payload,
    }
}

/// Fields written to one header; `None` sizes are written as the ZIP64
/// marker with no extra field.
#[derive(Clone)]
struct Header {
    name: Vec<u8>,
    flags: u16,
    method: u16,
    crc: u32,
    compressed: u32,
    expanded: u32,
    offset: u32,
    extra: Vec<u8>,
}

impl Header {
    fn of(entry: &Entry) -> Self {
        Self {
            name: entry.name.as_bytes().to_vec(),
            flags: 0,
            method: entry.method,
            crc: entry.crc,
            compressed: entry.compressed as u32,
            expanded: entry.expanded as u32,
            offset: 0,
            extra: Vec::new(),
        }
    }

    fn local(&self, out: &mut Vec<u8>) {
        out.extend_from_slice(&0x0403_4b50u32.to_le_bytes());
        out.extend_from_slice(&45u16.to_le_bytes());
        out.extend_from_slice(&self.flags.to_le_bytes());
        out.extend_from_slice(&self.method.to_le_bytes());
        out.extend_from_slice(&[0; 4]);
        out.extend_from_slice(&self.crc.to_le_bytes());
        out.extend_from_slice(&self.compressed.to_le_bytes());
        out.extend_from_slice(&self.expanded.to_le_bytes());
        out.extend_from_slice(&(self.name.len() as u16).to_le_bytes());
        out.extend_from_slice(&(self.extra.len() as u16).to_le_bytes());
        out.extend_from_slice(&self.name);
        out.extend_from_slice(&self.extra);
    }

    fn central(&self, out: &mut Vec<u8>) {
        out.extend_from_slice(&0x0201_4b50u32.to_le_bytes());
        out.extend_from_slice(&45u16.to_le_bytes());
        out.extend_from_slice(&45u16.to_le_bytes());
        out.extend_from_slice(&self.flags.to_le_bytes());
        out.extend_from_slice(&self.method.to_le_bytes());
        out.extend_from_slice(&[0; 4]);
        out.extend_from_slice(&self.crc.to_le_bytes());
        out.extend_from_slice(&self.compressed.to_le_bytes());
        out.extend_from_slice(&self.expanded.to_le_bytes());
        out.extend_from_slice(&(self.name.len() as u16).to_le_bytes());
        out.extend_from_slice(&(self.extra.len() as u16).to_le_bytes());
        // Comment length, disk, internal and external attributes.
        out.extend_from_slice(&[0; 10]);
        out.extend_from_slice(&self.offset.to_le_bytes());
        out.extend_from_slice(&self.name);
        out.extend_from_slice(&self.extra);
    }
}

type Members = Vec<(Entry, Written)>;
type Edit = dyn Fn(&mut Members);
type Check = dyn Fn(&ErrorKind) -> bool;

/// One member as written: the local header, what follows the payload and
/// the central record.
struct Written {
    local: Header,
    trailer: Vec<u8>,
    central: Header,
}

fn archive(members: &[(Entry, Written)], count_delta: i32, offset_delta: i32) -> Vec<u8> {
    let mut out = Vec::new();
    let mut centrals = Vec::new();
    for (entry, written) in members {
        let offset = out.len() as u32;
        written.local.local(&mut out);
        out.extend_from_slice(&entry.payload);
        out.extend_from_slice(&written.trailer);
        let mut central = written.central.clone();
        central.offset = central.offset.wrapping_add(offset);
        centrals.push(central);
    }
    let directory = out.len() as u32;
    for central in &centrals {
        central.central(&mut out);
    }
    let size = out.len() as u32 - directory;
    let count = (centrals.len() as i32 + count_delta) as u16;
    out.extend_from_slice(&0x0605_4b50u32.to_le_bytes());
    out.extend_from_slice(&[0; 4]);
    out.extend_from_slice(&count.to_le_bytes());
    out.extend_from_slice(&count.to_le_bytes());
    out.extend_from_slice(&size.to_le_bytes());
    out.extend_from_slice(&directory.wrapping_add_signed(offset_delta).to_le_bytes());
    out.extend_from_slice(&[0; 2]);
    out
}

fn plain(entry: Entry) -> (Entry, Written) {
    let header = Header::of(&entry);
    (
        entry,
        Written {
            local: header.clone(),
            trailer: Vec::new(),
            central: header,
        },
    )
}

fn pair() -> Vec<(Entry, Written)> {
    vec![
        plain(stored("a.xml", b"alpha alpha alpha")),
        plain(deflated("b.xml", &b"bravo ".repeat(40))),
    ]
}

/// Opens with both readers and reads every member with each.
fn read_all(bytes: &[u8], limits: ArchiveLimits) -> [Result<Vec<Vec<u8>>, Error>; 2] {
    let borrowed = ArchiveReader::new(bytes, limits).and_then(|reader| {
        let names: Vec<String> = reader.file_names().map(str::to_owned).collect();
        names.iter().map(|name| reader.read(name)).collect()
    });
    let positional =
        IndexedArchive::from_reader(bytes, bytes.len() as u64, limits).and_then(|archive| {
            let names: Vec<String> = archive.file_names().map(str::to_owned).collect();
            names.iter().map(|name| archive.read(name)).collect()
        });
    [borrowed, positional]
}

fn edited(edit: impl Fn(&mut Vec<(Entry, Written)>)) -> Vec<u8> {
    let mut members = pair();
    edit(&mut members);
    archive(&members, 0, 0)
}

fn expected() -> Vec<Vec<u8>> {
    vec![b"alpha alpha alpha".to_vec(), b"bravo ".repeat(40)]
}

/// Both readers fail with the same error kind.
fn both_fail(bytes: &[u8], limits: ArchiveLimits, check: impl Fn(&ErrorKind) -> bool) {
    for (reader, result) in ["borrowed", "positional"]
        .into_iter()
        .zip(read_all(bytes, limits))
    {
        match result {
            Err(error) if check(error.kind()) => {},
            other => panic!(
                "{reader} reader: unexpected {:?}",
                other.map_err(|e| e.to_string())
            ),
        }
    }
}

fn input(msg: &str) -> impl Fn(&ErrorKind) -> bool + '_ {
    move |kind| matches!(kind, ErrorKind::InvalidInput { msg: actual } if actual.contains(msg))
}

fn strict(bytes: &[u8], name: &str) -> Result<Option<usize>, Error> {
    let reader = ArchiveReader::new(bytes, ArchiveLimits::default())?;
    reader
        .read_stored_borrowed(name)
        .map(|payload| payload.map(<[u8]>::len))
}

#[test]
fn ordinary_reads_follow_the_central_record_over_local_disagreements() {
    let cases: [(&Edit, &Check); 4] = [
        (
            &|m| m[0].1.local.name = b"c.xml".to_vec(),
            &input("stored local and central names differ"),
        ),
        (&|m| m[0].1.local.compressed += 1, &|k| {
            matches!(
                k,
                ErrorKind::InvalidSize {
                    expected: 17,
                    actual: 18
                }
            )
        }),
        (&|m| m[0].1.local.expanded += 1, &|k| {
            matches!(k, ErrorKind::InvalidSize { .. })
        }),
        (
            &|m| m[0].1.local.method = 8,
            &input("stored local and central compression methods differ"),
        ),
    ];
    for (edit, refusal) in cases {
        let bytes = edited(edit);
        for result in read_all(&bytes, ArchiveLimits::default()) {
            assert_eq!(result.unwrap(), expected());
        }
        // Borrowed access proves the local header before lending the bytes.
        let error = strict(&bytes, "a.xml").unwrap_err();
        assert!(refusal(error.kind()), "{error}");
    }
}

#[test]
fn payload_disagreements_keep_their_kind_on_both_readers() {
    let size = |expected: u64, actual: u64| move |kind: &ErrorKind| matches!(kind, ErrorKind::InvalidSize { expected: e, actual: a } if *e == expected && *a == actual);
    both_fail(
        &edited(|m| m[0].1.central.compressed -= 1),
        ArchiveLimits::default(),
        size(17, 16),
    );
    both_fail(
        &edited(|m| m[1].1.central.expanded += 1),
        ArchiveLimits::default(),
        size(241, 240),
    );
    // A deflated payload read as stored yields its compressed length.
    let compressed = pair()[1].0.compressed;
    both_fail(
        &edited(|m| m[1].1.central.method = 0),
        ArchiveLimits::default(),
        size(240, compressed),
    );
    both_fail(
        &edited(|m| {
            m[0].1.central.crc ^= 1;
            m[0].1.local.crc ^= 1;
        }),
        ArchiveLimits::default(),
        |kind| matches!(kind, ErrorKind::InvalidChecksum { .. }),
    );
    // Descriptor sizes one larger than the payload the central record frames.
    let descriptor = edited(|m| {
        let entry = m[0].0.clone();
        let written = &mut m[0].1;
        written.local.flags = 8;
        written.central.flags = 8;
        written.local.crc = 0;
        written.local.compressed = 0;
        written.local.expanded = 0;
        written.trailer = [
            0x0807_4b50,
            entry.crc,
            entry.compressed as u32 + 1,
            entry.expanded as u32 + 1,
        ]
        .iter()
        .flat_map(|value: &u32| value.to_le_bytes())
        .collect();
    });
    both_fail(&descriptor, ArchiveLimits::default(), size(17, 18));
}

#[test]
fn an_unknown_compression_method_is_reported_by_number() {
    let bytes = edited(|m| {
        m[1].1.central.method = 99;
        m[1].1.local.method = 99;
    });
    both_fail(&bytes, ArchiveLimits::default(), |kind| {
        matches!(kind, ErrorKind::UnsupportedCompressionMethod(99))
    });
}

#[test]
fn a_central_offset_that_misses_the_local_header_is_refused() {
    let shifted = edited(|m| m[1].1.central.offset = 1);
    let mut wide = vec![1, 0, 8, 0];
    wide.extend_from_slice(&(1u64 << 40).to_le_bytes());
    let past_end = edited(|m| {
        m[1].1.central.offset = u32::MAX;
        m[1].1.central.extra = wide.clone();
    });
    for bytes in [shifted, past_end] {
        both_fail(&bytes, ArchiveLimits::default(), |kind| {
            matches!(
                kind,
                ErrorKind::InvalidSignature {
                    expected: 0x0403_4b50,
                    ..
                }
            )
        });
    }
}

#[test]
fn malformed_zip64_extra_fields_are_refused_while_indexing() {
    let extra = |values: &[u64], declared: u16| {
        let mut out = Vec::new();
        for value in values {
            out.extend_from_slice(&[1, 0]);
            out.extend_from_slice(&declared.to_le_bytes());
            out.extend_from_slice(&value.to_le_bytes()[..usize::from(declared)]);
        }
        out
    };
    let cases: [(Vec<u8>, &dyn Fn(&ErrorKind) -> bool); 4] = [
        (
            Vec::new(),
            &input("central header is missing its required ZIP64 extra field"),
        ),
        (
            extra(&[17], 4),
            &input("central header ZIP64 extra field is truncated"),
        ),
        (
            extra(&[17, 18], 8),
            &input("central header contains duplicate ZIP64 extra fields"),
        ),
        (
            extra(&[u64::MAX - 1], 8),
            &|kind| matches!(kind, ErrorKind::LimitExceeded { resource: LimitResource::EntrySize, actual, .. } if *actual == u64::MAX - 1),
        ),
    ];
    for (field, check) in cases {
        let bytes = edited(|m| {
            m[0].1.central.expanded = u32::MAX;
            m[0].1.central.extra = field.clone();
        });
        both_fail(&bytes, ArchiveLimits::default(), check);
    }
}

#[test]
fn an_end_record_that_disagrees_with_the_directory_is_refused() {
    both_fail(
        &archive(&pair(), -1, 0),
        ArchiveLimits::default(),
        input("more records than EOCD declares"),
    );
    both_fail(
        &archive(&pair(), 1, 0),
        ArchiveLimits::default(),
        input("EOCD entry count exceeds declared central-directory capacity"),
    );
    both_fail(&archive(&pair(), 0, 2), ArchiveLimits::default(), |kind| {
        matches!(kind, ErrorKind::InvalidEndOfCentralDirectory)
    });
}

#[test]
fn duplicate_names_are_refused_whether_or_not_they_share_a_header() {
    let shared = edited(|m| {
        m[1].1.central = Header {
            offset: 0u32.wrapping_sub(30 + 5 + 17),
            ..Header::of(&m[0].0)
        };
    });
    let copied = edited(|m| {
        m[1].1.central.name = b"a.xml".to_vec();
        m[1].1.local.name = b"a.xml".to_vec();
    });
    for bytes in [shared, copied] {
        both_fail(
            &bytes,
            ArchiveLimits::default(),
            input("duplicate normalized file names: a.xml"),
        );
    }
}

#[test]
fn shared_and_nested_spans_stay_within_the_declared_totals() {
    // Two names framing the same local header and payload.
    let shared = edited(|m| {
        m[1].1.central = Header {
            name: b"c.xml".to_vec(),
            offset: 0u32.wrapping_sub(30 + 5 + 17),
            ..Header::of(&m[0].0)
        };
    });
    // A member whose payload holds a complete second member.
    let mut nested = vec![
        plain(stored("outer.bin", &[])),
        plain(stored("inner.xml", b"inner")),
    ];
    let mut copy = Vec::new();
    Header::of(&nested[1].0).local(&mut copy);
    copy.extend_from_slice(b"inner");
    nested[0] = plain(stored("outer.bin", &copy));
    nested[1].1.central.offset = 0u32.wrapping_sub(copy.len() as u32);
    let nested = archive(&nested, 0, 0);
    for (bytes, total) in [(shared, 34), (nested, 44 + 5)] {
        let exact = ArchiveLimits {
            max_total_size: total,
            ..ArchiveLimits::default()
        };
        for result in read_all(&bytes, exact) {
            let members = result.unwrap();
            assert_eq!(members.iter().map(|m| m.len() as u64).sum::<u64>(), total);
        }
        // Each framing is charged in full, so sharing bytes cannot multiply
        // the expanded output past the limit.
        let under = ArchiveLimits {
            max_total_size: total - 1,
            ..exact
        };
        both_fail(&bytes, under, |kind| {
            matches!(
                kind,
                ErrorKind::LimitExceeded {
                    resource: LimitResource::TotalSize,
                    ..
                }
            )
        });
        let reader = ArchiveReader::new(&bytes, exact).unwrap();
        let names: Vec<String> = reader.file_names().map(str::to_owned).collect();
        assert!(
            names
                .iter()
                .all(|name| reader.read_stored_borrowed(name).is_err())
        );
    }
}
