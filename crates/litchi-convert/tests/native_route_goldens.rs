//! The ten native conversion pairs must keep producing the same bytes when
//! the routing around them changes.
//!
//! Every source fixture of a pair under `test-data/microsoft-office/` is
//! converted with the default options; the output length and its 64-bit
//! FNV-1a digest (or the error) are compared with
//! `tests/goldens/native_route_hashes.tsv`. A converter change that is meant
//! to change the output re-records the table with
//! `LITCHI_RECORD_ROUTE_GOLDENS=1 cargo test -p litchi-convert --all-features
//! --test native_route_goldens`; review the diff of the table before
//! committing it.

mod common;

use std::collections::BTreeMap;
use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use litchi_convert::{FileFormat, Options, convert, is_supported};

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

fn table_path() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/goldens/native_route_hashes.tsv")
}

fn folder(format: FileFormat) -> &'static str {
    match format {
        FileFormat::Doc | FileFormat::Docx => "word",
        FileFormat::Xls | FileFormat::Xlsx | FileFormat::Xlsb => "excel",
        _ => "powerpoint",
    }
}

/// Every fixture stored with the canonical extension of `format`, sorted.
fn sources(format: FileFormat) -> Vec<(String, PathBuf)> {
    let directory = common::corpus_root().join(folder(format));
    let extension = common::extension(format);
    let mut sources: Vec<(String, PathBuf)> = std::fs::read_dir(&directory)
        .unwrap_or_else(|error| panic!("{}: {error}", directory.display()))
        .filter_map(|entry| {
            let path = entry.ok()?.path();
            let matches = path
                .extension()
                .and_then(|value| value.to_str())
                .is_some_and(|value| value.eq_ignore_ascii_case(extension));
            if !matches {
                return None;
            }
            Some((path.file_stem()?.to_str()?.to_owned(), path))
        })
        .collect();
    sources.sort();
    sources
}

fn fnv1a(bytes: &[u8]) -> u64 {
    bytes.iter().fold(0xcbf2_9ce4_8422_2325, |hash, byte| {
        (hash ^ u64::from(*byte)).wrapping_mul(0x0000_0100_0000_01b3)
    })
}

/// The outcome of one conversion: `<length>\t<digest>` or `error\t<error>`.
fn outcome(input: &[u8], target: FileFormat) -> String {
    match convert(input, target, &Options::new()) {
        Ok(converted) => format!(
            "{}\t{:016x}",
            converted.output.len(),
            fnv1a(&converted.output)
        ),
        Err(error) => format!("error\t{}", error.to_string().replace(['\t', '\n'], " ")),
    }
}

fn key(from: FileFormat, to: FileFormat, stem: &str) -> String {
    format!(
        "{}\t{}\t{stem}",
        common::extension(from),
        common::extension(to)
    )
}

fn recorded() -> BTreeMap<String, String> {
    let text = std::fs::read_to_string(table_path()).unwrap_or_default();
    text.lines()
        .filter(|line| !line.is_empty() && !line.starts_with('#'))
        .map(|line| {
            let mut fields = line.splitn(4, '\t');
            let from = fields.next().unwrap_or_default();
            let to = fields.next().unwrap_or_default();
            let stem = fields.next().unwrap_or_default();
            let value = fields.next().unwrap_or_default();
            (format!("{from}\t{to}\t{stem}"), value.to_owned())
        })
        .collect()
}

#[test]
fn native_pairs_keep_their_output_bytes() {
    let recording = std::env::var_os("LITCHI_RECORD_ROUTE_GOLDENS").is_some();
    if recording {
        let all = PAIRS.iter().all(|(from, to)| is_supported(*from, *to));
        assert!(all, "record the table with every family feature enabled");
    }
    let expected = recorded();
    let mut observed = BTreeMap::new();
    for (from, to) in PAIRS {
        if !is_supported(from, to) {
            continue;
        }
        for (stem, path) in sources(from) {
            let value = outcome(&common::read(&path), to);
            observed.insert(key(from, to, &stem), value);
        }
    }
    if recording {
        let mut table =
            String::from("# from\tto\tfixture stem\toutput length\tFNV-1a 64 digest (or error)\n");
        for (key, value) in &observed {
            writeln!(table, "{key}\t{value}").unwrap();
        }
        std::fs::create_dir_all(table_path().parent().unwrap()).unwrap();
        std::fs::write(table_path(), table).unwrap();
        return;
    }
    let mut mismatches = Vec::new();
    for (key, value) in &observed {
        match expected.get(key) {
            Some(golden) if golden == value => {},
            Some(golden) => mismatches.push(format!("{key}: {golden} -> {value}")),
            None => mismatches.push(format!("{key}: not recorded -> {value}")),
        }
    }
    assert!(
        mismatches.is_empty(),
        "{} native conversions changed:\n{}",
        mismatches.len(),
        mismatches.join("\n")
    );
    // Every recorded entry of an enabled pair must still have its fixture.
    for (from, to) in PAIRS {
        if !is_supported(from, to) {
            continue;
        }
        let prefix = format!("{}\t{}\t", common::extension(from), common::extension(to));
        for key in expected.keys().filter(|key| key.starts_with(&prefix)) {
            assert!(observed.contains_key(key), "fixture missing: {key}");
        }
    }
}
