//! Differential coverage of the DOC read projection. Expected hashes come
//! from the original reader. Length prefixes distinguish adjacent runs.
#![cfg(all(feature = "doc", feature = "markdown"))]

use litchi_ops::{markdown::ToMarkdown, open_bytes};
use sha2::{Digest, Sha256};
use std::path::Path;

mod fixtures;

fn record(hash: &mut Sha256, text: &str) {
    hash.update((text.len() as u64).to_le_bytes());
    hash.update(text);
}

fn projection(bytes: Vec<u8>, formatting: &mut Sha256) -> String {
    let mut hash = Sha256::new();
    if let Ok(package) = litchi_doc::Package::from_bytes(&bytes)
        && let Ok(paragraphs) = package.document().paragraphs()
    {
        for paragraph in paragraphs {
            let runs = paragraph.runs().unwrap();
            hash.update((runs.len() as u64).to_le_bytes());
            for run in runs {
                record(&mut hash, run.text().unwrap());
            }
        }
    }
    let result = open_bytes(bytes).and_then(|file| {
        for content in [file.text(), file.to_markdown()] {
            match content {
                Ok(s) => record(&mut hash, &s),
                Err(e) => record(&mut hash, &format!("error {:?}", e.code())),
            }
        }
        for item in file.query("r")? {
            let node = item?;
            let path = node.positional_path().to_string();
            record(&mut hash, &path);
            // Check the complete ordered format separately so the original
            // per-file text, address and property digests stay comparable.
            record(formatting, &path);
            for property in node.view().format()? {
                let value = property.to_string();
                record(formatting, property.key());
                record(formatting, &value);
                if !matches!(
                    property.key(),
                    "rtl"
                        | "vertAlign"
                        | "direction"
                        | "bold.cs"
                        | "italic.cs"
                        | "size.cs"
                        | "font.latin"
                        | "font.ea"
                        | "font.cs"
                        | "noproof"
                        | "kern"
                        | "position"
                        | "fill"
                        | "font.ascii"
                        | "font.hAnsi"
                        | "font.hint"
                        | "lang.latin"
                        | "lang.ea"
                        | "lang.cs"
                        | "scale"
                        | "underline.color"
                        | "bdr"
                        | "em"
                        | "snapToGrid"
                        | "shading"
                        | "shading.val"
                        | "shading.fill"
                        | "shading.color"
                ) {
                    record(&mut hash, property.key());
                    record(&mut hash, &value);
                }
            }
            record(&mut hash, &node.view().text()?.unwrap_or_default());
        }
        Ok(())
    });
    if let Err(error) = result {
        record(&mut hash, &format!("error {:?}", error.code()));
    }
    hex_digest(hash)
}

fn hex_digest(hash: Sha256) -> String {
    use std::fmt::Write as _;
    let mut result = String::with_capacity(64);
    for byte in hash.finalize() {
        write!(result, "{byte:02x}").unwrap();
    }
    result
}

fn golden(formatting: &mut Sha256) -> String {
    let mut output = String::new();
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    for path in include_str!("tracked.cases").lines() {
        let bytes = std::fs::read(root.join(path)).unwrap();
        record(formatting, path);
        output.push_str(&format!("{path}\t{}\n", projection(bytes, formatting)));
    }
    for (group, rows) in fixtures::MATRICES {
        for row in rows.lines() {
            let (name, bytes) = fixtures::case(row);
            record(formatting, group);
            record(formatting, name);
            output.push_str(&format!(
                "{group}/{name}\t{}\n",
                projection(bytes, formatting)
            ));
        }
    }
    output
}

#[test]
fn run_addresses_text_and_markdown() {
    let mut formatting = Sha256::new();
    let observed = golden(&mut formatting);
    assert_eq!(
        hex_digest(formatting),
        "146611d0e6858a6e0ac3163dce3ee25cf29f867c7e7dfd1bca32caa7ac374cbc"
    );
    let expected = include_str!("projection.tsv");
    let differences: Vec<_> = observed
        .lines()
        .zip(expected.lines())
        .filter(|(actual, want)| {
            // The optional third column is the equation-enabled baseline.
            // Embedded MTEF can render as LaTeX only in that configuration.
            let (path, hashes) = want.split_once('\t').unwrap();
            let expected = match hashes.split_once('\t') {
                Some((plain, math)) => {
                    if cfg!(feature = "equation") {
                        math
                    } else {
                        plain
                    }
                },
                None => hashes,
            };
            actual.split_once('\t') != Some((path, expected))
        })
        .map(|(line, _)| line.split_once('\t').unwrap().0)
        .collect();
    assert_eq!(observed.lines().count(), expected.lines().count());
    assert!(
        differences.is_empty(),
        "{} changed inputs, starting with {:?}",
        differences.len(),
        &differences[..differences.len().min(10)]
    );
}

mod compatibility;

#[test]
fn masked_underline_writes_cannot_publish_a_false_success() {
    use litchi_ops::{Code, Key, props};

    let run = "/body/p[1]/r[1]";
    let second = "/body/p[2]/r[1]";
    for (group, name, path, value) in [
        ("switches", "order00-char00-133", run, "double"),
        ("switches", "order00-layer15-063", run, "words"),
        ("families", "underline-switch-1-1", run, "double"),
        ("resets", "reset-0-3-0", "/body/p[1]", "double"),
        ("tables", "pc-offset-9-0", second, "double"),
        ("switches", "switch-2-0-0", run, "single"),
        ("resets", "reset-3-0-2", run, "none"),
        ("tables", "pc-offset-9-0", second, "single"),
    ] {
        let (_, cases) = fixtures::MATRICES
            .iter()
            .find(|(key, _)| *key == group)
            .unwrap();
        let row = cases
            .lines()
            .find(|line| line.split_once('\t').unwrap().0 == name)
            .unwrap();
        let (_, bytes) = fixtures::case(row);
        let file = open_bytes(bytes.clone()).unwrap();
        let error = file
            .set(path, props! {Key::wire("underline")=>value})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{name} {value}");
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}
