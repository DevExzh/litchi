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

fn projection(bytes: Vec<u8>, include_format: bool) -> String {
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
            if include_format || path.contains("/tc[") {
                // Include the properties common to the original DOC view.
                // Named proofing languages and spacing are separate extensions.
                for property in node.view().format()? {
                    let key = property.key();
                    if !key.starts_with("lang.") && key != "charSpacing" {
                        record(&mut hash, key);
                        record(&mut hash, &property.to_string());
                    }
                }
            }
            record(&mut hash, &node.view().text()?.unwrap_or_default());
        }
        Ok(())
    });
    if let Err(error) = result {
        record(&mut hash, &format!("error {:?}", error.code()));
    }
    use std::fmt::Write as _;
    let mut result = String::with_capacity(64);
    for byte in hash.finalize() {
        write!(result, "{byte:02x}").unwrap();
    }
    result
}

fn golden() -> String {
    let mut output = String::new();
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    for path in include_str!("tracked.cases").lines() {
        let bytes = std::fs::read(root.join(path)).unwrap();
        output.push_str(&format!("{path}\t{}\n", projection(bytes, false)));
    }
    for (group, rows) in fixtures::MATRICES {
        for row in rows.lines() {
            let (name, bytes) = fixtures::case(row);
            output.push_str(&format!(
                "{group}/{name}\t{}\n",
                projection(bytes, *group == "resets")
            ));
        }
    }
    output
}

#[test]
fn run_addresses_text_and_markdown() {
    let observed = golden();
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

mod edits;
mod scope;

#[path = "../support/doc_operands.rs"]
mod operands;

mod verification;

mod writer;

mod boolean;
mod boundaries;
