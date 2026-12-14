//! Compatibility of character and paragraph assignments, independently of how an
//! application displays the stored formatting. Each digest includes the
//! target, inputs, decision and complete output bytes or error kind.

use super::{Sha256, fixtures, open_bytes, record};
use litchi_core::Position;
use litchi_doc::Package;
use litchi_doc::body_text::{CharacterProperty, Story, TextTarget};
use litchi_ops::{Key, Props};
use sha2::Digest as _;
use std::fmt::Write as _;

fn append_digest(output: &mut String, hash: Sha256) {
    for byte in hash.finalize() {
        write!(output, "{byte:02x}").unwrap();
    }
    output.push('\n');
}

// Each tab-separated row selects zero-based fixture indices and lists
// independent assignments. A plus joins two properties of the same set.
fn run_assignments() -> String {
    let mut output = String::new();
    for row in include_str!("assignments.cases").lines() {
        let mut fields = row.split('\t');
        let group = fields.next().unwrap();
        let indices = fields.next().unwrap();
        let (_, inputs) = fixtures::MATRICES
            .iter()
            .find(|(key, _)| group == *key)
            .unwrap();
        let inputs: Vec<_> = inputs.lines().collect();
        let mut hash = Sha256::new();
        for interval in indices.split(',') {
            let (first, last) = interval.split_once('-').unwrap_or((interval, interval));
            let span = first.parse::<usize>().unwrap()..=last.parse::<usize>().unwrap();
            for &input in &inputs[span] {
                let (name, source) = fixtures::case(input);
                record(&mut hash, name);
                let opened = open_bytes(source.clone());
                for setting in fields.clone() {
                    record(&mut hash, setting);
                    let mut parts = setting.splitn(3, ' ');
                    let address = parts.next().unwrap();
                    let key = parts.next().unwrap();
                    let value = parts.next().unwrap();
                    let props = if let Some((key_a, key_b)) = key.split_once('+') {
                        let (a, b) = value.split_once('+').unwrap();
                        Props::new()
                            .with(Key::wire(key_a), a)
                            .with(Key::wire(key_b), b)
                    } else {
                        Props::new().with(Key::wire(key), value)
                    };
                    let file = match &opened {
                        Ok(file) => file,
                        Err(e) => {
                            record(&mut hash, &format!("open {:?}", e.code()));
                            continue;
                        },
                    };
                    let mut check = |outcome: litchi_ops::Result<Vec<u8>>| match outcome {
                        Ok(bytes) => {
                            hash.update([u8::from(bytes != source)]);
                            hash.update(Sha256::digest(bytes));
                        },
                        Err(e) => record(&mut hash, &format!("set {:?}", e.code())),
                    };
                    check(file.set(address, props.clone()).and_then(|f| f.to_bytes()));
                    if group == "paragraphs" {
                        let first = key.split('+').next().unwrap();
                        let clear =
                            Props::new().with(Key::wire(first), litchi_ops::PropValue::Null);
                        check(file.set(address, clear).and_then(|f| f.to_bytes()));
                        for coalesce in [false, true] {
                            let transaction = file.edit(|edit| {
                                edit.set(address, props.clone())?;
                                if coalesce {
                                    edit.set(
                                        address,
                                        Props::new().with(Key::wire("italic"), false),
                                    )?;
                                }
                                Ok::<_, litchi_ops::Error>(())
                            });
                            check(transaction.and_then(|edit| edit.file().to_bytes()));
                        }
                    }
                }
            }
        }
        write!(output, "{group}\t{indices}\t").unwrap();
        append_digest(&mut output, hash);
    }
    output
}

fn story_assignments() -> String {
    let mut output = String::new();
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    for path in include_str!("tracked.cases").lines() {
        let source = std::fs::read(root.join(path)).unwrap();
        let Ok(package) = Package::from_bytes(&source) else {
            continue;
        };
        let mut hash = Sha256::new();
        for story in Story::ALL {
            for index in 0..3 {
                let target = TextTarget::StoryParagraph {
                    story,
                    position: Position::new(index),
                };
                for key in [
                    CharacterProperty::Underline,
                    CharacterProperty::Bold,
                    CharacterProperty::Italic,
                ] {
                    record(&mut hash, &format!("{target:?} {key:?}"));
                    let outcome = package.edit().and_then(|mut edit| {
                        edit.set_character_property(target, key, true)?;
                        edit.commit()
                    });
                    match outcome {
                        Ok(commit) => {
                            record(&mut hash, &format!("{:?}", commit.diagnostics()));
                            hash.update(Sha256::digest(commit.into_package().to_bytes().unwrap()));
                        },
                        Err(error) => record(&mut hash, &format!("{error:?}")),
                    }
                }
            }
        }
        write!(output, "{path}\t").unwrap();
        append_digest(&mut output, hash);
    }
    output
}

#[test]
fn run_edit_decisions_and_bytes() {
    assert_eq!(run_assignments(), include_str!("assignments.tsv"));
}

#[test]
fn boolean_setter_decisions_and_bytes_across_stories() {
    assert_eq!(story_assignments(), include_str!("stories.tsv"));
}
