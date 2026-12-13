//! The Boolean API is a compatibility surface. Expected package digests,
//! change counts, auxiliary flags and refusals come from the original setter.
use super::fixtures::case;
use litchi_doc::{
    Package,
    body_text::{CharacterProperty, Story},
};
use sha2::{Digest, Sha256};
use std::fmt::Write;

fn boolean_outcomes() -> String {
    let mut results = String::new();
    let templates = include_str!("writer.cases")
        .lines()
        .filter(|s| s.ends_with("\twriter"));
    for row in templates.chain(include_str!("switches.cases").lines()) {
        let (name, bytes) = case(row);
        let doc = Package::from_bytes(&bytes).unwrap();
        let target = doc.story_paragraphs(Story::Main).unwrap()[0].target();
        for property in [
            CharacterProperty::Bold,
            CharacterProperty::Italic,
            CharacterProperty::Underline,
        ] {
            for enabled in [true, false] {
                let mut edit = doc.edit().unwrap();
                write!(results, "{name}\t{property:?}\t{enabled}\t").unwrap();
                match edit
                    .set_character_property(target, property, enabled)
                    .and_then(|()| edit.commit())
                {
                    Err(error) => writeln!(results, "{error:?}").unwrap(),
                    Ok(commit) => {
                        let info = *commit.diagnostics();
                        let out = commit.into_package().to_bytes().unwrap();
                        assert_eq!(info.changed(), bytes != out);
                        write!(
                            results,
                            "{}\t{}\t{}\t",
                            info.changed(),
                            info.operation_count(),
                            info.has_auxiliary_changes()
                        )
                        .unwrap();
                        for byte in Sha256::digest(out) {
                            write!(results, "{byte:02x}").unwrap();
                        }
                        results.push('\n');
                    },
                }
            }
        }
    }
    results
}

#[test]
fn boolean_setter_preserves_package_bytes_and_diagnostics() {
    let actual = boolean_outcomes();
    let expected = include_str!("boolean.tsv");
    assert_eq!(actual.lines().count(), 180);
    assert_eq!(actual.lines().count(), expected.lines().count());
    for (a, b) in actual.lines().zip(expected.lines()) {
        assert_eq!(a, b);
    }
}
