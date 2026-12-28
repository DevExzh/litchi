//! An edit that the untouched file accepts is accepted after other edits too,
//! and changes nothing but its own paragraph.

use std::collections::BTreeMap;

use litchi_ops::{BatchMode, Code, File, Key, open_bytes};

use super::{Random, add, apply, faults, items, set, sources};

/// Sequences of edits for each source.
const ROUNDS: u64 = 1;

const SETTINGS: [&str; 24] = [
    r#""align":"center""#,
    r#""align":"right","keepNext":"true""#,
    r#""spaceBefore":"12pt""#,
    r#""spaceAfter":"6pt""#,
    r#""indent":"36pt""#,
    r#""rightIndent":"18pt""#,
    r#""firstLineIndent":"18pt""#,
    r#""lineSpacing":"1.5x""#,
    r#""keepLines":"true""#,
    r#""pageBreakBefore":"true""#,
    r#""widowControl":"false""#,
    r#""direction":"rtl""#,
    r#""outlineLvl":"2""#,
    r#""shd":"FFFF00""#,
    r#""fill":"00FF00""#,
    r#""pbdr.top":"single;4;FF0000""#,
    r#""listStyle":"bullet""#,
    r#""listStyle":"ordered""#,
    r#""tabs":"1440:right:dot""#,
    r#""tabs":"720""#,
    r#""style":"Normal""#,
    r#""bold":"true""#,
    r#""size":"14""#,
    r#""spaceBeforeLines":"50""#,
];

#[derive(Debug, Clone, PartialEq)]
struct Paragraph {
    path: String,
    text: String,
    format: BTreeMap<String, String>,
}

fn paragraphs(file: &File) -> Vec<Paragraph> {
    read(file).unwrap()
}

fn read(file: &File) -> litchi_ops::Result<Vec<Paragraph>> {
    file.query("p")?
        .map(|node| {
            let node = node?;
            let view = node.view();
            Ok(Paragraph {
                path: view.path().to_string(),
                text: view.text()?.unwrap_or_default().into_owned(),
                format: view
                    .format()?
                    // The number of an item depends on the items before it,
                    // and an empty paragraph shows the format of its mark
                    // only while the mark has a character run of its own.
                    .filter(|p| {
                        let key = p.key().to_string();
                        !key.to_lowercase().contains("list") && !key.starts_with("markRPr")
                    })
                    .map(|p| (p.key().to_string(), p.value().to_string()))
                    .collect(),
            })
        })
        .collect()
}

fn body(paragraphs: &[Paragraph]) -> Vec<&Paragraph> {
    (paragraphs.iter())
        .filter(|p| p.path.starts_with("/body/p["))
        .collect()
}

fn try_command(file: &File, command: &str) -> Result<File, String> {
    file.batch(items(&format!("[{command}]")), BatchMode::Atomic)
        .map(|done| done.into_file())
        .map_err(|error| error.to_string())
}

/// What is left of the source: for each body paragraph its number there.
struct Edited {
    file: File,
    source: Vec<Option<usize>>,
    commands: Vec<String>,
}

impl Edited {
    /// One edit, with the reason why it is wrong.
    fn step(&mut self, seed: &File, random: &mut Random) -> Result<(), String> {
        let count = self.source.len();
        if count == 0 {
            return Ok(());
        }
        let at = random.below(count);
        let path = format!("/body/p[{}]", at + 1);
        let origin = self.source[at].map(|i| format!("/body/p[{}]", i + 1));
        let mut next = self.source.clone();
        let mut own = Some(path.clone());
        let mut expected = None;
        let command = match random.below(12) {
            0 => {
                next.insert(at, None);
                own = None;
                let index = format!(r#","index":{at}"#);
                add("/body", "p", &index, r#""text":"Added""#)
            },
            1 => {
                next.remove(at);
                own = None;
                format!(r#"{{"command":"remove","path":"{path}"}}"#)
            },
            2 => {
                let to = random.below(count);
                let moved = next.remove(at);
                next.insert(to, moved);
                own = None;
                format!(r#"{{"command":"move","path":"{path}","index":{to}}}"#)
            },
            3 | 4 => set(&path, r#""text":"New text""#),
            5 => set(&format!("{path}/r[1]"), r#""text":"Run""#),
            6 => add(&path, "run", "", r#""text":" more","italic":"true""#),
            kind => {
                let path = match kind {
                    7 => "/body/tbl[1]/tr[1]/tc[1]/p[1]",
                    8 => "/header[1]/p[1]",
                    9 => "/footnote[1]/p[1]",
                    _ => &path,
                };
                let origin = if kind > 9 {
                    origin.as_deref()
                } else {
                    Some(path)
                };
                let props = SETTINGS[random.below(SETTINGS.len())];
                let accepted = match origin {
                    Some(origin) => try_command(seed, &set(origin, props)).is_ok(),
                    None => true,
                };
                expected = accepted.then_some(props);
                own = Some(path.to_owned());
                set(path, props)
            },
        };
        let before = paragraphs(&self.file);
        let done = match try_command(&self.file, &command) {
            Ok(done) => done,
            // A list decides on the indents, until it is removed.
            Err(error)
                if error.contains("list numbering (") || error.contains("list numbering [") =>
            {
                return Ok(());
            },
            Err(error) if expected.is_some() => return Err(format!("{command}: {error}")),
            Err(_) => return Ok(()),
        };
        let done = open_bytes(done.to_bytes().unwrap()).unwrap();
        let after = read(&done).map_err(|error| format!("{command}: {error}"))?;
        self.commands.push(command.clone());
        let found = faults(&done);
        if !found.is_empty() {
            return Err(format!("{command}: {found:?}"));
        }
        if own.is_some() {
            for (old, new) in before.iter().zip(&after) {
                if own.as_ref() != Some(&old.path) && old != new {
                    return Err(format!("{command} changes {old:?} to {new:?}"));
                }
            }
        } else if body(&after).len() != next.len() {
            // A paragraph beside a break or a table can be merged with it.
            next = vec![None; body(&after).len()];
        }
        if let (Some(props), Some(path)) = (expected, own) {
            let again = try_command(&done, &set(&path, props))?;
            if again.to_bytes().unwrap() != done.to_bytes().unwrap() {
                return Err(format!("{command} twice changes the file"));
            }
        }
        self.source = next;
        self.file = done;
        Ok(())
    }
}

#[test]
fn the_order_of_edits_does_not_matter_for_what_is_accepted() {
    let mut wrong = Vec::new();
    let mut edits = 0;
    for (number, path) in sources().iter().enumerate() {
        let Ok(seed) = open_bytes(std::fs::read(path).unwrap()) else {
            continue;
        };
        // Encrypted, read-only and damaged files take no edits.
        if try_command(&seed, &set("/body/p[1]", r#""keepLines":"true""#)).is_err()
            || !faults(&seed).is_empty()
        {
            continue;
        }
        let Ok(source) = read(&seed) else {
            continue;
        };
        let count = body(&source).len();
        for round in 0..ROUNDS {
            let mut random = Random((number * 1000) as u64 + round + 1);
            let mut edited = Edited {
                file: seed.clone(),
                source: (0..count).map(Some).collect(),
                commands: Vec::new(),
            };
            for _ in 0..6 {
                if let Err(error) = edited.step(&seed, &mut random) {
                    wrong.push(format!(
                        "{}: {:?} then {error}",
                        path.display(),
                        edited.commands
                    ));
                    break;
                }
            }
            edits += edited.commands.len();
            if edited.commands.is_empty() {
                continue;
            }
            let single = paragraphs(&edited.file);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let json = format!("[{}]", edited.commands.join(","));
                match seed.batch(items(&json), mode) {
                    Ok(done) => {
                        let done = done.into_file();
                        if paragraphs(&done) != single || !faults(&done).is_empty() {
                            wrong.push(format!("{}: batch {json} differs", path.display()));
                        }
                    },
                    Err(error) => wrong.push(format!("{}: batch {json}: {error}", path.display())),
                }
            }
        }
    }
    assert!(
        wrong.is_empty(),
        "{edits} edits, {}\n{}",
        wrong.len(),
        wrong.join("\n")
    );
    assert!(edits > 100, "{edits} edits");
}

fn format(file: &File, path: &str, key: &str) -> Option<String> {
    let mut all = paragraphs(file).into_iter();
    all.find(|p| p.path == path)?.format.remove(key)
}

/// Setting the text and then the alignment is an everyday sequence. The text
/// can be replaced as a whole, in one run or in the middle.
#[test]
fn a_paragraph_is_formatted_after_its_text_has_changed() {
    let seed = super::paragraphs();
    for change in [
        set("/body/p[2]", r#""text":"Title""#),
        set("/body/p[2]/r[1]", r#""text":"Title""#),
        set("/", r#""find":"ph","replace":"TTT""#),
        add("/body/p[2]", "run", r#","index":0"#, r#""text":"One""#),
    ] {
        let text = apply(&seed, std::slice::from_ref(&change), BatchMode::Atomic);
        let text = open_bytes(text.to_bytes().unwrap()).unwrap();
        // The second one meets the pieces that the first one has written.
        let commands = [
            set("/body/p[2]", r#""align":"center""#),
            set("/body/p[2]", r#""tabs":"720","spaceBefore":"12pt""#),
            set("/body/p[2]", r#""style":"Normal""#),
            set("/body/p[2]", r#""keepNext":"true""#),
        ];
        let mut step = text.clone();
        for command in &commands {
            step = try_command(&step, command).unwrap();
            assert_eq!(faults(&step), [""; 0], "{change} {command}");
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            assert_eq!(
                paragraphs(&apply(&text, &commands, mode)),
                paragraphs(&step)
            );
        }
        for (key, value) in [("align", "center"), ("keepNext", "true")] {
            assert_eq!(format(&step, "/body/p[2]", key).as_deref(), Some(value));
        }
        for path in [0, 2] {
            assert_eq!(paragraphs(&step)[path], paragraphs(&seed)[path], "{change}");
        }
        let commit = text
            .batch(
                items(&format!("[{}]", commands.join(","))),
                BatchMode::Atomic,
            )
            .unwrap();
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), text.to_bytes().unwrap());
    }
}

#[test]
fn a_refused_layout_names_the_property_and_the_reason() {
    let seed = super::paragraphs();
    let list = set("/body/p[2]", r#""listStyle":"bullet""#);
    let listed = apply(&seed, &[list], BatchMode::Atomic);
    let error = listed
        .set(
            "/body/p[2]",
            litchi_ops::props! {
                Key::wire("align") => "center",
                Key::wire("Indent") => "36pt",
            },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(error.property_wire(), Some("Indent"));
    assert_eq!(
        error.message(),
        "DOC paragraph layout conflicts with list numbering"
    );
}
