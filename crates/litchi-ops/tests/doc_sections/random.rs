//! Random edits of documents with breaks at all places. Every paragraph that
//! an edit does not name keeps its text, its formatting and its place.
use super::edits::{looks, run};
use super::*;

pub(super) struct Random(pub(super) u64);

impl Random {
    pub(super) fn below(&mut self, limit: usize) -> usize {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        (self.0 % limit as u64) as usize
    }
}

/// Paragraphs of one to three sections, some bold, some with a note.
fn document(random: &mut Random) -> File {
    let mut commands =
        vec![r#"{"command":"set","path":"/body/p[1]","props":{"text":"P0"}}"#.to_owned()];
    let mut notes = Vec::new();
    for n in 1..6 {
        for _ in 0..[0, 0, 1, 1, 2][random.below(5)] {
            let columns = random.below(3) + 1;
            commands.push(format!(
                r#"{{"command":"add","parent":"/body","type":"section","props":{{"columns":{columns}}}}}"#
            ));
        }
        let bold = random.below(2) == 0;
        commands.push(format!(
            r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"P{n}","bold":{bold}}}}}"#
        ));
        if random.below(4) == 0 {
            notes.push(n);
        }
    }
    let mut file = run(
        &create(FileFormat::Doc).unwrap(),
        &format!("[{}]", commands.join(",")),
    )
    .unwrap();
    for n in notes {
        let at = looks(&file)
            .iter()
            .position(|p| p[0].ends_with(&format!("P{n}")))
            .unwrap();
        file = run(
            &file,
            &format!(
                r#"[{{"command":"add","parent":"/body/p[{}]","type":"footnote","props":{{"text":"N"}}}}]"#,
                at + 1
            ),
        )
        .unwrap();
    }
    file
}

/// The paragraphs without the breaks before them, and with the number of
/// breaks up to each.
fn content(file: &File) -> (Vec<[String; 4]>, Vec<usize>) {
    let mut breaks = 0;
    looks(file)
        .into_iter()
        .map(|mut look| {
            let text = look[0].trim_start_matches('\n').to_owned();
            breaks += look[0].len() - text.len();
            look[0] = text;
            (look, breaks)
        })
        .unzip()
}

#[test]
fn random_edits_leave_the_neighbours_alone() {
    let table = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.doc")
            .to_vec(),
    )
    .unwrap();
    let table = run(
        &table,
        r#"[{"command":"move","path":"/section[1]","after":"/body/p[3]"}]"#,
    )
    .unwrap();
    let (mut done, mut refused) = (0, 0);
    for seed in 1..40 {
        let mut random = Random(seed * 0x9e37_79b9);
        let mut file = if seed % 4 == 0 {
            table.clone()
        } else {
            document(&mut random)
        };
        for step in 0..8 {
            let (before, breaks) = content(&file);
            let places: Vec<_> = (0..before.len())
                .filter(|&n| !before[n][0].is_empty())
                .collect();
            if places.len() < 2 {
                break;
            }
            let at = places[random.below(places.len())];
            let other = places[random.below(places.len())];
            let (path, to) = (format!("/body/p[{}]", at + 1), other + 1);
            let mut expected = before.clone();
            let text = format!("S{seed}N{step}");
            let kind = random.below(9);
            let command = match kind {
                0 => {
                    expected.remove(at);
                    format!(r#""remove","path":"{path}""#)
                },
                1 => {
                    expected.swap(at, other);
                    format!(r#""swap","path":"{path}","to":"/body/p[{to}]""#)
                },
                2 => {
                    expected[at][0].clone_from(&text);
                    format!(r#""set","path":"{path}","props":{{"text":"{text}"}}"#)
                },
                3 => {
                    expected[at][2] = "true".into();
                    format!(r#""set","path":"{path}","props":{{"italic":true}}"#)
                },
                4 => {
                    expected[at][3] = "right".into();
                    format!(r#""set","path":"{path}","props":{{"align":"right"}}"#)
                },
                5 => {
                    let find = before[at][0].trim_end_matches('\u{2}');
                    if find.contains('\u{2}')
                        || before.iter().filter(|p| p[0].contains(find)).count() != 1
                    {
                        continue;
                    }
                    expected[at][0] = before[at][0].replace(find, &text);
                    format!(
                        r#""set","path":"/body","props":{{"find":"{find}","replace":"{text}"}}"#
                    )
                },
                6 => {
                    expected[at][0].push_str(&text);
                    format!(r#""add","parent":"{path}","type":"run","props":{{"text":"{text}"}}"#)
                },
                7 => {
                    expected[at][2] = "true".into();
                    expected[at][3] = "center".into();
                    format!(r#""set","path":"{path}","props":{{"italic":true,"align":"center"}}"#)
                },
                _ => {
                    expected.push([text.clone(), String::new(), String::new(), String::new()]);
                    format!(r#""add","parent":"/body","type":"p","props":{{"text":"{text}"}}"#)
                },
            };
            let json = format!(r#"[{{"command":{command}}}]"#);
            let Ok(after) = run(&file, &json) else {
                refused += 1;
                continue;
            };
            let (mut found, sections) = content(&after);
            if kind == 6 && before[at][0].ends_with('\u{2}') {
                // The new run has the plain look of a note mark.
                expected[at][1..3].fill(String::new());
            }
            // Which formatting an appended paragraph or a replaced note
            // reference takes over is not the question here.
            if kind == 8 {
                let last = found.last_mut().unwrap();
                last[1..].fill(String::new());
                // It can take the place of the empty paragraph after a break.
                if found.len() < expected.len() {
                    let blank = expected.remove(expected.len() - 2);
                    assert_eq!(blank[0], "", "{json}");
                }
            } else if kind == 0 {
                // A removed paragraph can leave the break before a table.
                if found.len() > expected.len() {
                    expected.insert(at, found[at].clone());
                    assert_eq!(found[at][0], "", "{json}");
                }
            } else {
                assert_eq!(sections, breaks, "{seed} {json} {before:?}");
            }
            let shown = |all: &[[String; 4]]| -> Vec<[String; 4]> {
                all.iter().filter(|p| !p[0].is_empty()).cloned().collect()
            };
            assert_eq!(shown(&found), shown(&expected), "{seed} {json} {before:?}");
            done += 1;
            file = after;
        }
    }
    assert!(done > 200, "{done} edits, {refused} refused");
}
