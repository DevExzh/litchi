//! Tracked edits of Word stories other than the document body.
use super::super::{applied, items};
use super::{File, Props, reject};
use litchi_ops::{BatchMode, Code};
use std::io::{Cursor, Read as _};

fn seed() -> File {
    let commands = items(
        r#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"body"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"old"}},
        {"command":"add","parent":"/","type":"footer","props":{"text":"old"}},
        {"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"old"}},
        {"command":"add","parent":"/body/p[1]","type":"endnote","props":{"text":"old"}},
        {"command":"add","parent":"/body/p[1]","type":"comment","props":{"text":"old","author":"Sam"}}
    ]"#,
    );
    litchi_ops::create(litchi_core::FileFormat::Docx)
        .unwrap()
        .batch(commands, BatchMode::Atomic)
        .unwrap()
        .into_file()
}

fn part(file: &File, name: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    let name = if name == "footer1" && archive.by_name("word/footer1.xml").is_err() {
        "footer2"
    } else {
        name
    };
    archive
        .by_name(&format!("word/{name}.xml"))
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

fn accept(f: &File) -> File {
    f.set("/revision", Props::from_wire([("action", "accept")]))
        .unwrap()
}

const STORIES: [(&str, &str, usize); 5] = [
    ("/header[1]", "header1", 1),
    ("/footer[1]", "footer1", 1),
    ("/footnote[1]", "footnotes", 2),
    ("/endnotes/endnote[1]", "endnotes", 2),
    ("/comments/comment[1]", "comments", 2),
];

#[test]
fn review_story_changes_as_one_edit() {
    let original = seed();
    for (owner, name, run) in STORIES {
        for (path, props) in [
            (owner.to_owned(), r#""text":"after""#),
            (format!("{owner}/p[1]"), r#""text":"after","align":"right""#),
            (
                format!("{owner}/p[1]/r[{run}]"),
                r#""bold":true,"text":"after""#,
            ),
        ] {
            let json = format!(
                r#"[{{"command":"set","path":"{path}","props":{{{props},"revision.author":"Tia","revision.id":123}}}}]"#
            );
            let commands = items(&json);
            let single = original
                .apply(&commands[0])
                .unwrap_or_else(|e| panic!("{path} {e}"));
            let pending = part(single.file(), name);
            assert!(
                pending.contains("after")
                    && pending.contains("old")
                    && pending.contains("w:delText"),
                "{path} {pending}"
            );
            assert_eq!(pending.matches(r#"w:id="123""#).count(), 1);
            assert_eq!(part(single.file(), "document"), part(&original, "document"));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = original.batch(&commands, mode).unwrap();
                applied(&batch.value()[0]);
                assert_eq!(part(batch.file(), name), pending);
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    original.to_bytes().unwrap()
                );
                let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
                    .unwrap()
                    .batch(batch.file().dump().unwrap().items(), mode)
                    .unwrap();
                for changed in [batch.file(), replay.file()] {
                    let accepted = part(&accept(changed), name);
                    let rejected = part(&reject(changed, "/revision"), name);
                    assert!(
                        accepted.contains("after") && !accepted.contains(">old<"),
                        "{path} {accepted}"
                    );
                    assert!(
                        rejected.contains(">old<") && !rejected.contains("after"),
                        "{path} {rejected}"
                    );
                    for value in [accepted, rejected] {
                        assert!(!value.contains("Tia"), "{value}");
                    }
                }
            }
        }
    }
}

#[test]
fn add_and_remove_runs_and_paragraphs_in_stories() {
    let file = seed();
    for (owner, name, run) in STORIES {
        let json = format!(
            r#"[
            {{"command":"add","parent":"{owner}","type":"paragraph","props":{{"text":"last","revision.author":"Ada"}}}},
            {{"command":"add","parent":"{owner}/p[1]","type":"run","props":{{"text":"next","revision.author":"Ada"}}}},
            {{"command":"remove","path":"{owner}/p[1]/r[{run}]","props":{{"revision.author":"Ada"}}}}
        ]"#
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edited = file
                .batch(items(&json), mode)
                .unwrap_or_else(|e| panic!("{owner} {e}"));
            for r in edited.value() {
                applied(r);
            }
            let after = part(&accept(edited.file()), name);
            assert!(
                after.contains(">last<") && after.contains(">next<") && !after.contains(">old<"),
                "{after}"
            );
            let before = part(&reject(edited.file(), "/revision"), name);
            assert!(
                before.contains(">old<")
                    && !before.contains(">last<")
                    && !before.contains(">next<"),
                "{before}"
            );
            let orig = accept(edited.file());
            let remove = format!(
                r#"[{{"command":"remove","path":"{owner}/p[2]","props":{{"revision.author":"Ben"}}}}]"#
            );
            let deleted = orig.batch(items(&remove), mode).unwrap();
            applied(&deleted.value()[0]);
            assert!(!part(&accept(deleted.file()), name).contains(">last<"));
            assert!(part(&reject(deleted.file(), "/revision"), name).contains(">last<"));
        }
    }
}

#[test]
fn story_sets_read_staged_values_and_keep_the_original_for_review() {
    let file = seed();
    for (owner, name, run) in STORIES {
        for path in [format!("{owner}/p[1]"), format!("{owner}/p[1]/r[{run}]")] {
            let original = Props::from_wire([("revision.author", "Ada"), ("text", "old")]);
            assert_eq!(
                file.set(&path, original).unwrap().to_bytes().unwrap(),
                file.to_bytes().unwrap()
            );
            let json = format!(
                r#"[
                {{"command":"set","path":"{path}","props":{{"revision.author":"Ada","text":"middle"}}}},
                {{"command":"set","path":"{path}","props":{{"text":"middle","revision.author":"Ada"}}}},
                {{"command":"set","path":"{path}","props":{{"text":"old","revision.author":"Ada"}}}}
            ]"#
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let edited = file
                    .batch(items(&json), mode)
                    .unwrap_or_else(|e| panic!("{path} {e}"));
                assert!(applied(&edited.value()[0]).changed);
                assert!(!applied(&edited.value()[1]).changed);
                assert!(applied(&edited.value()[2]).changed);
                assert!(part(&accept(edited.file()), name).contains(">old<"));
                assert!(part(&reject(edited.file(), "/revision"), name).contains(">old<"));
                assert_eq!(
                    edited
                        .file()
                        .set(
                            &path,
                            Props::from_wire([("revision.author", "Ben"), ("text", "bad")])
                        )
                        .unwrap_err()
                        .code(),
                    Code::UnsupportedProperty
                );
            }
        }
    }
}

#[test]
fn tracked_find_covers_related_parts_and_only_the_selected_comments() {
    let file = seed();
    let props = Props::from_wire([
        ("find", "old"),
        ("replace", "new"),
        ("revision.author", "Tia"),
    ]);
    let all = file.set("/", props.clone()).unwrap();
    assert!(!part(&all, "comments").contains(">new<"));
    let all = all.set("/comments/comment[1]", props).unwrap();
    let after = accept(&all);
    let before = reject(&all, "/revision");
    for (_, name, _) in STORIES {
        assert!(part(&after, name).contains(">new<"), "{name}");
        assert!(part(&before, name).contains(">old<"), "{name}");
    }
}

#[test]
fn formatting_alone_uses_the_selected_story() {
    let file = seed()
        .add(
            "/body",
            litchi_ops::NewNode::wire("textbox").prop(litchi_ops::Key::wire("text"), "Box"),
        )
        .unwrap()
        .file;
    for (path, part_name) in [
        ("/comments/comment[1]/p[1]/r[2]", "comments"),
        ("/body/textbox[1]/p[1]/r[1]", "document"),
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"{path}","props":{{"italic":true,"revision.author":"Ada"}}}}]"#
        );
        let commands = items(&json);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edited = file.batch(&commands, mode).unwrap();
            applied(&edited.value()[0]);
            assert!(part(edited.file(), part_name).contains("w:rPrChange"));
            assert!(part(&accept(edited.file()), part_name).contains("<w:i"));
            assert!(!part(&reject(edited.file(), "/revision"), part_name).contains("<w:i/>"));
        }
    }
}

#[test]
fn track_text_in_blank_and_proofed_paragraphs() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../../test-data/ooxml/docx/headerFooter.docx").to_vec(),
    )
    .unwrap();
    for path in ["/header[1]/p[1]", "/footer[2]/p[1]"] {
        let original = file
            .get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned();
        let edit = Props::from_wire([("text", "Updated"), ("revision.author", "Ada")]);
        let pending = file.set(path, edit.clone()).unwrap();
        assert_eq!(
            pending.set(path, edit).unwrap().to_bytes().unwrap(),
            pending.to_bytes().unwrap()
        );
        assert_eq!(
            accept(&pending)
                .get(path)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Updated")
        );
        assert_eq!(
            reject(&pending, "/revision")
                .get(path)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(original.as_str())
        );
    }
}

#[test]
fn replace_across_run_boundaries_then_restore_in_the_same_batch() {
    for (fixture, path, original) in [
        ("footnotes", "/footnote[1]/p[1]", " snoska"),
        ("endnotes", "/endnote[2]/p[1]", " XXX"),
        (
            "testComment",
            "/comments/comment[1]/p[1]",
            "comment content",
        ),
        (
            "headerFooter",
            "/footer[2]/p[1]",
            "… and this is a simple footer.",
        ),
    ] {
        let dir =
            std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/ooxml/docx");
        let file =
            litchi_ops::open_bytes(std::fs::read(dir.join(format!("{fixture}.docx"))).unwrap())
                .unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let json = format!(
                r#"[{{"command":"set","path":"{path}","props":{{"text":"replacement","revision.author":"Lee"}}}},{{"command":"set","path":"{path}","props":{{"revision.author":"Lee","text":"{original}"}}}}]"#
            );
            let batch = file
                .batch(items(&json), mode)
                .unwrap_or_else(|e| panic!("{path} {e}"));
            for item in batch.value() {
                assert!(applied(item).changed);
            }
            for reviewed in [accept(batch.file()), reject(batch.file(), "/revision")] {
                assert_eq!(
                    reviewed
                        .get(path)
                        .unwrap()
                        .view()
                        .text()
                        .unwrap()
                        .as_deref(),
                    Some(original)
                );
            }
        }
    }
}
