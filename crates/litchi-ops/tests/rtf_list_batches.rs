//! Consecutive changes to RTF paragraphs, notes and comments.
#![cfg(feature = "rtf")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, batch, create, open_bytes};

fn apply(file: &File, items: &[String], commits: usize) -> File {
    let commands = format!("[{}]", items.join(","));
    let items = batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    assert!(
        result.diagnostics().commits() <= commits,
        "{} commits",
        result.diagnostics().commits()
    );
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

fn add(i: usize, props: &str) -> String {
    format!(
        r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"Item {i}"{props}}}}}"#
    )
}

#[test]
fn plain_text_resets_the_staged_counter_without_closing_the_batch() {
    let items: Vec<_> = (0..40)
        .map(|i| {
            add(
                i,
                if i % 2 == 0 {
                    ""
                } else {
                    r#","listStyle":"ordered""#
                },
            )
        })
        .collect();
    let after = apply(&create(FileFormat::Rtf).unwrap(), &items, 1);
    let doc = litchi_rtf::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    for (i, p) in doc.body().paragraphs().enumerate() {
        assert_eq!(
            p.format().list_override(),
            (i % 2 == 1).then_some((i / 2 + 1) as i32)
        );
    }
}

fn numbered() -> File {
    let items: Vec<_> = (0..32)
        .map(|i| add(i, r#","listStyle":"ordered""#))
        .collect();
    apply(&create(FileFormat::Rtf).unwrap(), &items, 1)
}

#[test]
fn adjacent_changes_share_a_list_and_one_commit() {
    let original = numbered();
    let items: Vec<_> = (1..=32)
        .map(|i| {
            format!(r#"{{"command":"set","path":"/body/p[{i}]","props":{{"listStyle":"bullet"}}}}"#)
        })
        .collect();
    let changed = apply(&original, &items, 1);
    let doc = litchi_rtf::Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
    assert_eq!(doc.lists().len(), 2);
    assert!(
        doc.body()
            .paragraphs()
            .all(|p| p.format().list_override() == Some(2))
    );
    assert!(doc.lists()[1].levels[0].is_bullet());
}

#[test]
fn descending_paragraph_removals_keep_the_unselected_items() {
    let source = numbered();
    let items: Vec<_> = (1..=32)
        .rev()
        .step_by(2)
        .map(|i| format!(r#"{{"command":"remove","path":"/body/p[{i}]"}}"#))
        .collect();
    let after = apply(&source, &items, 1);
    let doc = litchi_rtf::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    assert_eq!(doc.paragraph_count(), 16);
    for (i, p) in doc.body().paragraphs().enumerate() {
        assert_eq!(p.to_text(), format!("Item {}", 2 * i));
    }
}

#[test]
fn descending_comments_and_notes_use_their_own_axes() {
    for (kind, path) in [
        ("comment", "/comments/comment"),
        ("footnote", "/footnote"),
        ("endnote", "/endnote"),
    ] {
        let original = open_bytes(br"{\rtf1\ansi\pard Text\par}".as_slice()).unwrap();
        let adds:Vec<_>=(1..=32).map(|i|format!(r#"{{"command":"add","type":"{kind}","parent":"/body/p[1]","props":{{"text":"Note{i}"}}}}"#)).collect();
        let file = apply(&original, &adds, 1);
        let items: Vec<_> = (2..=32)
            .rev()
            .map(|i| format!(r#"{{"command":"remove","path":"{path}[{i}]"}}"#))
            .collect();
        let result = apply(&file, &items, 1);
        assert_eq!(
            result
                .get(&format!("{path}[1]"))
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "Note1"
        );
        assert!(result.get(&format!("{path}[2]")).is_err());
    }
}

fn inherited(body: &str) -> File {
    let raw = String::from_utf8(numbered().to_bytes().unwrap()).unwrap();
    let at = raw.find(r"{\pard").unwrap();
    open_bytes(format!("{}{body}}}", &raw[..at]).into_bytes()).unwrap()
}

#[test]
fn joined_removals_preserve_inherited_controls() {
    for format in [r"\ls1\ilvl0", r"\b", r"\qc", r"\qc\ls1\ilvl0"] {
        let base = inherited(&format!(r"\pard{format} A\par B\par C\par D\par"));
        let changes = [3, 1].map(|i| format!(r#"{{"command":"remove","path":"/body/p[{i}]"}}"#));
        let combined = apply(&base, &changes, 1);
        let separate = apply(&apply(&base, &changes[..1], 1), &changes[1..], 1);
        assert_eq!(combined.to_bytes().unwrap(), separate.to_bytes().unwrap());
    }
}

#[test]
fn large_inline_dumps_budget_for_individual_snapshots() {
    for group in [
        r"{\uc1{\*\atnid }{\*\atnauthor }\chatn{\*\annotation Z}}",
        r"{\super\chftn{\footnote\pard\plain Z}}",
    ] {
        let file = open_bytes(
            format!(r"{{\rtf1\ansi\pard Text{}\par}}", group.repeat(10_000)).into_bytes(),
        )
        .unwrap();
        let dump = file.dump().unwrap();
        assert!(!dump.warnings().is_empty());
        // A best-effort replay retains both endpoints of every operation.
        let n = dump.items().len();
        assert!(n > 3 && n * n * group.len() < 256 * 1024 * 1024, "{n}");
    }
}

fn matches_separate(file: &File, commands: &[String]) {
    let together = apply(file, commands, 2);
    let mut separate = open_bytes(file.to_bytes().unwrap()).unwrap();
    for command in commands {
        separate = apply(&separate, std::slice::from_ref(command), 1);
    }
    assert!(together.to_bytes().unwrap() == separate.to_bytes().unwrap());
}
#[test]
fn mixed_paragraph_encoding_matches_separate_additions() {
    for initial in ["語😀א", "a語😀א"] {
        let items = [
            add(0, "").replace("Item", initial),
            add(1, "").replace("Item", "α"),
            add(2, r#","listStyle":"ordered""#),
        ];
        matches_separate(&create(FileFormat::Rtf).unwrap(), &items);
    }
    for base in [create(FileFormat::Rtf).unwrap(), numbered()] {
        for first in [0, 1] {
            let items: Vec<_> = (first..6)
                .map(|i| {
                    add(
                        i,
                        if i % 2 == 0 {
                            ""
                        } else {
                            r#","listStyle":"ordered""#
                        },
                    )
                })
                .collect();
            matches_separate(&base, &items);
        }
    }
}

#[test]
fn aligned_appends_and_list_changes_join_in_either_direction() {
    let items: Vec<_> = (0..10)
        .map(|i| {
            add(
                i,
                if i % 2 == 0 {
                    r#","align":"left""#
                } else {
                    r#","align":"right","listStyle":"ordered""#
                },
            )
        })
        .collect();
    matches_separate(&create(FileFormat::Rtf).unwrap(), &items);
    let mut changes: Vec<_>=(1..=10).map(|i|format!(r#"{{"command":"set","path":"/body/p[{i}]","props":{{"align":"center","listStyle":"bullet"}}}}"#)).collect();
    matches_separate(&numbered(), &changes);
    changes.reverse();
    matches_separate(&numbered(), &changes);
}
#[test]
fn repeated_removals_follow_survivors() {
    let paragraphs =
        [3, 3, 2, 1, 1].map(|i| format!(r#"{{"command":"remove","path":"/body/p[{i}]"}}"#));
    matches_separate(&numbered(), &paragraphs);
    let original = open_bytes(br"{\rtf1\ansi\pard Text\par}".as_slice()).unwrap();
    for (kind, path) in [
        ("comment", "/comments/comment"),
        ("footnote", "/footnote"),
        ("endnote", "/endnote"),
    ] {
        let adds:Vec<_>=(1..=8).map(|i|format!(r#"{{"command":"add","type":"{kind}","parent":"/body/p[1]","props":{{"text":"Note{i}"}}}}"#)).collect();
        let file = apply(&original, &adds, 1);
        let removes =
            [3, 3, 2, 1, 1].map(|i| format!(r#"{{"command":"remove","path":"{path}[{i}]"}}"#));
        matches_separate(&file, &removes);
    }
}

#[test]
fn deferred_failures_name_the_original_command_and_key() {
    let file = inherited(r"\pard A\par\pard{\*\pn\pnlvlblt{\pntxtb X}}B\par");
    let json=br#"[{"command":"set","path":"/body/p[1]","props":{"listStyle":"bullet"}},{"command":"set","path":"/body/p[2]","props":{"NuMiD":1}}]"#;
    let items = batch::from_bytes(json, &batch::SourceLimits::default()).unwrap();
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1), "{error}");
    assert_eq!(error.property_wire(), Some("NuMiD"));
    let file = inherited(r"\pard A\par\pard\unknownkeep B\par\pard C\par");
    let edits = [3, 2].map(|i| format!(r#"{{"command":"remove","path":"/body/p[{i}]"}}"#));
    let edited = apply(&file, &edits, 1);
    let bytes = edited.to_bytes().unwrap();
    assert!(String::from_utf8(bytes).unwrap().contains(r"\unknownkeep"));
    matches_separate(&file, &edits);
}

#[test]
fn retried_assignments_do_not_publish_speculative_list_definitions() {
    let commands = r#"[{"command":"set","path":"/body/p[2]","props":{"listStyle":"bullet"}},{"command":"set","path":"/body/p[1]","props":{"listStyle":"bullet"}}]"#;
    let items = batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(4096)
        .unwrap()
        .build()
        .unwrap();
    let options =
        batch::Options::new().edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    let file = apply(
        &create(FileFormat::Rtf).unwrap(),
        &[
            add(0, r#","listStyle":"ordered""#),
            add(1, r#","listStyle":"ordered""#),
        ],
        1,
    );
    let result = file.batch_with(&items, &options).unwrap();
    let doc = litchi_rtf::Package::from_bytes(&result.file().to_bytes().unwrap()).unwrap();
    assert_eq!(doc.lists().len(), 3);
    let separate = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(result.file().to_bytes().unwrap() == separate.file().to_bytes().unwrap());
}

#[test]
fn repeated_removal_reports_the_first_unknown_survivor() {
    let remove = r#"{"command":"remove","path":"/body/p[1]"}"#;
    let commands = [remove.to_owned(), remove.to_owned()];
    for (first, count) in [(r"\unknownkeep", 2), ("", 1)] {
        let file = inherited(&format!(
            r"\pard{first} A\par\pard\unknownkeep B\par\pard C\par"
        ));
        let result = apply(&file, &commands, 1);
        assert_eq!(
            String::from_utf8(result.to_bytes().unwrap())
                .unwrap()
                .matches(r"\unknownkeep")
                .count(),
            count
        );
        assert_eq!(
            result
                .get("/body/p[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "C"
        );
        matches_separate(&file, &commands);
    }
}

#[test]
fn best_effort_replay_shares_history_and_isolates_a_bad_addition() {
    let list = numbered();
    let dump = list.dump().unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::BestEffort).unwrap();
    assert_eq!(replay.diagnostics().commits(), 1);
    let restored = litchi_rtf::Package::from_bytes(&replay.file().to_bytes().unwrap()).unwrap();
    assert_eq!(restored.paragraph_count(), 32);
    assert!(
        restored
            .body()
            .paragraphs()
            .all(|p| p.format().list_override() == Some(1) && !p.is_empty())
    );
    let json=br#"[
      {"command":"meta","dumpVersion":2},
      {"command":"add","parent":"/body","type":"paragraph","props":{"text":"First","listStyle":"ordered"}},
      {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Invalid","numId":42}},
      {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Last","listStyle":"ordered"}}
    ]"#;
    let items = batch::from_bytes(json, &batch::SourceLimits::default()).unwrap();
    let replay = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(
        matches!(&replay.value()[2], litchi_ops::ItemResult::Failed(e) if e.item()==Some(2)&&e.property_wire()==Some("numId"))
    );
    let restored = litchi_rtf::Package::from_bytes(&replay.file().to_bytes().unwrap()).unwrap();
    assert_eq!(
        restored
            .body()
            .paragraphs()
            .map(|p| p.to_text())
            .collect::<Vec<_>>(),
        ["First", "Last"]
    );
    assert_eq!(
        replay
            .patch()
            .inverse()
            .apply(replay.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn best_effort_notes_share_the_replayed_body_snapshot() {
    let source = open_bytes(br"{\rtf1\ansi\pard Body\par}".as_slice()).unwrap();
    let additions: Vec<_> = (1..=8)
        .map(|i| format!(r#"{{"command":"add","type":"footnote","parent":"/body/p[1]","props":{{"text":"Note{i}"}}}}"#))
        .collect();
    let file = apply(&source, &additions, 1);
    let dump = file.dump().unwrap();
    let blank = create(FileFormat::Rtf).unwrap();
    let best = blank.batch(dump.items(), BatchMode::BestEffort).unwrap();
    assert_eq!(best.diagnostics().commits(), 2);
    let atomic = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        best.file().to_bytes().unwrap(),
        atomic.file().to_bytes().unwrap()
    );
}

#[test]
fn whitespace_paragraphs_before_formatted_items_match_single_additions() {
    for prefix in [
        vec![" "],
        vec!["   "],
        vec![" ", " "],
        vec!["Text", "  "],
        vec!["\u{2002}"],
        vec!["\u{2003}"],
        vec!["\u{00a0}"],
        vec!["\t"],
    ] {
        let mut items: Vec<_> = prefix
            .iter()
            .map(|s| add(0, "").replace("Item 0", &s.replace('\t', r"\t")))
            .collect();
        items.extend([
            add(1, r#","align":"center""#),
            add(2, r#","listStyle":"ordered""#),
            add(3, ""),
        ]);
        let blank = create(FileFormat::Rtf).unwrap();
        matches_separate(&blank, &items);
        let joined = apply(&blank, &items, 2);
        let json = format!("[{}]", items.join(","));
        let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let best = blank.batch(&commands, BatchMode::BestEffort).unwrap();
        assert_eq!(best.file().to_bytes().unwrap(), joined.to_bytes().unwrap());
        let doc = litchi_rtf::Package::from_bytes(&joined.to_bytes().unwrap()).unwrap();
        assert_eq!(doc.paragraph_count(), items.len());
        for (p, text) in doc.body().paragraphs().zip(prefix) {
            assert_eq!(p.to_text(), text);
        }
    }
}

#[test]
fn unknown_list_id_warns_on_ordinary_atomic_paragraphs() {
    let blank = create(FileFormat::Rtf).unwrap();
    let options = batch::Options::new().unsupported(batch::Unsupported::Warn);
    for commands in [
        vec![add(0, r#","NuMiD":400,"align":"left""#)],
        vec![
            add(0, r#","align":"left""#),
            add(1, r#","align":"left","NuMiD":400"#),
        ],
    ] {
        let json = format!("[{}]", commands.join(","));
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let result = blank.batch_with(&items, &options).unwrap();
        let i = items.len() - 1;
        let litchi_ops::ItemResult::Applied(last) = &result.value()[i] else {
            panic!("lost paragraph")
        };
        assert_eq!(last.warnings[0].property_wire(), Some("NuMiD"));
        assert_eq!(last.warnings[0].item(), Some(i));
        assert_eq!(
            result.file().text().unwrap().trim_end(),
            if i == 0 { "Item 0" } else { "Item 0\nItem 1" }
        );
    }
}

#[test]
fn a_failed_paragraph_group_reports_the_first_refused_command() {
    for (source, items,index) in [
        (br"{\rtf1\ansi\sectd{\header\pard H\par}{\*\listtable}\pard One {\b two} three\par\pard\qc Four\par\pard Five\par}".as_slice(),
        vec![add(0,r#","align":"center""#),add(1,r#","listStyle":"bullet""#)],1),
        (br"{\rtf1\ansi\pard Start\par}".as_slice(),
        vec![r#"{"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":2,"data":"Cell"}}"#.to_owned(),
             add(0,r#","align":"center""#).replace("Item 0"," "),add(1,r#","align":"center""#),
             add(2,r#","align":"invalid""#)],3),
    ] {
        let file=open_bytes(source).unwrap();
        let json=format!("[{}]",items.join(","));
        let ops=batch::from_bytes(json.as_bytes(),&batch::SourceLimits::default()).unwrap();
        let mut current=file.clone();
        for item in &ops[..index] { current=current.apply(item).unwrap().file().clone(); }
        let single=current.apply(&ops[index]).unwrap_err();
        let error=file.batch(&ops,BatchMode::Atomic).unwrap_err();
        assert_eq!((error.item(),error.code(),error.message()),(Some(index),single.code(),single.message()));
    }
}

#[test]
fn formatted_paragraphs_close_the_staging_group_before_the_next_text() {
    let blank = create(FileFormat::Rtf).unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(8192)
        .unwrap()
        .build()
        .unwrap();
    let options =
        batch::Options::new().edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    for numbered in [false, true] {
        let extra = if numbered {
            r#","listStyle":"ordered""#
        } else {
            r#","align":"left""#
        };
        let data = [950, 950, 950, 7500].map(|n| add(0, extra).replace("Item 0", &"x".repeat(n)));
        let json = format!("[{}]", data.join(","));
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let result = blank.batch_with(&items, &options).unwrap();
        assert_eq!(result.diagnostics().commits(), 2);
        let separate = blank.batch(&items, BatchMode::BestEffort).unwrap();
        assert!(result.file().to_bytes().unwrap() == separate.file().to_bytes().unwrap());
    }
}

#[test]
fn misplaced_list_table_does_not_cost_a_warned_paragraph_its_text() {
    let source = br"{\rtf1\ansi\sectd{\header\pard H\par}{\*\listtable}\pard A\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let json = format!(
        "[{},{}]",
        add(0, ""),
        add(1, r#","ListStyle":"bullet","align":"center""#)
    );
    let ops = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = batch::Options::new()
            .mode(mode)
            .unsupported(batch::Unsupported::Warn);
        let result = file.batch_with(&ops, &options).unwrap();
        let litchi_ops::ItemResult::Applied(last) = &result.value()[1] else {
            panic!("lost paragraph")
        };
        assert_eq!(last.warnings[0].property_wire(), Some("ListStyle"));
        let bytes = result.file().to_bytes().unwrap();
        let package = litchi_rtf::Package::from_bytes(&bytes).unwrap();
        assert_eq!(
            package.body().paragraphs().last().unwrap().to_text(),
            "Item 1"
        );
        assert!(package.lists().is_empty());
    }
}
#[test]
fn missing_inline_parents_use_the_single_command_error() {
    let file = open_bytes(br"{\rtf1\ansi\pard A\par}".as_slice()).unwrap();
    for kind in ["comment", "bookmark", "footnote", "hyperlink"] {
        let json = format!(
            r#"[{{"command":"add","parent":"/body/p[2]","type":"{kind}","props":{{"text":"note"}}}}]"#
        );
        let ops = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let separate = file.apply(&ops[0]).unwrap_err();
        let grouped = file.batch(&ops, BatchMode::Atomic).unwrap_err();
        assert_eq!(grouped.message(), separate.message());
        assert_eq!(grouped.suggestion(), separate.suggestion());
    }
}

#[test]
fn replay_path_suggestions_include_the_pending_paragraphs() {
    let blank = create(FileFormat::Rtf).unwrap();
    let json = br#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"right"}},
        {"command":"add","parent":"/body/p[99]","type":"run","props":{"text":"x"}}
    ]"#;
    let ops = batch::from_bytes(json, &batch::SourceLimits::default()).unwrap();
    let body = blank.batch(&ops[..3], BatchMode::Atomic).unwrap();
    let separate = body.file().apply(&ops[3]).unwrap_err();
    let batch = blank.batch(&ops, BatchMode::BestEffort).unwrap();
    let litchi_ops::ItemResult::Failed(grouped) = &batch.value()[3] else {
        panic!("missing paragraph accepted")
    };
    assert_eq!(grouped.message(), separate.message());
    assert_eq!(grouped.suggestion(), separate.suggestion());
}

#[test]
fn paragraph_retry_buffer_respects_the_staging_budget() {
    let source = create(FileFormat::Rtf).unwrap();
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(4096)
        .unwrap()
        .build()
        .unwrap();
    let data = (0..64).map(|i| add(i, "")).collect::<Vec<_>>().join(",");
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let json = format!(r#"[{{"command":"meta","dumpVersion":2}},{data}]"#);
        let commands = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let options = batch::Options::new()
            .mode(mode)
            .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
        let result = source.batch_with(&commands, &options).unwrap();
        assert!(result.diagnostics().commits() >= 8);
        assert_eq!(result.value().len(), commands.len());
        assert_eq!(result.file().text().unwrap().lines().count(), 64);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}
