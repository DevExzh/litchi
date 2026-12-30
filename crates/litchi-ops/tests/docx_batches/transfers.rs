//! A transfer and its overrides are one reversible command.
use super::{BatchMode, Code, SemanticLimits, applied, failed, items, layout_value, open, text};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{EditOptions, File};

fn content(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn move_formats_the_source_and_counts_once_even_when_it_changes_parents() {
    let payload = r#"[{"command":"move","path":"/body/p[1]/r[2]","to":"/body/paragraph[2]",
        "before":"/body/p[2]/r[1]","props":{"text":"moved","bold":true}}]"#;
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .unwrap()
        .build()
        .unwrap();
    for eager in [true, false] {
        let file = open(eager);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file
                .batch_with_options(
                    items(payload),
                    mode,
                    EditOptions::new().semantic_limits(limits),
                )
                .unwrap();
            assert_eq!(commit.diagnostics().operations(), 1);
            assert!(applied(&commit.value()[0]).changed);
            let result = commit.file();
            assert_eq!(content(result, "/body/p[1]"), "FIRST_PRIVATE");
            assert_eq!(content(result, "/body/p[2]"), "movedsecond");
            assert_eq!(
                layout_value(result, "/body/p[2]/r[1]", "bold").as_deref(),
                Some("true")
            );
            assert_eq!(layout_value(result, "/body/p[2]/r[2]", "bold"), None);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(result)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn invalid_moves_discard_their_own_assignments_in_best_effort() {
    let file = open(false);
    let payload = r#"[
        {"command":"set","path":"/body/p[1]/r[1]","props":{"text":"prior"}},
        {"command":"move","path":"/body/p[1]/r[1]","to":"/body/p[1]","after":"/body/p[2]/r[1]","props":{"text":"wrong"}},
        {"command":"move","path":"/body/p[1]/r[1]","index":99,"props":{"text":"lost"}},
        {"command":"move","path":"/body/p[2]","to":"/body","before":"/body/p[1]"}
    ]"#;
    assert_eq!(
        file.batch(items(payload), BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(1)
    );
    let commit = file.batch(items(payload), BatchMode::BestEffort).unwrap();
    failed(&commit.value()[1], 1, Code::InvalidArgument);
    assert!(matches!(
        commit.value()[2],
        litchi_ops::ItemResult::Failed(_)
    ));
    assert!(applied(&commit.value()[3]).changed);
    assert_eq!(text(commit.file()), "second");
    assert_eq!(content(commit.file(), "/body/p[2]"), "priortail");
}

#[test]
fn move_warn_skips_only_unsupported_keys() {
    let payload = r#"[{"command":"move","path":"/body/p[1]","index":1,"props":{"UnKnOwN":1,"align":"center"}}]"#;
    let file = open(false);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let commit = file.batch_with(items(payload), &opts).unwrap();
        assert_eq!(
            applied(&commit.value()[0]).warnings[0].property_wire(),
            Some("UnKnOwN")
        );
        assert_eq!(text(commit.file()), "second");
        assert_eq!(
            layout_value(commit.file(), "/body/p[2]", "align").as_deref(),
            Some("center")
        );
        let invalid = payload.replace("\"UnKnOwN\":1", "\"bold\":\"maybe\"");
        match file.batch_with(items(&invalid), &opts) {
            Err(e) => assert_eq!(e.code(), Code::InvalidValue),
            Ok(c) => {
                failed(&c.value()[0], 0, Code::InvalidValue);
                assert_eq!(c.file().to_bytes().unwrap(), file.to_bytes().unwrap());
            },
        }
    }
}

#[test]
fn move_rejects_conflicting_spellings_even_in_warning_mode() {
    for props in [
        r#""bold":true,"BOLD":false"#,
        r#""font.bold":true,"bold":true"#,
        r#""bold":true,"font.bold":false"#,
    ] {
        let payload =
            format!(r#"[{{"command":"move","path":"/body/p[1]","index":1,"props":{{{props}}}}}]"#);
        let options = Options::new().unsupported(Unsupported::Warn);
        assert_eq!(
            open(false)
                .apply_with(&items(&payload)[0], &options)
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}
