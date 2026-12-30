use super::super::{applied, items};
use super::{File, Props, open, reject, xml};
use litchi_ops::{
    BatchMode, Code, OpenOptions, SourceMode,
    batch::{Options, Unsupported},
};

fn accept(file: &File) -> File {
    file.set("/revision", Props::from_wire([("action", "accept")]))
        .unwrap()
}

fn check(file: &File, command: &str, expected: &str) -> File {
    let commands = items(command);
    let single = file.apply(&commands[0]).unwrap();
    assert_eq!(single.file().text().unwrap().trim(), expected);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&commands, mode).unwrap();
        applied(&commit.value()[0]);
        assert_eq!(xml(commit.file()), xml(single.file()));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let replay = litchi_ops::create(litchi_core::FileFormat::Docx)
            .unwrap()
            .batch(commit.file().dump().unwrap().items(), mode)
            .unwrap();
        for tracked in [commit.file(), replay.file()] {
            assert!(tracked.query("revision[@author=Ada]").unwrap().count() > 0);
            let after = accept(tracked);
            let before = reject(tracked, "/revision");
            assert_eq!(after.text().unwrap().trim(), expected);
            assert_eq!(before.text().unwrap(), file.text().unwrap());
            for settled in [before, after] {
                assert_eq!(settled.query("revision").unwrap().count(), 0);
            }
        }
    }
    single.into_file()
}

#[test]
fn set_text_replaces_only_the_selected_run_or_paragraph() {
    let seed = open(
        r#"<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>one</w:t></w:r><w:r><w:t>two</w:t></w:r></w:p><w:p><w:r><w:t>next</w:t></w:r></w:p>"#,
    );
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = litchi_ops::open_bytes_with(
            seed.to_bytes().unwrap(),
            &OpenOptions::new().source_mode(mode),
        )
        .unwrap();
        let f = check(
            &file,
            r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"revision.author":"Ada","revision.id":75,"revision.date":"2026-05-25T10:20:00Z","text":"A & B","bold":true}}]"#,
            "A & Btwo\nnext",
        );
        assert!(f.get("/revision[@id=75]").is_ok());
        assert!(xml(&f).contains("2026-05-25T10:20:00Z"));
        assert!(xml(&f).contains("<w:delText>one</w:delText>"));
        assert!(!xml(&reject(&f, "/revision")).contains("<w:b "));
        assert!(xml(&accept(&f)).contains("<w:b"));
        let g = check(
            &file,
            r#"[{"command":"set","path":"/body/p[1]","props":{"text":"different","revision.author":"Ada"}}]"#,
            "different\nnext",
        );
        assert_eq!(g.query("revision[@type=del]").unwrap().count(), 2);
    }
}

#[test]
fn find_preserves_surrounding_text_and_tracks_each_match() {
    let file = open(
        r#"<w:p><w:r><w:t>prefix café &amp; ca</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>fé suffix</w:t></w:r></w:p>"#,
    );
    let f = check(
        &file,
        r#"[{"command":"set","path":"/","props":{"find":"café","replace":"X","italic":true,"revision.author":"Ada"}}]"#,
        "prefix X & X suffix",
    );
    assert_eq!(f.query("revision[@type=ins]").unwrap().count(), 2);
    assert_eq!(f.query("revision[@type=del]").unwrap().count(), 3);
    assert!(xml(&accept(&f)).contains("<w:i"));
    assert!(xml(&reject(&f, "/revision")).contains("<w:b/>"));
    check(
        &file,
        r#"[{"command":"set","path":"/body","props":{"find":"café","replace":"","revision.author":"Ada"}}]"#,
        "prefix  &  suffix",
    );
    let same = file
        .set(
            "/body",
            Props::from_wire([
                ("find", "café"),
                ("replace", "café"),
                ("revision.author", "Ada"),
            ]),
        )
        .unwrap();
    assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
}

#[test]
fn property_histories_preserve_the_old_values_and_the_paragraph_mark() {
    let file = open(
        r#"<w:p><w:pPr><w:jc w:val="right"/><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>first second</w:t></w:r></w:p>"#,
    );
    let paragraph = check(
        &file,
        r#"[{"command":"set","path":"/body/p[1]","props":{"align":"center","revision.type":"format","revision.author":"Ada"}}]"#,
        "first second",
    );
    assert!(xml(&paragraph).contains("<w:pPrChange "));
    assert!(xml(&accept(&paragraph)).contains("center"));
    let back = xml(&reject(&paragraph, "/revision"));
    assert!(back.contains("right") && back.matches("fr-FR").count() == 1);
    for command in [
        r#"[{"command":"set","path":"/body/p[1]/r[1]","props":{"revision.author":"Ada","italic":false,"bold":true}}]"#,
        r#"[{"command":"set","path":"/body","props":{"find":"second","bold":true,"revision.author":"Ada"}}]"#,
    ] {
        let f = check(&file, command, "first second");
        assert!(xml(&f).contains("<w:rPrChange "));
        assert!(xml(&accept(&f)).contains("<w:b"));
        assert!(xml(&reject(&f, "/revision")).contains("<w:i/>"));
    }
}

#[test]
fn same_value_and_repeated_sets_use_the_staged_state() {
    let file = open(
        r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>one</w:t></w:r></w:p>"#,
    );
    for (path, key, current, other) in [
        ("/body/p[1]/r[1]", "italic", "true", "false"),
        ("/body/p[1]/r[1]", "text", "one", "two"),
        ("/body/p[1]", "text", "one", "two"),
        ("/body/p[1]", "align", "right", "center"),
    ] {
        let props = Props::from_wire([("revision.author", "Ada"), (key, current)]);
        assert_eq!(
            file.to_bytes().unwrap(),
            file.set(path, props).unwrap().to_bytes().unwrap()
        );
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([(key, other), ("revision.author", "Ada")]));
        let first = file.apply(&item).unwrap();
        assert_eq!(
            first.file().to_bytes().unwrap(),
            first
                .file()
                .apply(&item)
                .unwrap()
                .file()
                .to_bytes()
                .unwrap()
        );
        let mut reset = item.clone();
        reset.props = Some(Props::from_wire([
            ("revision.author", "Ada"),
            (key, current),
        ]));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = file.batch([&item, &reset], mode).unwrap();
            applied(&edit.value()[1]);
            assert_eq!(edit.file().text().unwrap().trim(), "one");
            let accepted = xml(&accept(edit.file()));
            assert!(accepted.contains("right") && !accepted.contains("center"));
            assert!(!accepted.contains(r#"<w:i w:val="0""#));
            assert_eq!(
                reject(edit.file(), "/revision").text().unwrap().trim(),
                "one"
            );
        }
    }
}

#[test]
fn warning_retries_keep_the_other_key_and_bad_metadata_is_atomic() {
    let file = open("<w:p><w:r><w:t>one</w:t></w:r></w:p>");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for keys in [
            [("Revision.TYPE", "moveTo"), ("text", "two")],
            [("text", "two"), ("Revision.TYPE", "moveTo")],
        ] {
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some("/body/p[1]".into());
            item.props = Some(Props::from_wire(keys));
            let edit = file.batch_with([&item], &options).unwrap();
            let warning = &applied(&edit.value()[0]).warnings[0];
            assert_eq!(warning.property_wire(), Some("Revision.TYPE"));
            assert_eq!(warning.code(), Code::UnsupportedProperty);
            assert_eq!(edit.file().text().unwrap().trim(), "two");
        }
    }
    for keys in [
        [("revision.id", "bad"), ("text", "two")],
        [("Revision.ID", "1"), ("revision.id", "2")],
        [("text", "two"), ("TEXT", "three")],
    ] {
        let error = file
            .set(
                "/body/p[1]",
                Props::from_wire(keys).with(litchi_ops::Key::wire("revision.author"), "Ada"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
}

#[test]
fn text_added_to_an_empty_paragraph_keeps_the_mark_and_bookmarks() {
    for body in [
        "<w:p/>",
        r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:bookmarkStart w:id="3" w:name="title"/><w:bookmarkEnd w:id="3"/></w:p>"#,
    ] {
        let file = open(body);
        let saved = check(
            &file,
            r#"[{"command":"set","path":"/body/p[1]","props":{"revision.author":"Ada","text":"Added"}}]"#,
            "Added",
        );
        assert_eq!(saved.query("revision").unwrap().count(), 1);
        assert_eq!(saved.query("revision[@type=ins]").unwrap().count(), 1);
        if body.contains("bookmark") {
            assert!(xml(&reject(&saved, "/revision")).contains("title"));
        }
    }
}

#[test]
fn formatting_a_pending_break_gives_its_history_a_fresh_id() {
    for kind in ["ins", "del"] {
        let file = open(&format!(
            r#"<w:p><w:pPr><w:rPr><w:{kind} xmlns:x="urn:extra" x:id="keep" w:id="5" w:author="Ben"/></w:rPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>"#
        ));
        let changed = file
            .set(
                "/body/p[1]",
                Props::from_wire([
                    ("bold", "true"),
                    ("revision.author", "Ada"),
                    ("revision.id", "1"),
                ]),
            )
            .unwrap();
        let raw = xml(&changed);
        assert_eq!(raw.matches(r#"x:id="keep""#).count(), 2);
        for id in [1, 2, 3, 5] {
            assert_eq!(raw.matches(&format!(r#"w:id="{id}""#)).count(), 1, "{raw}");
        }
        assert_eq!(changed.query("revision[@author=Ben]").unwrap().count(), 1);
        assert_eq!(
            reject(&changed, "/revision").text().unwrap(),
            reject(&file, "/revision").text().unwrap()
        );
        assert_eq!(
            accept(&changed).text().unwrap(),
            accept(&file).text().unwrap()
        );
    }
}

#[test]
fn blocked_find_names_the_field_or_control_that_owns_the_match() {
    for (kind, blocked) in [
        (
            "fldSimple",
            r#"<w:fldSimple w:instr="DATE"><w:r><w:t>match</w:t></w:r></w:fldSimple>"#,
        ),
        (
            "sdt",
            "<w:sdt><w:sdtContent><w:r><w:t>match</w:t></w:r></w:sdtContent></w:sdt>",
        ),
    ] {
        let file = open(&format!(
            "<w:p><w:r><w:t>match</w:t></w:r></w:p><w:p>{blocked}</w:p>"
        ));
        let err = file
            .set(
                "/body",
                Props::from_wire([
                    ("find", "match"),
                    ("replace", "new"),
                    ("Revision.Author", "Ada"),
                ]),
            )
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("Revision.Author"));
        assert!(
            err.message().contains(&format!("/body/p[2]/{kind}[1]")),
            "{err}"
        );
        assert_eq!(file.query("revision").unwrap().count(), 0);
    }
}

#[test]
fn wrapped_paragraph_text_does_not_depend_on_the_letters_in_a_run() {
    for word in ["pins", "pens"] {
        let file = open(&format!(
            "<w:p><w:smartTag><w:r><w:t>{word}</w:t></w:r></w:smartTag></w:p>"
        ));
        let changed = file
            .set(
                "/body/p[1]",
                Props::from_wire([("text", "new"), ("revision.author", "Ada")]),
            )
            .unwrap();
        assert_eq!(accept(&changed).text().unwrap().trim(), "new");
        assert_eq!(
            reject(&changed, "/revision").text().unwrap(),
            file.text().unwrap()
        );
    }
}
