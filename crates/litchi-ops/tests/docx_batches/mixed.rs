//! A single selector can match both a paragraph and a run, in either order.
use super::{BatchMode, Code, XML, applied, items, main_document_xml, open};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{File, Props};

fn check(file: &File, json: &str) -> File {
    let commands = items(json);
    let single = file.apply(&commands[0]).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file.batch(&commands, mode).unwrap();
        assert!(applied(&edit.value()[0]).changed);
        assert_eq!(
            edit.file().to_bytes().unwrap(),
            single.file().to_bytes().unwrap()
        );
        let original = edit.patch().inverse().apply(edit.file()).unwrap();
        assert_eq!(original.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
    single.into_file()
}

#[test]
fn paragraph_and_run_properties_resolve_at_their_own_level() {
    for file in [open(false), open(true)] {
        for props in [
            r#""direction":"rtl","bold":"true""#,
            r#""bold":"true","direction":"rtl""#,
        ] {
            let command = format!(
                r#"[{{"command":"set","path":"/body/r[text='tail'], p[2]","props":{{{props}}}}}]"#
            );
            let result = check(&file, &command);
            let xml = main_document_xml(&result);
            assert!(xml.contains("<w:r><w:t>FIRST_PRIVATE</w:t></w:r>"), "{xml}");
            assert_eq!(xml.matches("<w:bidi").count(), 1, "{xml}");
            assert_eq!(xml.matches("<w:rtl").count(), 1, "{xml}");
            assert_eq!(xml.matches("<w:b/").count(), 2, "{xml}");
            assert_eq!(check_noop(&result, &command), result.to_bytes().unwrap());
        }
        let both = check(
            &file,
            r#"[{"command":"set","path":"/body/p, r","props":{"direction":"rtl","italic":"true"}}]"#,
        );
        let xml = main_document_xml(&both);
        assert_eq!(xml.matches("<w:bidi").count(), 2, "{xml}");
        assert_eq!(xml.matches("<w:rtl").count(), 3, "{xml}");
        assert_eq!(xml.matches("<w:i/").count(), 3, "{xml}");
    }
}

fn check_noop(file: &File, json: &str) -> Vec<u8> {
    let edit = file.apply(&items(json)[0]).unwrap();
    assert!(!edit.value().changed);
    edit.file().to_bytes().unwrap()
}

#[test]
fn mixed_text_and_find_use_the_original_selection() {
    let file = open(false);
    let disjoint = check(
        &file,
        r#"[{"command":"set","path":"/body/p[1], r[text='second']","props":{"text":"New"}}]"#,
    );
    assert_eq!(disjoint.text().unwrap().trim(), "New\nNew");
    let found = check(
        &file,
        r#"[{"command":"set","path":"/body/p, r","props":{"find":"tail","bold":"true"}}]"#,
    );
    assert_eq!(main_document_xml(&found).matches("<w:b/").count(), 1);
    let commands = items(
        r#"[{"command":"set","path":"/body/p, r","props":{"color":"123456"}},{"command":"set","path":"/body/p, r","props":{"color":"654321"}},{"command":"set","path":"/body/p, r","props":{"color":"123456"}}]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&commands, mode).unwrap();
        assert!(commit.value().iter().all(|r| applied(r).changed));
        assert_eq!(
            main_document_xml(commit.file()).matches("123456").count(),
            3
        );
    }
}

#[test]
fn unsupported_properties_leave_the_other_assignments_intact_only_in_warning_mode() {
    let file = open(false);
    for (key, value) in [("aLiGn", "center"), ("CaPs", "true"), ("TeXt", "new")] {
        let command = format!(
            r#"[{{"command":"set","path":"/body/p, r","props":{{"italic":"true","{key}":"{value}"}}}}]"#
        );
        let items = items(&command);
        let err = file.apply(&items[0]).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let commit = file.batch_with(&items, &options).unwrap();
            assert_eq!(
                applied(&commit.value()[0]).warnings[0].property_wire(),
                Some(key)
            );
            assert_eq!(main_document_xml(commit.file()).matches("<w:i/").count(), 3);
        }
    }
    for props in [
        [("bold", "true"), ("BOLD", "true")],
        [("size", "garbage"), ("bold", "true")],
    ] {
        assert_eq!(
            file.set("/body/p, r", Props::from_wire(props))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    assert_eq!(main_document_xml(&file), XML);
}

#[test]
fn a_wrapped_run_uses_its_position_after_the_paragraph_edit() {
    let xml = XML.replace(
        "<w:r><w:t>second</w:t></w:r>",
        r#"<w:smartTag w:element="word"><w:r><w:t>second</w:t></w:r></w:smartTag>"#,
    );
    let file = litchi_ops::open_bytes(super::bytes_with_xml(&xml)).unwrap();
    let result = check(
        &file,
        r#"[{"command":"set","path":"/body/p[1], r[text='second']","props":{"bold":"true"}}]"#,
    );
    let xml = main_document_xml(&result);
    assert_eq!(xml.matches("<w:b/").count(), 3, "{xml}");
    assert!(xml.contains(r#"<w:smartTag w:element="word">"#));
}

#[test]
fn tracked_changes_cover_overlapping_runs_once() {
    let file = open(false);
    for path in ["/body/p, r", "/body/p[2], r[text='tail']"] {
        let result = check(
            &file,
            &format!(
                r#"[{{"command":"set","path":"{path}","props":{{"direction":"rtl","revision.author":"Ada"}}}}]"#
            ),
        );
        let xml = main_document_xml(&result);
        assert_eq!(
            xml.matches("<w:rPrChange").count(),
            if path.ends_with('r') { 3 } else { 1 },
            "{xml}"
        );
        let restored = result
            .set("/revision", Props::from_wire([("action", "reject")]))
            .unwrap();
        assert_eq!(restored.text().unwrap(), file.text().unwrap());
        assert!(!main_document_xml(&restored).contains("<w:rtl"));
    }
}

#[test]
fn tracking_cannot_silently_turn_a_wrapper_edit_into_an_untracked_change() {
    let xml = XML.replace(
        "<w:r><w:t>second</w:t></w:r>",
        r#"<w:smartTag w:element="word"><w:r><w:t>second</w:t></w:r></w:smartTag>"#,
    );
    let file = litchi_ops::open_bytes(super::bytes_with_xml(&xml)).unwrap();
    for props in [
        r#""bold":"true","ReVISION.author":"Ada""#,
        r#""ReVISION.author":"Ada","bold":"true""#,
    ] {
        let json = format!(
            r#"[{{"command":"set","path":"/body/p, r[text='second']","props":{{{props}}}}}]"#
        );
        let commands = items(&json);
        let error = file.apply(&commands[0]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("ReVISION.author"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with(&commands, &options).unwrap();
            let warning = &applied(&result.value()[0]).warnings[0];
            assert_eq!(warning.property_wire(), Some("ReVISION.author"));
            assert!(warning.message().contains("wrapper"));
            assert_eq!(result.file().to_bytes().unwrap(), file.to_bytes().unwrap());
        }
    }
}

#[test]
fn direct_and_wrapped_direction_changes_use_the_edited_paragraph_positions() {
    let xml = XML.replace(
        "<w:r><w:t>second</w:t></w:r>",
        r#"<w:smartTag w:element="word"><w:r><w:t>second</w:t></w:r></w:smartTag>"#,
    );
    let f = litchi_ops::open_bytes(super::bytes_with_xml(&xml)).unwrap();
    let props = Props::from_wire([("direction", "rtl")]);
    let separate = f
        .set("/body/p, p", props.clone())
        .unwrap()
        .set("/body/r, r", props)
        .unwrap();
    for path in ["/body/p, r", "/body/r, p"] {
        let result = check(
            &f,
            &format!(r#"[{{"command":"set","path":"{path}","props":{{"direction":"rtl"}}}}]"#),
        );
        assert_eq!(main_document_xml(&result), main_document_xml(&separate));
    }
}
