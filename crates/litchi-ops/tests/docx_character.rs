//! DOCX formatting aliases share one direct value across add, set and replay.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, Props};

const RUN: &str = "/body/p[1]/r[1]";

fn props<'a>(inputs: &[(&'a str, &'a str)]) -> Props<'a> {
    let mut props = Props::new();
    for &(name, value) in inputs {
        props.push(Key::wire(name), value);
    }
    props
}

fn assert_value(file: &File, path: &str, name: &str, value: &str) {
    let node = file.get(path).unwrap();
    let v = node.view().format().unwrap().find(|p| p.key() == name);
    assert_eq!(
        v.map(|v| v.to_string()).as_deref(),
        Some(value),
        "{path} {name}"
    );
}

fn sample() -> File {
    litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph")
                .with_props(props(&[
                    ("text", "x"),
                    ("font", "Arial"),
                    ("rtl", "true"),
                    ("vertAlign", "super"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file
}

#[test]
fn run_and_style_formatting_reopen_replay_and_undo() {
    let file = sample();
    assert_value(&file, RUN, "font.latin", "Arial");
    assert_value(&file, RUN, "font.ea", "Arial");
    assert_value(&file, RUN, "superscript", "true");
    let initial = file.to_bytes().unwrap();
    let values = [
        ("rtl", "false"),
        ("vertAlign", "subscript"),
        ("kern", "3277"),
        ("em", "underDot"),
        ("bdr", "single;8;112233;2"),
        ("fill", "#223344"),
        ("snapToGrid", "true"),
        ("specVanish", "false"),
    ];
    let commit = file
        .edit(|tx| {
            tx.set(RUN, props(&values))?;
            Ok(())
        })
        .unwrap();
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(initial, restored.to_bytes().unwrap());
    let mut file = commit.file().clone();
    let style = [
        ("rtl", "true"),
        ("vertAlign", "superscript"),
        ("shading", "#AAEEFF"),
        ("bidi", "false"),
        ("kinsoku", "false"),
        ("snapToGrid", "false"),
        ("wordWrap", "true"),
        ("autoSpaceDE", "true"),
        ("autoSpaceDN", "false"),
        ("overflowPunct", "true"),
        ("topLinePunct", "false"),
        ("suppressAutoHyphens", "true"),
        ("suppressLineNumbers", "false"),
    ];
    file = file
        .add(
            "/styles",
            NewNode::wire("style")
                .with_props(
                    props(&style)
                        .with(Key::wire("id"), "BodyFormat")
                        .with(Key::wire("name"), "Body Format")
                        .with(Key::wire("pbdr.bottom"), "single:6:#FF0000"),
                )
                .unwrap(),
        )
        .unwrap()
        .file;
    let bytes = file.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let dump = reopened.dump().unwrap();
    let replayed = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for f in [&reopened, replayed.file()] {
        for (path, keys) in [
            (RUN, values.as_slice()),
            ("/styles/BodyFormat", style.as_slice()),
        ] {
            for &(key, value) in keys {
                assert_value(f, path, key, value);
            }
            let before = f.to_bytes().unwrap();
            assert_eq!(
                f.set(path, props(keys)).unwrap().to_bytes().unwrap(),
                before
            );
        }
        assert_value(f, "/styles/BodyFormat", "pbdr.bottom", "single;6;FF0000;0");
    }
}

#[test]
fn conflicting_aliases_fail_atomically_in_both_orders() {
    let file = sample();
    let before = file.to_bytes().unwrap();
    for (a, b) in [
        (("rtl", "true"), ("direction", "ltr")),
        (("vertAlign", "super"), ("subscript", "true")),
        (("font", "Arial"), ("font.ea", "Other")),
        (("kern", "0"), ("KERN", "28")),
        (("shading", "clear;112233;auto"), ("fill", "#456789")),
    ] {
        for input in [[a, b], [b, a]] {
            assert!(file.set(RUN, props(&input)).is_err());
            assert!(
                file.add(
                    "/body/p[1]",
                    NewNode::wire("run").with_props(props(&input)).unwrap()
                )
                .is_err()
            );
        }
    }
    for bad in ["-1", "3278", "15pt"] {
        assert!(
            file.set(RUN, props(&[("rtl", "false"), ("kern", bad)]))
                .is_err()
        );
    }
    assert_eq!(before, file.to_bytes().unwrap());
}

#[test]
fn paragraph_font_reaches_each_run_and_an_empty_mark() {
    let file = sample()
        .add(
            "/body/p[1]",
            NewNode::wire("run")
                .prop(Key::wire("text"), "y")
                .prop(Key::wire("font.ea"), "Other"),
        )
        .unwrap()
        .file
        .add("/body", NewNode::wire("paragraph"))
        .unwrap()
        .file;
    let changed = file.set("/body > p", props(&[("font", "Arial")])).unwrap();
    for r in [RUN, "/body/p[1]/r[2]"] {
        for key in ["font.latin", "font.ea"] {
            assert_value(&changed, r, key, "Arial");
        }
    }
    assert_value(&changed, "/body/p[2]", "markRPr.font.ea", "Arial");
    let before = changed.to_bytes().unwrap();
    assert_eq!(
        changed
            .set("/body > p", props(&[("font", "Arial")]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    for input in [
        [("font", "A"), ("text", "new")],
        [("text", "new"), ("font", "A")],
    ] {
        let result = file.set("/body/p[2]", props(&input)).unwrap();
        assert_value(&result, "/body/p[2]/r[1]", "font.latin", "A");
    }
}

#[test]
fn patterned_shading_replays_and_clears() {
    let value = "pct25;FFFFFF;112233";
    let file = sample().set(RUN, props(&[("shading", value)])).unwrap();
    let dump = file.dump().unwrap();
    let out = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_value(out.file(), RUN, "shading", value);
    let cleared = file
        .set(
            RUN,
            Props::new().with(Key::wire("shading"), litchi_ops::PropValue::Null),
        )
        .unwrap();
    assert!(
        !cleared
            .get(RUN)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|prop| matches!(prop.key(), "fill" | "shading"))
    );
}
