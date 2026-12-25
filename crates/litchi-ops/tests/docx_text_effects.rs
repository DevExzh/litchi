//! The Word 2010 text effects of runs: outline, fill, shadow, glow and
//! reflection, on every owner that takes run properties.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, Props};

const RUN: &str = "/body/p[1]/r[1]";
const VALUES: [(&str, &str, &str); 5] = [
    (
        "textOutline",
        "0.5pt;#FF0000",
        "2pt;accent1+lumMod75;dash;round",
    ),
    (
        "textFill",
        "#FF0000;#0000FF;90",
        "radial:#FFFFFF;accent2+alpha40",
    ),
    ("w14shadow", "#000000;4;45;3;40", "accent3;5;315;1.5;25"),
    ("w14glow", "#4472C4;8;75", "accent6;18;40"),
    ("w14reflection", "half", "35"),
];
const WORD: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data/TextEffects_InStyle.docx"
);

/// Compares files without printing them.
trait Digest {
    fn digest(&self) -> u64;
}

impl Digest for File {
    fn digest(&self) -> u64 {
        use std::hash::{DefaultHasher, Hash, Hasher};
        let mut hasher = DefaultHasher::new();
        self.to_bytes().unwrap().hash(&mut hasher);
        hasher.finish()
    }
}

fn props<'a>(inputs: &[(&'a str, &'a str)]) -> Props<'a> {
    let mut props = Props::new();
    for &(name, value) in inputs {
        props.push(Key::wire(name), value);
    }
    props
}

fn value(file: &File, path: &str, name: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let mut format = node.view().format().unwrap();
    format.find(|p| p.key() == name).map(|p| p.to_string())
}

fn add(file: &File, parent: &str, kind: &'static str, inputs: &[(&str, &str)]) -> File {
    let node = NewNode::wire(kind).with_props(props(inputs)).unwrap();
    file.add(parent, node).unwrap().file
}

fn sample() -> File {
    let file = litchi_ops::create(FileFormat::Docx).unwrap();
    add(
        &file,
        "/body",
        "paragraph",
        &[("text", "one two one"), ("bold", "true")],
    )
}

fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut text = String::new();
    std::io::Read::read_to_string(&mut archive.by_name(name).unwrap(), &mut text).unwrap();
    text
}

#[test]
fn a_run_takes_replaces_and_loses_each_effect() {
    let file = sample();
    let before = file.digest();
    for (key, first, second) in VALUES {
        let set = |file: &File, value: &str| file.set(RUN, props(&[(key, value)])).unwrap();
        let one = set(&file, first);
        assert_eq!(value(&one, RUN, key).as_deref(), Some(first));
        let bytes = one.digest();
        assert_eq!(set(&one, first).digest(), bytes, "{key}");
        let two = set(&one, second);
        assert_eq!(value(&two, RUN, key).as_deref(), Some(second));
        assert_eq!(set(&two, first).digest(), bytes, "{key}");
        for off in ["none", "false"] {
            assert_eq!(set(&two, off).digest(), before, "{key}");
        }
        let cleared = file.set(
            RUN,
            Props::new().with(Key::wire(key), litchi_ops::PropValue::Null),
        );
        assert_eq!(cleared.unwrap().digest(), before, "{key}");
        let commit = file
            .edit(|tx| {
                for value in [first, second, first] {
                    tx.set(RUN, props(&[(key, value)]))?;
                }
                Ok(())
            })
            .unwrap();
        assert_eq!(commit.file().digest(), bytes, "{key}");
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.digest(), before, "{key}");
    }
}

#[test]
fn effects_combine_with_other_properties_in_any_order() {
    let file = sample();
    let mut all: Vec<_> = VALUES
        .iter()
        .map(|(key, value, _)| (*key, *value))
        .collect();
    all.insert(0, ("italic", "true"));
    all.push(("color", "#00FF00"));
    all.push(("size", "20pt"));
    let forward = file.set(RUN, props(&all)).unwrap().digest();
    all.reverse();
    assert_eq!(file.set(RUN, props(&all)).unwrap().digest(), forward);
    let singly = all.iter().fold(file.clone(), |file, pair| {
        file.set(RUN, props(&[*pair])).unwrap()
    });
    assert_eq!(singly.digest(), forward);
}

#[test]
fn paragraphs_cells_styles_and_matches_take_effects() {
    let file = add(&sample(), "/body", "table", &[("rows", "1"), ("cols", "1")]);
    let file = file
        .set(
            "/body/tbl[1]/tr[1]/tc[1]",
            props(&[("text", "cell"), ("bold", "true")]),
        )
        .unwrap();
    for (key, first, _) in VALUES {
        let input = [(key, first)];
        let set = file.set("/body/p[1]", props(&input)).unwrap();
        assert_eq!(value(&set, RUN, key).as_deref(), Some(first));
        let cell = "/body/tbl[1]/tr[1]/tc[1]";
        let set = file.set(cell, props(&input)).unwrap();
        let run = "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]";
        assert_eq!(value(&set, run, key).as_deref(), Some(first), "{key}");
        assert_eq!(value(&set, RUN, key), None);
        let off = set.set(cell, props(&[(key, "none")])).unwrap();
        assert_eq!(off.digest(), file.digest(), "{key}");
        let found = file
            .set("/body", props(&[("find", "two"), input[0]]))
            .unwrap();
        assert_eq!(value(&found, RUN, key), None);
        assert_eq!(
            value(&found, "/body/p[1]/r[2]", key).as_deref(),
            Some(first)
        );
        let added = add(&file, "/body", "paragraph", &[("text", "new"), input[0]]);
        assert_eq!(
            value(&added, "/body/p[2]/r[1]", key).as_deref(),
            Some(first)
        );
        let added = add(&file, "/body/p[1]", "run", &[("text", "new"), input[0]]);
        assert_eq!(
            value(&added, "/body/p[1]/r[2]", key).as_deref(),
            Some(first)
        );
        let styled = add(&file, "/styles", "style", &[("id", "Loud"), input[0]]);
        assert_eq!(value(&styled, "/styles/Loud", key).as_deref(), Some(first));
        let plain = add(
            &file,
            "/styles",
            "style",
            &[("id", "Loud"), ("italic", "true")],
        );
        let set = plain.set("/styles/Loud", props(&input)).unwrap();
        assert_eq!(value(&set, "/styles/Loud", key).as_deref(), Some(first));
        let off = set.set("/styles/Loud", props(&[(key, "none")])).unwrap();
        assert_eq!(off.digest(), plain.digest(), "{key}");
    }
}

#[test]
fn an_effect_of_a_style_is_overridden_instead_of_removed() {
    let file = litchi_ops::open(WORD).unwrap();
    let before = file.digest();
    let run = "/body/p[1]/r[1]";
    let file = add(
        &file,
        "/body",
        "paragraph",
        &[("text", "plain"), ("bold", "true")],
    );
    let plain = "/body/p[2]/r[1]";
    for (key, first, _) in VALUES {
        let off = file.set(run, props(&[(key, "none")])).unwrap();
        let shown = if key == "textFill" { "#000000" } else { "none" };
        assert_eq!(value(&off, run, key).as_deref(), Some(shown), "{key}");
        let again = off.set(run, props(&[(key, "none")])).unwrap();
        assert_eq!(again.digest(), off.digest(), "{key}");
        // Another paragraph inherits nothing.
        let on = file.set(plain, props(&[(key, first)])).unwrap();
        let off = on.set(plain, props(&[(key, "none")])).unwrap();
        assert_eq!(off.digest(), file.digest(), "{key}");
        // Nor does a style that is not based on the one with the effect.
        let child = add(
            &file,
            "/styles",
            "style",
            &[("id", "Child"), ("basedOn", "TextEffectsStyle")],
        );
        let quiet = child.set("/styles/Child", props(&[(key, "none")])).unwrap();
        assert_eq!(
            value(&quiet, "/styles/Child", key).as_deref(),
            Some(shown),
            "{key}"
        );
        let styled = quiet
            .set("/body/p[2]", props(&[("style", "Child")]))
            .unwrap();
        let on = styled.set(plain, props(&[(key, first)])).unwrap();
        let off = on.set(plain, props(&[(key, "none")])).unwrap();
        if key != "textFill" {
            assert_eq!(off.digest(), styled.digest(), "{key}");
        }
    }
    // The values of the style read back and are kept by equal and other sets.
    let word = litchi_ops::open(WORD).unwrap();
    let style = "/styles/TextEffectsStyle";
    let stored: Vec<_> = VALUES
        .iter()
        .map(|(key, ..)| (*key, value(&word, style, key).expect(key)))
        .collect();
    let inputs: Vec<_> = stored
        .iter()
        .map(|(key, value)| (*key, value.as_str()))
        .collect();
    assert_eq!(
        inputs,
        [
            ("textOutline", "2pt;accent1+lumMod75+alpha60;round"),
            (
                "textFill",
                "radial:accent1+lumMod40+lumOff60+alpha90@0;accent1+lumMod95+lumOff5@46;accent1+lumMod60@100"
            ),
            ("w14shadow", "#000000;4;270;3;40"),
            ("w14glow", "accent2+satMod175;5;40"),
            ("w14reflection", "50"),
        ]
    );
    let same = word.set(style, props(&inputs)).unwrap();
    assert_eq!(same.digest(), before);
}

#[test]
fn dumps_replay_effects_and_name_what_they_leave_out() {
    let mut file = sample();
    for (index, (key, first, second)) in VALUES.into_iter().enumerate() {
        file = add(&file, "/body", "paragraph", &[("text", "a"), (key, first)]);
        file = add(
            &file,
            &format!("/body/p[{}]", index + 2),
            "run",
            &[("text", "b"), (key, second)],
        );
        if key != "textFill" {
            file = add(
                &file,
                "/body/p[1]",
                "run",
                &[("text", "off"), (key, "none")],
            );
        }
    }
    file = add(
        &file,
        "/styles",
        "style",
        &[("id", "Loud"), ("w14glow", "none"), ("textFill", "noFill")],
    );
    let replay = |file: &File| {
        let dump = file.dump().unwrap();
        let blank = litchi_ops::create(FileFormat::Docx).unwrap();
        let replayed = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        (dump.warnings().len(), replayed.file().clone())
    };
    let (warnings, replayed) = replay(&file);
    assert_eq!(warnings, 0);
    let main = "word/document.xml";
    let effects = |file: &File| -> Vec<String> {
        let xml = part(file, main);
        xml.split("<w14:")
            .skip(1)
            .map(|s| s.split('>').next().unwrap().to_owned())
            .collect()
    };
    assert_eq!(effects(&replayed), effects(&file));
    assert_eq!(
        value(&replayed, "/styles/Loud", "w14glow").as_deref(),
        Some("none")
    );
    assert_eq!(
        value(&replayed, "/styles/Loud", "textFill").as_deref(),
        Some("noFill")
    );
    // The shadow, reflection, outline and fill of the Word file state more
    // than their values say.
    let word = litchi_ops::open(WORD).unwrap();
    let (warnings, replayed) = replay(&word);
    assert!(warnings >= 4, "{warnings}");
    let style = "/styles/TextEffectsStyle";
    for (key, ..) in VALUES {
        assert_eq!(
            value(&replayed, style, key),
            value(&word, style, key),
            "{key}"
        );
    }
}

#[test]
fn wrong_and_repeated_effects_change_nothing() {
    let file = sample();
    for path in [RUN, "/body/p[1]"] {
        for (key, first, second) in VALUES {
            let error = file.set(path, props(&[(key, "bogus")])).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue, "{key}");
            assert_eq!(error.property_wire(), Some(key));
            let error = file
                .set(path, props(&[(key, first), (key, second)]))
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue, "{key}");
        }
    }
    let error = file
        .set(RUN, props(&[("textfill", "red+hueOff10")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("textfill"));
}

#[test]
fn headers_footers_and_notes_report_their_effects() {
    let mut file = sample();
    for (parent, kind) in [
        ("/", "header"),
        ("/", "footer"),
        ("/body/p[1]", "footnote"),
        ("/body/p[1]", "endnote"),
    ] {
        file = add(&file, parent, kind, &[("text", "part")]);
    }
    for part in [
        "/header[1]",
        "/footer[1]",
        "/footnotes/footnote[1]",
        "/endnotes/endnote[1]",
    ] {
        let run = format!("{part}/p[1]/r[1]");
        for (key, _, second) in VALUES {
            let set = file.set(&run, props(&[(key, second)])).unwrap();
            let read = value(&set, &run, key).expect(key);
            let again = set.set(&run, props(&[(key, &read)])).unwrap();
            assert_eq!(set.digest(), again.digest(), "{run} {key}");
        }
    }
}
