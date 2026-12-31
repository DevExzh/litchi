use super::text;
use litchi_ops::{open_bytes, wire_props};

#[test]
fn hidden_text_does_not_take_a_share_of_the_replacement() {
    let mark = r"{\*\bkmkstart _GoBack}{\*\bkmkend _GoBack}";
    for object in [mark, r"{\pict\pngblip 89504e47}"] {
        for (left, right) in [
            ("Head", r"ing {\v internal remark}"),
            (r"{\v internal remark}Head", "ing"),
            (r"Head{\v internal remark}", "ing"),
        ] {
            let input = format!(r"{{\rtf1\ansi\pard\plain {left}{object}{right}\par Next\par}}");
            let file = open_bytes(input.as_bytes()).unwrap();
            let edit = file
                .set("/body/p[1]", wire_props! {"text"=>"Neuer langer Text"})
                .unwrap();
            let raw = String::from_utf8(edit.to_bytes().unwrap()).unwrap();
            let (before, after) = raw.split_once(object).unwrap();
            assert!(
                before.contains("Neue") && after.contains("r langer Text"),
                "{raw}"
            );
            assert_eq!(text(&edit, "/body/p[1]"), "Neuer langer Text");
            assert_eq!(text(&edit, "/body/p[2]"), "Next");
        }
    }
}

#[test]
fn a_bookmark_retains_the_plain_replacement_when_run_mapping_fails() {
    let mark = r"{\*\bkmkstart point}{\*\bkmkend point}";
    for tail in [r"ing\softline here", r"ing{\uc2\u8364 ?}"] {
        let input = format!(r"{{\rtf1\ansi\pard Head{mark}{tail}\par Next\par}}");
        let file = open_bytes(input.as_bytes()).unwrap();
        let edit = file
            .set("/body/p[1]", wire_props! {"text"=>"New text"})
            .unwrap();
        assert_eq!(text(&edit, "/body/p[1]"), "New text");
        assert!(
            String::from_utf8(edit.to_bytes().unwrap())
                .unwrap()
                .contains(mark)
        );
    }
}

#[test]
fn literal_bookmarked_runs_do_not_depend_on_mapping_other_paragraphs() {
    let mark = r"{\*\bkmkstart point}{\*\bkmkend point}";
    let input = format!(r"{{\rtf1\ansi\pard Head{mark}ing\par Other\softline paragraph\par}}");
    let file = open_bytes(input.as_bytes()).unwrap();
    let edit = file
        .set("/body/p[1]", wire_props! {"text"=>"Neuer langer Text"})
        .unwrap();
    let raw = String::from_utf8(edit.to_bytes().unwrap()).unwrap();
    let (before, after) = raw.split_once(mark).unwrap();
    assert!(
        before.contains("Neue") && after.contains("r langer Text"),
        "{raw}"
    );
    assert!(after.ends_with(r"\par Other\softline paragraph\par}"));
}

#[test]
fn a_bookmark_does_not_allow_flattening_a_custom_note_mark() {
    let input =
        br"{\rtf1\ansi\pard A{\*\bkmkstart p}{\*\bkmkend p}{\super *{\footnote * Note}}B\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    let error = file
        .set("/body/p[1]", wire_props! {"TeXt"=>"New text"})
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("TeXt"));
    assert!(error.message().contains("note"));
    assert_eq!(file.to_bytes().unwrap(), input);
}

#[test]
fn paragraph_text_preserves_an_explicit_note_reference() {
    use litchi_ops::BatchMode;
    for (bytes, value) in [
        (
            include_bytes!("../../../../test-data/rtf/repeated-deftab.rtf").as_slice(),
            "$New",
        ),
        (
            br"{\rtf1\ansi\ftnbj\pard A{\*\bkmkstart p}{\*\bkmkend p}{\super *{\footnote * Note}}B\par}".as_slice(),
            "Z*Rest",
        ),
    ] {
        let f = open_bytes(bytes).unwrap();
        let path = "/body/p[1]";
        let mut cmd = litchi_ops::BatchItem::new("set");
        cmd.path = Some(path.into());
        cmd.props = Some(litchi_ops::Props::from_wire([("text", value)]));
        let after = f.apply(&cmd).unwrap();
        assert_eq!(text(after.file(), path), value);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = f.batch([&cmd, &cmd], mode).unwrap();
            let output = result.file().to_bytes().unwrap();
            assert_eq!(output, after.file().to_bytes().unwrap());
            let reopened = open_bytes(output).unwrap();
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(&reopened)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}
