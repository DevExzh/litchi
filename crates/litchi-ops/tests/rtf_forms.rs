#![cfg(feature = "rtf")]
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, Props, open_bytes, view::Mode};

const WORD: &[u8] = include_bytes!("../../../test-data/microsoft-office/word/word-legacy-form.rtf");
const TEXT: &str = "/formfield[1]";
const CHECK: &str = "/formfield[2]";
const LIST: &str = "/formfield[3]";
const NEW: &[u8] = br"{\rtf1\ansi Start{\*\unknown untouched}{\field{\*\fldinst DATE}{\fldrslt today}}
{\field{\*\fldinst FORMTEXT {\*\formfield{\fftype0{\*\ffname T}}}}{\fldrslt {\b a}{\i b}}}
{\field{\*\fldinst FORMCHECKBOX {\*\formfield{\fftype1\ffdefres1}}}{\fldrslt }}
{\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres25\ffhaslistbox\ffdefres1{\*\ffl A}{\*\ffl B}}}}{\fldrslt stale}}end\par}";

fn cmd(path: &'static str, kv: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new(if kv.is_empty() { "remove" } else { "set" });
    item.path = Some(path.into());
    if !kv.is_empty() {
        item.props = Some(
            kv.iter()
                .fold(Props::new(), |p, &(k, v)| p.with(Key::wire(k), v)),
        );
    }
    item
}

fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn word_forms_and_companion_bookmarks() {
    let f = open_bytes(WORD).unwrap();
    assert_eq!(f.query("formfield").unwrap().count(), 3);
    assert_eq!(f.query("formfield[checked=true]").unwrap().count(), 1);
    assert_eq!(
        text(&f, "/formfield[@name=FixtureText010]"),
        "FORM_VALUE_010"
    );
    assert_eq!(prop(&f, CHECK, "default"), "true");
    assert_eq!(text(&f, LIST), "OPTION_A_010");
    assert!(
        f.view(Mode::Forms)
            .unwrap()
            .contains("dropdown FixtureDropdown010 OPTION_A_010")
    );
    let filled = f
        .batch(
            [
                cmd(TEXT, &[("text", "Filled")]),
                cmd(CHECK, &[("checked", "false")]),
                cmd(LIST, &[("result", "1")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(text(filled.file(), TEXT), "Filled");
    assert_eq!(text(filled.file(), LIST), "OPTION_B_010");
    assert_eq!(
        filled
            .patch()
            .inverse()
            .apply(filled.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        WORD
    );
    assert_eq!(
        f.apply(cmd(LIST, &[("name", "Other")])).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    assert_eq!(
        f.apply(cmd(LIST, &[])).unwrap_err().code(),
        Code::DocumentProtected
    );
    let unlocked = std::str::from_utf8(WORD)
        .unwrap()
        .replace(r"\enforceprot1", r"\enforceprot0");
    let f = open_bytes(unlocked.as_bytes()).unwrap();
    let commands = [
        cmd(TEXT, &[("name", "NewText"), ("value", "A{é}β")]),
        cmd(CHECK, &[("checked", "false")]),
        cmd(
            LIST,
            &[
                ("items", "East,West"),
                ("result", "1"),
                ("enabled", "false"),
            ],
        ),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = f.batch(&commands, mode).unwrap();
        let g = open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(text(&g, "/formfield[@name=NewText]"), "A{é}β");
        assert!(g.get("/bookmark[@name=NewText]").is_ok());
        assert_eq!(prop(&g, TEXT, "default"), "FORM_VALUE_010");
        assert_eq!(prop(&g, CHECK, "checked"), "false");
        assert_eq!(prop(&g, LIST, "enabled"), "false");
        assert_eq!(text(&g, LIST), "West");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(&g)
                .unwrap()
                .to_bytes()
                .unwrap(),
            unlocked.as_bytes()
        );
        assert_eq!(
            g.batch(&commands, mode).unwrap().file().to_bytes().unwrap(),
            g.to_bytes().unwrap()
        );
        let removed = g
            .batch([cmd(TEXT, &[]), cmd(TEXT, &[]), cmd(TEXT, &[])], mode)
            .unwrap();
        assert_eq!(removed.file().query("formfield").unwrap().count(), 0);
        assert_eq!(removed.file().query("bookmark").unwrap().count(), 0);
        assert!(
            removed
                .file()
                .view(Mode::Text)
                .unwrap()
                .contains("END_FORM_010")
        );
        assert_eq!(
            removed
                .patch()
                .inverse()
                .apply(removed.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            g.to_bytes().unwrap()
        );
    }
}

#[test]
fn setting_an_effective_default_and_editing_split_results() {
    let f = open_bytes(NEW).unwrap();
    assert_eq!(prop(&f, CHECK, "checked"), "false");
    assert_eq!(prop(&f, LIST, "result"), "1");
    assert_eq!(text(&f, LIST), "B");
    assert_eq!(
        f.apply(cmd(CHECK, &[("checked", "false")]))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        NEW
    );
    let fixed = f.apply(cmd(LIST, &[("result", "1")])).unwrap();
    assert!(fixed.file().view(Mode::Text).unwrap().contains("Bend"));
    assert_eq!(
        fixed
            .file()
            .apply(cmd(LIST, &[("text", "B")]))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        fixed.file().to_bytes().unwrap()
    );
    for kv in [
        [("items", "B,C"), ("text", "B")],
        [("text", "B"), ("items", "B,C")],
    ] {
        let changed = f.apply(cmd(LIST, &kv)).unwrap();
        assert_eq!(prop(changed.file(), LIST, "result"), "0");
        assert!(changed.file().view(Mode::Text).unwrap().contains("Bend"));
    }
    let next = f.apply(cmd(TEXT, &[("text", "A\\B")])).unwrap();
    let bytes = next.file().to_bytes().unwrap();
    let s = std::str::from_utf8(&bytes).unwrap();
    assert!(s.contains(r"{\*\unknown untouched}"));
    assert!(s.contains(r"{\b {\uc1 A\\B}}{\i }"));
    assert_eq!(text(next.file(), "/field[1]"), "today");
    assert_eq!(
        f.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("/formfield"))
            .count(),
        1
    );
}
#[test]
fn invalid_selections_and_conflicts_are_atomic() {
    let f = open_bytes(NEW).unwrap();
    for kv in [
        [("result", "1"), ("text", "A")],
        [("text", "A"), ("result", "1")],
        [("result", "4"), ("enabled", "false")],
        [("text", "A"), ("value", "B")],
    ] {
        let err = f.apply(cmd(LIST, &kv)).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue, "{err}");
    }
    assert_eq!(f.to_bytes().unwrap(), NEW);
}

#[test]
fn opaque_result_groups_and_wrapping_bookmarks() {
    let src=br"{\rtf1\ansi X{\*\bkmkstart T}{\field{\*\fldinst FORMTEXT {\*\formfield{\fftype0{\*\ffname T}}}}{\fldrslt A{\*\unknown private}B}}{\*\bkmkend T}Y\par}";
    let f = open_bytes(src).unwrap();
    assert_eq!(text(&f, TEXT), "AB");
    let updated = f
        .apply(cmd(TEXT, &[("text", "New"), ("name", "NewName")]))
        .unwrap();
    let g = updated.file();
    assert_eq!(text(g, "/bookmark[@name=NewName]"), "New");
    assert!(
        String::from_utf8(g.to_bytes().unwrap())
            .unwrap()
            .contains(r"{\*\unknown private}")
    );
    let empty = g.remove(TEXT).unwrap();
    assert_eq!(empty.to_bytes().unwrap(), br"{\rtf1\ansi XY\par}");
}

#[test]
fn a_locked_field_stays_locked_when_enabled() {
    let src=br"{\rtf1\ansi {\field\fldlock{\*\fldinst FORMTEXT {\*\formfield{\fftype0\ffprot}}}{\fldrslt A}}\par}";
    let f = open_bytes(src).unwrap();
    for props in [
        [("text", "New"), ("enabled", "true")],
        [("enabled", "true"), ("text", "New")],
    ] {
        assert_eq!(
            f.apply(cmd(TEXT, &props)).unwrap_err().code(),
            Code::UnsupportedProperty
        );
    }
    assert_eq!(
        f.apply(cmd(TEXT, &[("enabled", "false")]))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        src
    );
}

#[test]
fn warn_skips_only_the_named_setting() {
    use litchi_ops::batch::{Options, Unsupported};
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (source, path, skip, keep) in [
        (WORD, TEXT, ("nAMe", "Label"), ("value", "Changed")),
        (WORD, LIST, ("iTEms", "X,Y"), ("result", "1")),
        (NEW, TEXT, ("ResULT", "1"), ("name", "City")),
        (NEW, CHECK, ("vaLue", "data"), ("checked", "true")),
    ] {
        let file = open_bytes(source).unwrap();
        let change = cmd(path, &[skip, keep]);
        let expect = file
            .apply(cmd(path, &[keep]))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap();
        let one = file.apply_with(&change, &warn).unwrap();
        assert_eq!(one.value().warnings[0].property_wire(), Some(skip.0));
        assert_eq!(one.file().to_bytes().unwrap(), expect);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let all = file.batch_with([&change], &warn.mode(mode)).unwrap();
            let litchi_ops::ItemResult::Applied(ok) = &all.value()[0] else {
                panic!("{skip:?}")
            };
            assert_eq!(ok.warnings[0].property_wire(), Some(skip.0));
            assert_eq!(all.file().to_bytes().unwrap(), expect);
        }
    }
}

#[test]
fn values_follow_earlier_edits_in_both_batch_modes() {
    let f = open_bytes(NEW).unwrap();
    let steps = [
        cmd(TEXT, &[("name", "Other"), ("text", "First")]),
        cmd(TEXT, &[("name", "T"), ("text", "ab")]),
        cmd(CHECK, &[("checked", "true")]),
        cmd(CHECK, &[("checked", "false")]),
        cmd(
            LIST,
            &[("result", "0"), ("items", "C,D"), ("enabled", "false")],
        ),
        cmd(
            LIST,
            &[("items", "A,B"), ("enabled", "true"), ("result", "1")],
        ),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let changed = f.batch(&steps, mode).unwrap();
        let file = changed.file();
        assert_eq!(text(file, "/formfield[T]"), "ab");
        assert_eq!(prop(file, CHECK, "checked"), "false");
        assert_eq!(prop(file, LIST, "enabled"), "true");
        assert_eq!(text(file, LIST), "B");
        assert_eq!(
            changed
                .patch()
                .inverse()
                .apply(file)
                .unwrap()
                .to_bytes()
                .unwrap(),
            NEW
        );
    }
}
