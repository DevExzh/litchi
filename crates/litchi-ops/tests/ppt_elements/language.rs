use super::{NO_COMMENTS, NewNode, each_owner, eager, fixture, prop, reopen, text};
use litchi_ops::{Code, Key, props::wire_entries};

const POWERPOINT: &str = "microsoft-office/powerpoint/powerpoint-text-table.ppt";
const SHAPE: &str = "/slide[1]/shape[2]";
const JAPANESE: &str = "/slide[1]/shape[2]/paragraph[2]/run[2]";
const ARABIC: &str = "/slide[1]/shape[2]/paragraph[2]/run[3]";

#[test]
fn proofing_languages_survive_run_replacement_and_exact_undo() {
    each_owner(&fixture(POWERPOINT), |source| {
        assert_eq!(prop(&source, JAPANESE, "lang").as_deref(), Some("ja-JP"));
        assert_eq!(prop(&source, ARABIC, "lang").as_deref(), Some("ar-AE"));
        assert_eq!(prop(&source, SHAPE, "lang"), None);
        let original = source.to_bytes().unwrap();
        for (expected, fields) in [
            ("ja-JP", ["lang=ja-JP", "text=東京🌸"]),
            ("ja-JP", ["text=東京🌸", "lang=ja-JP"]),
            ("zh-CN", ["lang=zh-CN", "text=東京🌸"]),
            ("zh-CN", ["text=東京🌸", "lang=zh-CN"]),
        ] {
            let commit = source
                .edit(|edit| edit.set(JAPANESE, wire_entries(&fields[..])))
                .unwrap();
            let changed = reopen(commit.file());
            assert_eq!(text(&changed, JAPANESE), "東京🌸");
            assert_eq!(prop(&changed, JAPANESE, "lang").as_deref(), Some(expected));
            assert_eq!(prop(&changed, ARABIC, "lang").as_deref(), Some("ar-AE"));
            assert_eq!(text(&changed, ARABIC), text(&source, ARABIC));
            assert!(
                changed
                    .set(JAPANESE, wire_entries(&fields[..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == changed.to_bytes().unwrap()
            );
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == original
            );
        }
    });
}

#[test]
fn paragraph_selection_checks_every_language_before_applying_the_set() {
    use litchi_core::selector::{Path, Query, Scope};
    let query = || {
        Query::parse("paragraph")
            .unwrap()
            .into_owned()
            .with_scope(Scope::Path(Box::new(Path::parse(SHAPE).unwrap())))
    };
    let first = "/slide[1]/shape[2]/paragraph[1]";
    let source = eager(&fixture(POWERPOINT));
    let mixed = reopen(
        &source
            .set(first, wire_entries(&["lang=fr-FR"][..]))
            .unwrap(),
    );
    assert_eq!(prop(&mixed, SHAPE, "lang"), None);
    assert_eq!(prop(&mixed, JAPANESE, "lang").as_deref(), Some("ja-JP"));
    let change = ["lang=fr-FR", "bold=true"];
    let uniform = reopen(&mixed.set(query(), wire_entries(&change[..])).unwrap());
    for path in [SHAPE, first, JAPANESE, ARABIC] {
        assert_eq!(prop(&uniform, path, "lang").as_deref(), Some("fr-FR"));
    }
    assert!(
        uniform
            .set(query(), wire_entries(&change[..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == uniform.to_bytes().unwrap()
    );
}

#[test]
fn outline_and_new_textbox_keep_their_own_languages() {
    let source = eager(&fixture(NO_COMMENTS));
    let path = "/slide[1]/shape[1]";
    let second = "/slide[2]/shape[1]";
    let next = reopen(&source.set(path, wire_entries(&["lang=de-DE"][..])).unwrap());
    assert_eq!(prop(&next, path, "lang").as_deref(), Some("de-DE"));
    assert_eq!(text(&next, second), text(&source, second));
    assert_eq!(prop(&next, second, "lang"), prop(&source, second, "lang"));
    let added = next
        .add(
            "/slide[1]",
            NewNode::wire("textbox")
                .prop(Key::wire("width"), "3in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("text"), "中文🌐")
                .prop(Key::wire("lang"), "zh-CN"),
        )
        .unwrap();
    let path = added.path.to_string();
    let edited = reopen(&added.file);
    assert_eq!(prop(&edited, &path, "lang").as_deref(), Some("zh-CN"));
    assert!(
        edited
            .set(path.as_str(), wire_entries(&["lang=zh-CN"][..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == edited.to_bytes().unwrap()
    );
}

#[test]
fn invalid_or_unrepresentable_formats_never_publish_partial_edits() {
    let file = eager(&fixture(POWERPOINT));
    for fields in [
        ["lang=ja-JP", "LANG=de-DE"],
        ["lang=de-DE", "LANG=ja-JP"],
        ["text=Other", "lang=en-XX"],
        ["lang=en-US", "text="],
    ] {
        assert!(file.set(JAPANESE, wire_entries(&fields[..])).is_err());
    }
    for (path, field) in [
        (JAPANESE, "strike=true"),
        (SHAPE, "highlight=FF0000"),
        (SHAPE, "lineGradient=none"),
    ] {
        let e = file
            .set(path, wire_entries(&["lang=en-GB", field][..]))
            .unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedProperty);
        assert!(e.to_string().contains("97–2003"), "{e}");
    }
    assert_eq!(prop(&file, JAPANESE, "lang").as_deref(), Some("ja-JP"));
}
