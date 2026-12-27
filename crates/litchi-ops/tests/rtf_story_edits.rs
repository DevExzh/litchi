//! Headers and footers of RTF documents: add, set, remove and dump.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchMode, Code, File, batch, create, open_bytes};

const PLAIN: &[u8] = br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\sectd\pard One\par Two\par}";
const SECTIONS: &[u8] =
    br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\sectd\pard A\par\sect\sectd\pard B\par}";

fn open(bytes: &[u8]) -> File {
    open_bytes(bytes.to_vec()).unwrap()
}

fn bytes(file: &File) -> Vec<u8> {
    file.to_bytes().unwrap()
}

fn source(file: &File) -> String {
    String::from_utf8(bytes(file)).unwrap()
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let view = node.view();
    let mut format = view.format().unwrap();
    format.find(|p| p.key() == key).map(|p| p.to_string())
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    node.view().text().unwrap().unwrap_or_default().into_owned()
}

fn commands(json: &str) -> Vec<litchi_ops::BatchItem<'_>> {
    batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap()
}

fn run(file: &File, json: &str) -> File {
    let result = file.batch(&commands(json), BatchMode::Atomic).unwrap();
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(bytes(&undone) == bytes(file));
    open(&bytes(result.file()))
}

fn refusal(file: &File, json: &str) -> (Code, Option<usize>) {
    let error = file.batch(&commands(json), BatchMode::Atomic).unwrap_err();
    (error.code(), error.item())
}

#[test]
fn headers_of_every_type_are_added_changed_and_removed() {
    let file = run(
        &open(PLAIN),
        r##"[
        {"command":"add","parent":"/","type":"header","props":{"text":"A {b} \\ é 😀 שלום ","field":"page","font":"Georgia","size":9,"color":"#FF0000","bold":true,"align":"center"}},
        {"command":"add","parent":"/body","type":"footer","props":{"type":"first","text":"First","direction":"rtl","italic":true}},
        {"command":"add","parent":"/section[1]","type":"footer","props":{"type":"even","field":"numpages"}}
    ]"##,
    );
    assert_eq!(text(&file, "/header[1]"), "A {b} \\ é 😀 שלום ");
    for (key, value) in [
        ("type", "default"),
        ("font", "Georgia"),
        ("size", "9pt"),
        ("color", "#FF0000"),
        ("bold", "true"),
        ("align", "center"),
    ] {
        assert_eq!(prop(&file, "/header[1]", key).as_deref(), Some(value));
    }
    assert_eq!(prop(&file, "/footer[1]", "type").as_deref(), Some("first"));
    assert_eq!(
        prop(&file, "/footer[1]/p[1]", "direction").as_deref(),
        Some("rtl")
    );
    let written = source(&file);
    assert!(written.contains(r"\facingp") && written.contains(r"\titlepg"));
    assert!(written.contains("NUMPAGES") && written.contains(r"{\footerl "));
    assert!(written.ends_with(r"\pard One\par Two\par}"));

    let edited = run(
        &file,
        r#"[
        {"command":"add","parent":"/footer[1]","type":"paragraph","props":{"text":"Second","align":"right"}},
        {"command":"add","parent":"/footer[1]/p[2]","type":"run","props":{"text":" run","bold":true}},
        {"command":"set","path":"/footer[1]/p[2]/r[1]","props":{"text":"Line"}},
        {"command":"set","path":"/footer[1]","props":{"size":"8pt","type":"default"}},
        {"command":"remove","path":"/header[1]"}
    ]"#,
    );
    assert!(edited.get("/header[1]").is_err());
    assert_eq!(text(&edited, "/footer[1]"), "First\nLine run");
    assert_eq!(
        prop(&edited, "/footer[1]", "type").as_deref(),
        Some("default")
    );
    assert_eq!(
        prop(&edited, "/footer[1]/p[2]/r[2]", "size").as_deref(),
        Some("8pt")
    );
    assert_eq!(
        prop(&edited, "/footer[1]/p[2]/r[2]", "bold").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&edited, "/footer[1]/p[2]/r[1]", "bold").as_deref(),
        Some("false")
    );
}

#[test]
fn reported_values_leave_the_file_unchanged() {
    let file = run(
        &open(PLAIN),
        r##"[{"command":"add","parent":"/","type":"header","props":{"text":"Top","font":"Georgia","color":"#010203","align":"right"}}]"##,
    );
    for key in [
        "text",
        "type",
        "font",
        "size",
        "bold",
        "italic",
        "color",
        "underline",
        "align",
    ] {
        let value = if key == "text" {
            text(&file, "/header[1]")
        } else {
            prop(&file, "/header[1]", key).unwrap()
        };
        let json =
            format!(r#"[{{"command":"set","path":"/header[1]","props":{{"{key}":"{value}"}}}}]"#);
        assert!(bytes(&run(&file, &json)) == bytes(&file), "{key}");
    }
}

#[test]
fn each_section_takes_its_own_headers() {
    let file = run(
        &open(SECTIONS),
        r#"[
        {"command":"add","parent":"/","type":"header","props":{"text":"last"}},
        {"command":"add","parent":"/section[1]","type":"header","props":{"text":"first section"}},
        {"command":"add","parent":"/section[2]","type":"footer","props":{"type":"first","text":"title"}}
    ]"#,
    );
    assert_eq!(text(&file, "/header[1]"), "first section");
    assert_eq!(text(&file, "/header[2]"), "last");
    assert_eq!(source(&file).matches(r"\titlepg").count(), 1);
    assert_eq!(
        prop(&file, "/section[1]", "titlePage").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&file, "/section[2]", "titlePage").as_deref(),
        Some("true")
    );
}

#[test]
fn refusals_name_the_item_and_change_nothing() {
    let file = run(
        &open(PLAIN),
        r#"[{"command":"add","parent":"/","type":"header","props":{"text":"Top"}},
            {"command":"add","parent":"/header[1]","type":"paragraph","props":{"text":"More"}}]"#,
    );
    let ok = r#"{"command":"set","path":"/header[1]/p[1]","props":{"text":"x"}}"#;
    for (item, code) in [
        (
            r#"{"command":"add","parent":"/","type":"header","props":{"text":"again"}}"#,
            Code::DuplicateName,
        ),
        (
            r#"{"command":"add","parent":"/","type":"header","props":{"type":"left"}}"#,
            Code::InvalidValue,
        ),
        (
            r#"{"command":"add","parent":"/","type":"footer","props":{"field":"seq"}}"#,
            Code::InvalidValue,
        ),
        (
            r#"{"command":"add","parent":"/","type":"footer","props":{"text":"x","width":"1in"}}"#,
            Code::UnsupportedProperty,
        ),
        (
            r#"{"command":"set","path":"/header[1]","props":{"text":"one"}}"#,
            Code::UnsupportedCapability,
        ),
        (
            r#"{"command":"set","path":"/header[1]","props":{"text":"one","bold":true}}"#,
            Code::UnsupportedProperty,
        ),
        (
            r#"{"command":"set","path":"/header[1]","props":{"field":"page"}}"#,
            Code::UnsupportedProperty,
        ),
        (
            r#"{"command":"add","parent":"/body/p[1]","type":"header","props":{"text":"x"}}"#,
            Code::UnsupportedCapability,
        ),
        (
            r#"{"command":"add","parent":"/header[1]","type":"table","props":{"rows":1,"cols":1}}"#,
            Code::UnsupportedType,
        ),
        (
            r#"{"command":"remove","path":"/footer[1]"}"#,
            Code::PathNotFound,
        ),
    ] {
        assert_eq!(
            refusal(&file, &format!("[{ok},{item}]")),
            (code, Some(1)),
            "{item}"
        );
    }
}

#[test]
fn warning_mode_skips_the_unsupported_key_only() {
    let file = open(PLAIN);
    let items = commands(
        r#"[{"command":"add","parent":"/","type":"header","props":{"text":"Top","width":"1in","bold":true}},
            {"command":"set","path":"/header[1]","props":{"width":"1in","italic":true}}]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let policy = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = file.batch_with(&items, &policy).unwrap();
        assert_eq!(text(result.file(), "/header[1]"), "Top");
        for key in ["bold", "italic"] {
            assert_eq!(
                prop(result.file(), "/header[1]", key).as_deref(),
                Some("true")
            );
        }
    }
}

#[test]
fn a_dump_rebuilds_headers_and_footers() {
    let file = run(
        &open(PLAIN),
        r##"[
        {"command":"add","parent":"/","type":"header","props":{"text":"Tëxt ","field":"page","color":"#FF0000","align":"center"}},
        {"command":"add","parent":"/header[1]","type":"paragraph","props":{"text":"second","font":"Georgia"}},
        {"command":"add","parent":"/","type":"footer","props":{"type":"even"}}
    ]"##,
    );
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let blank = create(FileFormat::Rtf).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let replay = open(&bytes(replay.file()));
    for path in ["/header[1]", "/header[1]/p[2]", "/footer[1]"] {
        assert_eq!(text(&replay, path), text(&file, path));
    }
    let json = |file: &File| serde_json::to_string(&file.dump().unwrap()).unwrap();
    assert_eq!(json(&replay), json(&file));
}

#[test]
fn long_headers_replay_without_deep_groups() {
    let mut json = String::from(
        r#"[{"command":"meta","dumpVersion":2},{"command":"add","parent":"/","type":"header","props":{"type":"default"}},{"command":"add","parent":"/header[1]","type":"paragraph","props":{"align":"right"}}"#,
    );
    for i in 0..600 {
        json.push_str(&format!(
            r#",{{"command":"add","parent":"/header[1]/p[1]","type":"run","props":{{"text":"r{i}","bold":{}}}}}"#,
            i % 2 == 0
        ));
    }
    json.push(']');
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank.batch(&commands(&json), BatchMode::Atomic).unwrap();
    assert!(text(result.file(), "/header[1]").ends_with("r598r599"));
}

#[test]
fn stories_of_a_source_with_raw_bytes_keep_their_places() {
    let bytes = b"{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0 Arial;}}\\sectd{\\header caf\xe9 top\\par}\\pard \xe9\xe9 one{\\super\\chftn}{\\footnote\\pard\\plain {\\super\\chftn} r\xe9sum\xe9} two\\par{\\cs1\\super \\chftn{\\footnote\\ftnalt\\pard last \xe9}}\\par}";
    let file = open(bytes);
    let change = |json: &str| {
        let result = file.batch(&commands(json), BatchMode::Atomic).unwrap();
        result.file().to_bytes().unwrap()
    };
    let removed = change(
        r#"[{"command":"remove","path":"/endnote[1]"},{"command":"remove","path":"/footnote[1]"},{"command":"remove","path":"/header[1]"}]"#,
    );
    let left = b"{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0 Arial;}}\\sectd\\pard \xe9\xe9 one{\\super} two\\par\\par}";
    assert_eq!(removed, left);
    let edited = change(
        r#"[{"command":"set","path":"/footnote[1]/p[1]/r[1]","props":{"bold":true}},{"command":"add","parent":"/","type":"header","props":{"type":"first","text":"new"}},{"command":"set","path":"/header[1]","props":{"text":"changed"}}]"#,
    );
    let edited = open_bytes(edited).unwrap();
    assert_eq!(text(&edited, "/header[1]"), "changed");
    assert_eq!(text(&edited, "/header[2]"), "new");
    assert_eq!(text(&edited, "/body/p[1]"), "\u{e9}\u{e9} one two");
    assert_eq!(text(&edited, "/endnote[1]"), "last \u{e9}");
}

#[test]
fn notes_of_the_document_are_edited_and_removed() {
    let source = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\sectd\pard One{\super\chftn{\footnote\pard\plain {\super\chftn} old}} two\par Three{\super\chftn{\footnote\ftnalt\pard\plain {\super\chftn} end}}\par}";
    let file = open(source);
    let change = |json: &str| {
        let result = file.batch(&commands(json), BatchMode::Atomic).unwrap();
        let undone = result.patch().inverse().apply(result.file()).unwrap();
        assert_eq!(bytes(&undone), source);
        open(&bytes(result.file()))
    };
    let edited = change(
        r#"[{"command":"set","path":"/footnote[1]","props":{"text":"new שלום 😀 {x}","italic":true,"align":"right"}},{"command":"add","parent":"/footnote[1]","type":"paragraph","props":{"text":"more"}}]"#,
    );
    assert_eq!(text(&edited, "/footnote[1]"), "new שלום 😀 {x}\nmore");
    assert_eq!(text(&edited, "/endnote[1]").trim(), "end");
    let removed = change(
        r#"[{"command":"remove","path":"/endnote[1]"},{"command":"remove","path":"/footnote[1]"}]"#,
    );
    let left = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\sectd\pard One two\par Three\par}";
    assert_eq!(bytes(&removed), left);
}

#[test]
fn a_header_with_an_empty_last_paragraph_is_edited_and_dumped() {
    let source = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\sectd{\header \pard\plain {Top}{\par \par }}\pard One\par}
";
    let file = open(source);
    assert_eq!(text(&file, "/header[1]"), "Top\n");
    assert_eq!(text(&file, "/header[1]/p[1]/r[1]"), "Top");
    let same = run(
        &file,
        r#"[{"command":"set","path":"/header[1]/p[1]/r[1]","props":{"text":"Top"}}]"#,
    );
    assert!(bytes(&same) == source);
    let edited = run(
        &file,
        r#"[{"command":"set","path":"/header[1]/p[1]/r[1]","props":{"text":"New","bold":true}}]"#,
    );
    assert_eq!(text(&edited, "/header[1]"), "New\n");
    let removed = run(&file, r#"[{"command":"remove","path":"/header[1]/p[2]"}]"#);
    assert_eq!(text(&removed, "/header[1]"), "Top");
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let replayed = create(FileFormat::Rtf).unwrap();
    let replayed = replayed.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(text(replayed.file(), "/header[1]"), "Top\n");
}

#[test]
fn new_headers_share_resources_until_a_nested_edit_needs_them() {
    let file = run(
        &open(SECTIONS),
        r##"[
        {"command":"add","parent":"/section[1]","type":"header","props":{"text":"One","font":"Georgia","color":"#010203"}},
        {"command":"add","parent":"/section[2]","type":"header","props":{"text":"Two","font":"Tahoma","color":"#040506"}},
        {"command":"add","parent":"/header[1]/p[1]","type":"run","props":{"text":"Three","font":"Tahoma","color":"#040506"}},
        {"command":"add","parent":"/section[1]","type":"footer","props":{"text":"Four","font":"Georgia","color":"#010203"}}
        ]"##,
    );
    for (path, font, color) in [
        ("/header[1]/p[1]/r[1]", "Georgia", "#010203"),
        ("/header[1]/p[1]/r[2]", "Tahoma", "#040506"),
        ("/header[2]", "Tahoma", "#040506"),
        ("/footer[1]", "Georgia", "#010203"),
    ] {
        assert_eq!(prop(&file, path, "font").as_deref(), Some(font));
        assert_eq!(prop(&file, path, "color").as_deref(), Some(color));
        assert_eq!(source(&file).matches(font).count(), 1);
    }
}

#[test]
fn long_header_runs_keep_their_paragraph_positions() {
    let mut input = String::from(r"{\rtf1\ansi{\header ");
    for i in 1..=65 {
        input.push_str(&format!(r"\pard P{i}{{\b end}}\par "));
    }
    input.push_str("}Body}");
    let file = open(input.as_bytes());
    let header = file.get("/header[1]").unwrap();
    assert_eq!(header.view().child_count().unwrap(), Some(65));
    assert_eq!(header.children().count(), 65);
    assert_eq!(file.get("/header[1]/p[33]").unwrap().children().count(), 2);
    for i in [65, 16, 17, 18, 1, 32, 33] {
        assert_eq!(
            text(&file, &format!("/header[1]/p[{i}]/r[1]")),
            format!("P{i}")
        );
    }
}

#[test]
fn large_replayable_stories_keep_their_formatting() {
    let run = "a".repeat(2_097_040);
    let story = format!(r"\pard {}\par ", "A".repeat(655)).repeat(4800);
    for (source, count) in [
        (
            format!(r"{{\rtf1\ansi {{\header Hi}}\pard\keepn {run}{{\b {run}}}}}"),
            7,
        ),
        (format!(r"{{\rtf1\ansi {{\header {story}}}Z}}"), 9604),
    ] {
        let file = open(source.as_bytes());
        let dump = file.dump().unwrap();
        assert_eq!(dump.items().len(), count);
        assert!(
            dump.items()
                .iter()
                .any(|item| item.kind.as_deref() == Some("header"))
        );
    }
}

#[test]
fn best_effort_replays_numbered_paragraphs_and_tables_as_one_body() {
    let blank = create(FileFormat::Rtf).unwrap();
    for source in [
        run(&open(br"{\rtf1\ansi\pard A\par\pard B\par}"),r#"[{"command":"set","path":"/body/p[1]","props":{"listStyle":"ordered","keepNext":true}}]"#),
        open(br"{\rtf1\ansi\trowd\trgaph108\trleft200\tblind-180\tblindtype3\cellx3080\pard\intbl abc\cell\row\pard end}"),
    ] {
        let dump=source.dump().unwrap();
        let atomic=blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let best=blank.batch(dump.items(), BatchMode::BestEffort).unwrap();
        assert!(best.value().iter().all(|r| matches!(r,litchi_ops::ItemResult::Applied(_))));
        assert!(bytes(best.file())==bytes(atomic.file()));
        assert_eq!(bytes(&best.patch().inverse().apply(best.file()).unwrap()),bytes(&blank));
    }
}

#[test]
fn best_effort_replay_recovers_a_bad_add_without_duplicating_its_neighbors() {
    let blank = create(FileFormat::Rtf).unwrap();
    let items = commands(
        r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"p","props":{"text":"first"}},
        {"command":"add","parent":"/body","type":"p","props":{"unknown":"bad"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"last"}}
    ]"#,
    );
    let best = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(&best.value()[2],litchi_ops::ItemResult::Failed(e) if e.item()==Some(2)));
    assert_eq!(best.file().text().unwrap().trim_end(), "first\nlast");
    assert_eq!(
        bytes(&best.patch().inverse().apply(best.file()).unwrap()),
        bytes(&blank)
    );
}

#[test]
fn long_story_runs_replay_on_both_sides_of_the_unicode_buffer_boundary() {
    let blank = create(FileFormat::Rtf).unwrap();
    for long in [
        "A".repeat(16_384),
        "A".repeat(16_385),
        "A".repeat(50_000),
        format!("{}é{}", "a".repeat(8192), "b".repeat(8192)),
    ] {
        let input = format!(
            r"{{\rtf1\ansi\ansicpg1252 {{\header {}}}Z}}",
            long.replace('é', r"\'e9")
        );
        let dump = open(input.as_bytes()).dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            assert_eq!(text(replay.file(), "/header[1]"), long);
            assert!(text(replay.file(), "/header[1]/p[1]/r[1]") == long);
        }
    }
}

#[test]
fn long_unicode_insertions_keep_the_returned_run_paths_editable() {
    let blank = create(FileFormat::Rtf).unwrap();
    for (n, suffix) in [(16384, "é"), (16383, "😀"), (32768, "表😀")] {
        let first = format!("{}{suffix}", "x".repeat(n));
        let json = r#"[
          {"command":"meta","dumpVersion":2},
          {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}},
          {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"FIRST"}},
          {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"Z","bold":true}}
        ]"#
        .replace("FIRST", &first);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let created = blank.batch(commands(&json), mode).unwrap();
            for (i, expected) in [(2, first.as_str()), (3, "Z")] {
                let litchi_ops::ItemResult::Applied(add) = &created.value()[i] else {
                    panic!("failed to insert run")
                };
                let path = add.path.as_ref().unwrap().to_string();
                assert!(text(created.file(), &path) == expected);
                let updated = run(
                    created.file(),
                    &format!(r#"[{{"command":"set","path":"{path}","props":{{"text":"Q"}}}}]"#),
                );
                assert_eq!(text(&updated, &path), "Q");
                assert_eq!(updated.get("/body/p[1]").unwrap().children().count(), 2);
            }
        }
    }
}

#[test]
fn replay_keeps_breaks_and_notes_after_the_entire_unicode_run() {
    let blank = create(FileFormat::Rtf).unwrap();
    for marker in [r"\line ", r"\page ", r"{\footnote Here}"] {
        let input = format!(
            r"{{\rtf1\ansi\ansicpg1252 \pard {}\'e9tail{marker}{{\b Z}}\par}}",
            "x".repeat(16384)
        );
        let original = open(input.as_bytes());
        let dump = original.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = blank.batch(dump.items(), mode).unwrap();
            let written = source(replay.file());
            let anchor = marker
                .trim_start_matches('{')
                .split_whitespace()
                .next()
                .unwrap();
            let at = written.find(anchor).unwrap();
            assert!(written[..at].contains(r"\u108 "), "{marker}");
            assert!(written[at..].contains(r"\u90 "), "{marker}");
        }
    }
}

#[test]
fn a_bad_add_never_detaches_the_runs_after_a_table() {
    use litchi_ops::ItemResult;
    let blank = create(FileFormat::Rtf).unwrap();
    let valid = commands(
        r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1,"data":"Cell"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"After"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"end","bold":true}}
    ]"#,
    );
    let expected = blank.batch(&valid, BatchMode::Atomic).unwrap();
    let invalid = commands(
        r#"[
        {"command":"add","parent":"/body","type":"table","props":{"rows":-1,"cols":1}},
        {"command":"add","parent":"/body/p[99]","type":"run","props":{"text":"bad"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"bogus"}},
        {"command":"add","parent":"/body"},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":""}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"A\nB"}}
    ]"#,
    );
    for policy in [Unsupported::Refuse, Unsupported::Warn] {
        let options = Options::new()
            .mode(BatchMode::BestEffort)
            .unsupported(policy);
        for bad in &invalid {
            for i in 1..=valid.len() {
                let mut items = valid.clone();
                items.insert(i, bad.clone());
                let result = blank.batch_with(&items, &options).unwrap();
                for (j, item) in result.value().iter().enumerate() {
                    if i == j {
                        assert!(matches!(item, ItemResult::Failed(e) if e.item()==Some(i)));
                    } else {
                        assert!(matches!(item, ItemResult::Applied(_)), "{i} {j} {item:?}");
                    }
                }
                assert!(bytes(result.file()) == bytes(expected.file()));
                assert!(
                    bytes(&result.patch().inverse().apply(result.file()).unwrap()) == bytes(&blank)
                );
            }
        }
    }
    for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for i in 1..valid.len() {
            let mut items = valid.clone();
            items[i].props = items[i]
                .props
                .take()
                .map(|p| p.with(litchi_ops::Key::wire("BadKey"), "x"));
            let result = blank.batch_with(&items, &options).unwrap();
            let ItemResult::Applied(item) = &result.value()[i] else {
                panic!("lost item {i}")
            };
            assert_eq!(item.warnings[0].property_wire(), Some("BadKey"));
            assert_eq!(item.warnings[0].item(), Some(i));
            assert!(bytes(result.file()) == bytes(expected.file()));
        }
    }
}

#[test]
fn long_literal_runs_leave_both_body_and_header_paths_editable() {
    let blank = create(FileFormat::Rtf).unwrap();
    let long = "x".repeat(65537);
    let json = r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"paragraph","props":{"align":"left"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"LONG"}},
        {"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"Z"}},
        {"command":"add","parent":"/","type":"header","props":{"type":"default"}},
        {"command":"add","parent":"/header[1]","type":"paragraph","props":{"align":"left"}},
        {"command":"add","parent":"/header[1]/p[1]","type":"run","props":{"text":"LONG"}},
        {"command":"add","parent":"/header[1]/p[1]","type":"run","props":{"text":"Z"}}
    ]"#
    .replace("LONG", &long);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = blank.batch(commands(&json), mode).unwrap();
        for i in [2, 3, 6, 7] {
            let litchi_ops::ItemResult::Applied(add) = &result.value()[i] else {
                panic!("missing literal run")
            };
            let path = add.path.as_ref().unwrap().to_string();
            assert!(text(result.file(), &path) == if i % 2 == 0 { &long } else { "Z" });
            let updated = result
                .file()
                .set(
                    path.as_str(),
                    litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "Q"),
                )
                .unwrap();
            assert_eq!(text(&updated, &path), "Q");
        }
    }
}

#[test]
fn best_effort_replay_charges_custom_staging_limits_per_command() {
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_staged_bytes(4096)
        .unwrap()
        .build()
        .unwrap();
    let options = Options::new()
        .mode(BatchMode::BestEffort)
        .edit_options(litchi_ops::EditOptions::new().semantic_limits(limits));
    let json = r#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"LONG"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"LONG"}}
    ]"#
    .replace("LONG", &"x".repeat(2200));
    let blank = create(FileFormat::Rtf).unwrap();
    let result = blank.batch_with(commands(&json), &options).unwrap();
    for p in ["/body/p[1]", "/body/p[2]"] {
        assert_eq!(text(result.file(), p).len(), 2200);
    }
}

#[test]
fn replacing_mixed_text_keeps_the_next_run_at_its_returned_path() {
    let source = open(br"{\rtf1\ansi\sectd{\header\pard H\par}\pard B\par}");
    for parent in ["/header[1]/p[1]", "/body/p[1]"] {
        let add = format!(
            r#"[
            {{"command":"add","parent":"{parent}","type":"run","props":{{"text":"{}é","italic":true}}}},
            {{"command":"add","parent":"{parent}","type":"run","props":{{"text":"Z","bold":true}}}}
        ]"#,
            "x".repeat(16384)
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let added = source.batch(commands(&add), mode).unwrap();
            let path = |i: usize| {
                let litchi_ops::ItemResult::Applied(item) = &added.value()[i] else {
                    panic!("addition failed")
                };
                item.path.as_ref().unwrap().to_string()
            };
            let (first, second) = (path(0), path(1));
            for value in [
                "a😀中b".to_owned(),
                "x".repeat(16384) + "à",
                "x".repeat(65537) + "à",
            ] {
                let change = format!(
                    r#"[
                    {{"command":"set","path":"{first}","props":{{"text":"{value}"}}}},
                    {{"command":"set","path":"{second}","props":{{"text":"Q"}}}}
                ]"#
                );
                let result = added.file().batch(commands(&change), mode).unwrap();
                let file = open(&bytes(result.file()));
                assert_eq!(file.get(parent).unwrap().children().count(), 3);
                assert!(text(&file, &first) == value);
                assert_eq!(text(&file, &second), "Q");
                assert_eq!(prop(&file, &second, "bold").as_deref(), Some("true"));
                assert!(
                    bytes(&result.patch().inverse().apply(result.file()).unwrap())
                        == bytes(added.file())
                );
            }
        }
    }
}

#[path = "rtf_story_edits/replay.rs"]
mod replay;
