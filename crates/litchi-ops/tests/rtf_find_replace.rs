//! RTF find/replace through `set` with `find=` and `replace=`:
//! one native run-text replacement per changed run, each run keeping
//! its character formatting; a cross-run match collapses into the run where
//! it starts.
#![cfg(feature = "rtf")]

use litchi_ops::{BatchItem, Code, File, Props, open_bytes};

const INPUT: &[u8] =
    br"{\rtf1\ansi{\fonttbl{\f0\fnil Example Sans;}}\f0 draft one, dra{\b ft two}\par Draft tail}";

fn find(file: &File, path: &str, props: Props<'_>) -> litchi_ops::Result<(File, Option<usize>)> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    let commit = file.apply(&item)?;
    Ok((commit.file().clone(), commit.value().matched()))
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .map(std::borrow::Cow::into_owned)
        .unwrap_or_default()
}

#[test]
fn matches_collapse_into_their_first_run() {
    let file = open_bytes(INPUT).unwrap();
    assert_eq!(text(&file, "/body/p[1]/r[2]"), "ft two");
    let (after, matched) = find(
        &file,
        "/",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "final"),
    )
    .unwrap();
    assert_eq!(matched, Some(2));
    assert_eq!(text(&after, "/body/p[1]"), "final one, final two");
    assert_eq!(text(&after, "/body/p[1]/r[1]"), "final one, final");
    assert_eq!(text(&after, "/body/p[1]/r[2]"), " two");
    assert_eq!(text(&after, "/body/p[2]"), "Draft tail");
    let reopened = open_bytes(after.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, "/body/p[1]"), "final one, final two");
    // Run scope, case folding and zero matches.
    let (_, matched) = find(
        &file,
        "/body/p[1]/r[2]",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "x"),
    )
    .unwrap();
    assert_eq!(matched, Some(0));
    let (_, matched) = find(
        &file,
        "/body",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "DRAFT")
            .with(litchi_ops::Key::wire("replace"), "x")
            .with(litchi_ops::Key::wire("matchCase"), false),
    )
    .unwrap();
    assert_eq!(matched, Some(3));
    let before = file.to_bytes().unwrap();
    let (after, matched) = find(
        &file,
        "/",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "absent")
            .with(litchi_ops::Key::wire("replace"), "x"),
    )
    .unwrap();
    assert_eq!(matched, Some(0));
    assert_eq!(after.to_bytes().unwrap(), before);
}

#[test]
fn formatting_is_refused() {
    let file = open_bytes(INPUT).unwrap();
    let error = find(
        &file,
        "/",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "x")
            .with(litchi_ops::Key::wire("bold"), true),
    )
    .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("bold"));
}

#[test]
fn empty_unicode_replacement_lets_equal_neighbors_join() {
    let bytes = br"{\rtf1\ansi\pard caf\u233? au lait{\b chaud}\par}";
    let source = open_bytes(bytes).unwrap();
    let (after, matched) = find(
        &source,
        "/body/p[1]",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "é")
            .with(litchi_ops::Key::wire("replace"), ""),
    )
    .unwrap();
    assert_eq!(matched, Some(1));
    let file = open_bytes(after.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&file, "/body/p[1]/r[1]"), "caf au lait");
    assert_eq!(text(&file, "/body/p[1]/r[2]"), "chaud");
    assert_eq!(file.query("r[bold=true]").unwrap().count(), 1);
    assert_eq!(source.to_bytes().unwrap(), bytes);
}

fn replace<'a>(path: &'a str, from: &'a str, to: &'a str) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([("find", from), ("replace", to)]));
    item
}

#[test]
fn cell_and_run_scopes_keep_word_boundaries_and_adjacent_bytes() {
    let bytes = br"{\rtf1\ansi\trowd\cellx1200\cellx2400\pard\intbl Pre{\b fix} fi{\i x}\par fix\cell fix\cell\row\pard fix\par}";
    let source = open_bytes(bytes.as_slice()).unwrap();
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    for (path, expected) in [
        ("/", 5),
        ("/body", 5),
        ("/body/tbl[1]", 4),
        ("/body/tbl[1]/tr[1]", 4),
        (cell, 3),
        ("/body/tbl[1]/tr[1]/tc[1]/p[1]", 2),
        ("/body/tbl[1]/tr[1]/tc[1]/p[1]/r[2]", 1),
    ] {
        let result = source.apply(replace(path, "fix", "ready")).unwrap();
        assert_eq!(result.value().matched(), Some(expected), "{path}");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
    let options = || {
        Props::new()
            .with(litchi_ops::Key::wire("find"), "FIX")
            .with(litchi_ops::Key::wire("replace"), "中")
            .with(litchi_ops::Key::wire("matchCase"), false)
            .with(litchi_ops::Key::wire("wholeWord"), true)
    };
    let (after, n) = find(&source, cell, options()).unwrap();
    assert_eq!(n, Some(2));
    assert_eq!(text(&after, cell), "Prefix 中\n中");
    let changed = String::from_utf8(after.to_bytes().unwrap()).unwrap();
    assert!(changed.contains(r"Pre{\b fix}"));
    assert!(changed.ends_with(r"\cell fix\cell\row\pard fix\par}"));
    let (same, n) = find(&source, &format!("{cell}/p[1]/r[2]"), options()).unwrap();
    assert_eq!(n, Some(0));
    assert_eq!(same.to_bytes().unwrap(), bytes);
}

#[test]
fn all_stories_share_one_count_and_undo() {
    let bytes = br"{\rtf1\ansi{\header dra{\b ft}\par}{\footer draft\par}\pard draft{\chftn{\footnote\chftn draft}}\par\trowd\cellx1800\pard\intbl draft\par\pard\intbl\itap2 draft\nestcell{\*\nesttableprops\trowd\cellx1700\nestrow}\pard\intbl\itap1 Tail\cell\row\pard End{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt draft}}}\par}";
    let f = open_bytes(bytes.as_slice()).unwrap();
    for (path, n) in [
        ("/", 7),
        ("/body", 4),
        ("/header[1]", 1),
        ("/footer[1]", 1),
        ("/footnote[1]", 1),
        ("/body/textbox[1]", 1),
        ("/body/tbl[1]/tr[1]/tc[1]", 2),
        ("/header[1]/p[1]", 1),
    ] {
        let result = f.apply(replace(path, "draft", "final")).unwrap();
        assert_eq!(result.value().matched(), Some(n), "{path}");
        let bytes_out = result.file().to_bytes().unwrap();
        assert_eq!(
            String::from_utf8_lossy(&bytes_out).matches("final").count(),
            n,
            "{path}"
        );
        let reopened = open_bytes(bytes_out).unwrap();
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
    let same = f.apply(replace("/", "draft", "draft")).unwrap();
    assert_eq!(same.value().matched(), Some(7));
    assert_eq!(same.file().to_bytes().unwrap(), bytes);
}

#[test]
fn word_nested_table_and_stories_round_trip_in_both_batch_modes() {
    use litchi_ops::{BatchMode, ItemResult};
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.rtf");
    let f = open_bytes(bytes.as_slice()).unwrap();
    let items = [
        replace("/", "HEADER_DEFAULT_002", "NewHead"),
        replace("/", "FOOTER_PAGE_002", "NewFoot"),
        replace("/endnote[1]", "ENDNOTE_TEXT_002", "NewNote"),
        replace("/body/tbl[1]/tr[4]/tc[4]", "N1", "NewInner"),
        replace("/body", "Apples", "Peaches"),
        replace("/body", "Peaches", "Apples"),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = f.batch(&items, mode).unwrap();
        for result in commit.value() {
            let ItemResult::Applied(item) = result else {
                panic!("{result:?}")
            };
            assert_eq!(item.matched(), Some(1));
        }
        let changed = commit.file().to_bytes().unwrap();
        let raw = String::from_utf8_lossy(&changed);
        for label in ["NewHead", "NewFoot", "NewNote", "NewInner", "Apples"] {
            assert!(raw.contains(label), "{label}");
        }
        let next = open_bytes(changed).unwrap();
        assert!(
            commit
                .patch()
                .inverse()
                .apply(&next)
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
}

#[test]
fn shape_with_legacy_result_counts_once() {
    let input = include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.rtf");
    let file = open_bytes(input.as_slice()).unwrap();
    let edited = file
        .apply(replace("/", "SHAPE_TEXTBOX_007", "Replacement"))
        .unwrap();
    assert_eq!(edited.value().matched(), Some(1));
    let raw = edited.file().to_bytes().unwrap();
    let value = String::from_utf8_lossy(&raw);
    assert_eq!(value.matches("Replacement").count(), 2);
    assert!(!value.contains("SHAPE_TEXTBOX_007"));
}

#[test]
fn unicode_shared_source_and_cell_selector() {
    let bytes = br"{\rtf1\ansi\trowd\cellx1200\cellx2400\intbl \u233?clair\cell abc\cell\row}";
    let source = open_bytes(bytes.as_slice()).unwrap();
    for (target, pattern, expected) in [
        ("/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]", "é", "Xclair"),
        ("/body/tbl[1]/tr[1]/tc[1]/p[1]/r[2]", "clair", "éX"),
        ("/body/tbl[1] tc > p > r", "éclair", "X"),
    ] {
        let result = source.apply(replace(target, pattern, "X")).unwrap();
        assert_eq!(result.value().matched(), Some(1), "{target}");
        assert_eq!(text(result.file(), "/body/tbl[1]/tr[1]/tc[1]"), expected);
    }
}

#[test]
fn new_table_warn_keeps_replacement_replay_and_undo() {
    use litchi_ops::{
        BatchMode, ItemResult, NewNode,
        batch::{Options, Unsupported},
        create,
    };
    let blank = create(litchi_core::FileFormat::Rtf).unwrap();
    let f = blank
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([("data", "Key,Value;Item,Key")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let path = "/body/tbl[1]";
    let mut cmd = replace(path, "Key", "Name");
    cmd.props = Some(
        cmd.props
            .take()
            .unwrap()
            .with(litchi_ops::Key::wire("BoLd"), true),
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    let applied = f.apply_with(&cmd, &warn).unwrap();
    assert_eq!(applied.value().matched(), Some(2));
    assert_eq!(applied.value().warnings[0].property_wire(), Some("BoLd"));
    let cell = "/body/tbl[1]/tr[2]/tc[2]";
    assert_eq!(text(applied.file(), cell), "Name");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = f.batch_with([&cmd], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(item) = &result.value()[0] else {
            panic!()
        };
        assert_eq!(item.matched(), Some(2));
        assert_eq!(item.warnings[0].property_wire(), Some("BoLd"));
        assert_eq!(text(result.file(), cell), "Name");
        let dump = result.file().dump().unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(text(replay.file(), cell), "Name");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            f.to_bytes().unwrap()
        );
    }
}

#[test]
fn matching_a_whole_word_across_runs_with_the_same_text_keeps_the_formatting() {
    let bytes = br"{\rtf1\ansi\pard {\b a}{\i b}\par\trowd\cellx1000\intbl {\b a}{\i b}\cell\row}";
    let f = open_bytes(bytes.as_slice()).unwrap();
    let edit = f.apply(replace("/", "ab", "ab")).unwrap();
    assert_eq!(edit.value().matched(), Some(2));
    assert_eq!(edit.file().to_bytes().unwrap(), bytes);
}

#[test]
fn table_search_includes_a_text_box_in_that_cell_only() {
    let bytes=br"{\rtf1\ansi\trowd\cellx1000\cellx2000\pard\intbl One{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt draft}}}\cell draft\cell\row\pard draft\par}";
    let f = open_bytes(bytes.as_slice()).unwrap();
    let edit = f
        .apply(replace("/body/tbl[1]/tr[1]/tc[1]", "draft", "final"))
        .unwrap();
    assert_eq!(edit.value().matched(), Some(1));
    let raw = edit.file().to_bytes().unwrap();
    assert!(raw.ends_with(br"\cell draft\cell\row\pard draft\par}"));
}

#[test]
fn a_story_find_skips_deletions_and_never_rewrites_an_insertion() {
    for body in [
        r"{\header Clean {\deleted gone}{\revised new} text\par}Body",
        r"Body{\chftn{\footnote\chftn Clean {\deleted gone}{\revised new} text}}",
        r"\trowd\cellx1800\intbl Clean {\deleted gone}{\revised new} text\cell\row",
        r"Body{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt Clean {\deleted gone}{\revised new} text}}}",
    ] {
        let bytes = format!(r"{{\rtf1\ansi{{\*\revtbl {{Ada;}}}}{body}\par}}");
        let file = open_bytes(bytes.as_bytes()).unwrap();
        let skipped = file.apply(replace("/", "gone", "x")).unwrap();
        assert_eq!(skipped.value().matched(), Some(0));
        let error = file.apply(replace("/", "new", "x")).unwrap_err();
        assert!(error.message().contains("tracked"), "{error}");
        assert_eq!(file.to_bytes().unwrap(), bytes.as_bytes());
        let updated = file.apply(replace("/", "Clean", "Edited")).unwrap();
        assert_eq!(updated.value().matched(), Some(1));
        let raw = updated.file().to_bytes().unwrap();
        assert!(String::from_utf8_lossy(&raw).contains(r"{\deleted gone}{\revised new}"));
    }
}

#[test]
fn cell_find_and_replace_stays_in_the_selected_story() {
    let src =
        br"{\rtf1\ansi Key\par\trowd\cellx1500\cellx3000\pard\intbl Key\par Key\cell Key\cell\row}";
    let f = open_bytes(src.as_slice()).unwrap();
    let first = "/body/tbl[1]/tr[1]/tc[1]";
    for (suffix, n) in [("", 2), ("/p[1]", 1), ("/p[1]/r[1]", 1)] {
        let path = format!("{first}{suffix}");
        let (next, count) = find(
            &f,
            &path,
            Props::from_wire([("find", "Key"), ("replace", "Longer")]),
        )
        .unwrap();
        assert_eq!(count, Some(n));
        assert_eq!(
            text(&next, first),
            if n == 2 {
                "Longer\nLonger"
            } else {
                "Longer\nKey"
            }
        );
        assert_eq!(text(&next, "/body/tbl[1]/tr[1]/tc[2]"), "Key");
        assert_eq!(text(&next, "/body/p[1]"), "Key");
        let (unchanged, matches) = find(
            &next,
            &path,
            Props::from_wire([("find", "missing"), ("replace", "X")]),
        )
        .unwrap();
        assert_eq!(matches, Some(0));
        assert_eq!(next.to_bytes().unwrap(), unchanged.to_bytes().unwrap());
    }
}

#[test]
fn inner_cell_paths_select_their_own_runs() {
    use litchi_ops::{BatchMode, ItemResult};
    let sample = br"{\rtf1\ansi\trowd\cellx5000\intbl N2\par\pard\intbl\itap2 N2\nestcell N{\b 2}\nestcell{\*\nesttableprops\itap2\trowd\cellx1500\cellx3000\nestrow}\pard\intbl\itap1 N2\cell\row}";
    for (bytes, outer, count) in [
        (sample.as_slice(), "/body/tbl[1]/tr[1]/tc[1]", 2),
        (
            include_bytes!("../../../test-data/microsoft-office/word/word-tables-layout.rtf")
                .as_slice(),
            "/body/tbl[1]/tr[4]/tc[4]",
            1,
        ),
    ] {
        let source = open_bytes(bytes).unwrap();
        let first = format!("{outer}/tbl[1]/tr[1]/tc[1]");
        let second = format!("{outer}/tbl[1]/tr[1]/tc[2]");
        // A missing inner run must never select the enclosing cell's run.
        let run = format!("{second}/p[1]/r[1]");
        let unavailable = source.get(&run).err().unwrap();
        let error = source.apply(replace(&run, "N2", "Changed")).unwrap_err();
        assert_eq!(error.code(), unavailable.code());
        assert!(source.to_bytes().unwrap() == bytes);
        for (suffix, n) in [
            ("/tbl[1]", count),
            ("/tbl[1]/tr[1]", count),
            ("/tbl[1]/tr[1]/tc[2]", 1),
        ] {
            let path = format!("{outer}{suffix}");
            let cmd = replace(&path, "N2", "Second");
            let next = source.apply(&cmd).unwrap();
            assert_eq!(next.value().matched(), Some(n), "{path}");
            assert_eq!(text(next.file(), &second), "Second");
            assert_eq!(text(next.file(), outer), text(&source, outer));
            if n == 1 {
                assert_eq!(text(next.file(), &first), text(&source, &first));
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = source.batch([&cmd], mode).unwrap();
                let ItemResult::Applied(item) = &result.value()[0] else {
                    panic!()
                };
                assert_eq!(item.matched(), Some(n));
                assert_eq!(
                    result.file().to_bytes().unwrap(),
                    next.file().to_bytes().unwrap()
                );
                let restored = result.patch().inverse().apply(result.file()).unwrap();
                assert!(restored.to_bytes().unwrap() == bytes);
            }
        }
    }
}

#[test]
fn shape_text_follows_changes_of_the_unicode_fallback_length() {
    let run = r"{\uc2\u20013\'d6\'d0 x}\u8364? draft";
    let start = r"{\rtf1\ansi\ansicpg936\deff0{\fonttbl{\f0 Arial;}}\uc1\pard Body";
    for shape in [
        format!(
            r"{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt\pard {run}\par}}}}}}"
        ),
        format!(
            r"{{\*\do\dobxcolumn\dobypara\dodhgt1\dptxbx{{\dptxbxtext\pard {run}\par}}\dpx0\dpy0\dpxsize900\dpysize900}}"
        ),
        format!(
            r"{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt\pard {run}\par}}}}{{\shprslt{{\*\do\dobxcolumn\dobypara\dodhgt1\dptxbx{{\dptxbxtext\pard {run}\par}}\dpx0\dpy0\dpxsize900\dpysize900}}}}}}"
        ),
    ] {
        let file = open_bytes(format!(r"{start}{shape}\par}}").into_bytes()).unwrap();
        assert_eq!(text(&file, "/body/textbox[1]").trim_end(), "中 x€ draft");
        let props = Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "final");
        let (after, matched) = find(&file, "/", props).unwrap();
        assert_eq!(matched, Some(1));
        assert_eq!(text(&after, "/body/textbox[1]").trim_end(), "中 x€ final");
        let bytes = after.to_bytes().unwrap();
        assert!(!String::from_utf8_lossy(&bytes).contains("draft"));
    }
}

#[test]
fn deleted_text_of_stories_and_shapes_is_not_searched() {
    let content = r"draft dr{\deleted DEL}aft {\deleted draft} end";
    let file = open_bytes(
        format!(
            concat!(
                r"{{\rtf1\ansi{{\header\pard {0}\par}}\pard Body{{\footnote\pard {0}}}",
                r"{{\shp{{\*\shpinst{{\sp{{\sn shapeType}}{{\sv 202}}}}{{\shptxt\pard {0}\par}}}}}}\par",
                r"\trowd\cellx3000\pard\intbl {0}\cell\row}}"
            ),
            content
        )
        .into_bytes(),
    )
    .unwrap();
    let props = Props::new()
        .with(litchi_ops::Key::wire("find"), "draft")
        .with(litchi_ops::Key::wire("replace"), "final");
    let (after, matched) = find(&file, "/", props).unwrap();
    assert_eq!(matched, Some(4));
    let bytes = String::from_utf8(after.to_bytes().unwrap()).unwrap();
    assert_eq!(bytes.matches(r"{\deleted DEL}aft").count(), 4);
    assert_eq!(bytes.matches(r"{\deleted draft}").count(), 4);
    assert_eq!(bytes.matches("final").count(), 4);
}

/// Reviewing one change must neither join text around another deletion for
/// the search nor keep it apart once that deletion is accepted.
#[test]
fn text_around_a_deletion_matches_only_after_the_review() {
    let word = r"al{\deleted\revauthdel1 XX}pha";
    let moved = r"al{\mvf\revauthdel1 XX}pha";
    let other = r" {\revised\revauth1 new}";
    // The position of a deletion counts line breaks, but no table text.
    let body = |text: &str| {
        format!(
            r"\pard \u233?ne\line two{{\b x}}\par\trowd\cellx3000\pard\intbl Cell\cell\row\pard {text}\par"
        )
    };
    let cell = |text: &str| format!(r"\trowd\cellx3000\pard\intbl {text}\cell\row\pard End\par");
    let header = |text: &str| format!(r"{{\header {text}\par}}\pard Body\par");
    let note =
        |text: &str| format!(r"\pard Body{{\super\chftn}}{{\footnote \chftn {text}\par}}\par");
    let matches = |file: &File, from: &'static str| {
        find(
            file,
            "/",
            Props::new()
                .with(litchi_ops::Key::wire("find"), from)
                .with(litchi_ops::Key::wire("replace"), "beta"),
        )
        .unwrap()
    };
    let review = |file: &File, path: &'static str, action: &'static str| {
        file.set(path, Props::from_wire([("action", action)]))
            .unwrap()
    };
    let places: [&dyn Fn(&str) -> String; 4] = [&body, &cell, &header, &note];
    for (place, place_text) in places.into_iter().enumerate() {
        for word in [word, moved] {
            let source = format!(
                r"{{\rtf1\ansi{{\*\revtbl {{Unknown;}}{{Ada;}}}}{}}}",
                place_text(&format!("{word}{other}"))
            );
            let file = open_bytes(source.as_bytes()).unwrap();
            for action in ["accept", "reject"] {
                let partly = review(&file, "/revision[2]", action);
                assert_eq!(partly.query("revision").unwrap().count(), 1);
                for from in ["alpha", "alXXpha", "XX"] {
                    let (_, matched) = matches(&partly, from);
                    assert_eq!(matched, Some(0), "{place} {action} {from}: {source}");
                }
            }
            for (action, from) in [("accept", "alpha"), ("reject", "alXXpha")] {
                let done = review(&file, "/revision", action);
                let (edited, matched) = matches(&done, from);
                assert_eq!(matched, Some(1), "{place} {action}: {source}");
                let raw = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
                assert!(raw.contains("beta") && !raw.contains("pha"), "{raw}");
            }
        }
    }
}
