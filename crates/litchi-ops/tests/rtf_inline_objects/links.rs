use super::*;

#[path = "links/destinations.rs"]
mod destinations;

const RICH: &[u8] = br#"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red18\green52\blue86;}\pard A{\field{\*\fldinst {\lang1033 HYPERLINK "https://old" \\l "One" \\o "tip" \\t "frame" }}{\fldrslt {\cf1\b\uldb\fs30 Site}{\b0 Name}}}B{\*\extra untouched}\par}"#;

fn set(props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut cmd = BatchItem::new("set");
    cmd.path = Some(LINK.into());
    cmd.props = Some(props.iter().map(|&(k, v)| (Key::wire(k), v)).collect());
    cmd
}

#[test]
fn targets_and_all_result_runs_change_together() {
    let before = open_bytes(RICH).unwrap();
    assert_eq!(property(&before, LINK, "color"), "#123456");
    assert_eq!(property(&before, LINK, "docLocation"), "One");
    assert_eq!(property(&before, LINK, "underline"), "double");
    let mut props = [
        ("url", "https://new"),
        ("docLocation", "Two"),
        ("font", "Courier New"),
        ("size", "13pt"),
        ("bold", "true"),
        ("italic", "true"),
        ("color", "#AB3456"),
        ("underline", "single"),
    ];
    let edited = before.apply(set(&props)).unwrap();
    let after = edited.file();
    for (k, v) in props {
        assert_eq!(property(after, LINK, k), v, "{k}");
    }
    assert_eq!(
        after.query("hyperlink[docLocation=Two]").unwrap().count(),
        1
    );
    let output = after.to_bytes().unwrap();
    let raw = std::str::from_utf8(&output).unwrap();
    assert!(raw.contains(r#"\\o "tip" \\t "frame" "#), "{raw}");
    assert!(raw.contains(r"B{\*\extra untouched}"));
    let native = litchi_rtf::Package::from_bytes(&output).unwrap();
    assert_eq!(
        native
            .hyperlink_formats(0)
            .map(|f| f.bold())
            .collect::<Vec<_>>(),
        [Some(true), Some(true)]
    );
    props.reverse();
    assert_eq!(
        before
            .apply(set(&props))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        output
    );
    assert_eq!(
        after.apply(set(&props)).unwrap().file().to_bytes().unwrap(),
        output
    );
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(after)
            .unwrap()
            .to_bytes()
            .unwrap(),
        RICH
    );
}

#[test]
fn formatted_link_replays_and_tracks_staged_values() {
    let before = open_bytes(br"{\rtf1\ansi\pard A\par}").unwrap();
    let a = [
        ("url", "https://example.org"),
        ("docLocation", "One"),
        ("font", "Arial"),
        ("size", "15pt"),
        ("bold", "true"),
        ("italic", "true"),
        ("color", "#123456"),
        ("underline", "double"),
        ("text", "Go"),
    ];
    let b = [
        ("url", "https://other.org"),
        ("docLocation", "Two"),
        ("font", "Courier New"),
        ("size", "11pt"),
        ("bold", "false"),
        ("italic", "false"),
        ("color", "#654321"),
        ("underline", "none"),
        ("text", "Visit"),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = before
            .batch([item("hyperlink", &a), set(&b), set(&a), set(&a)], mode)
            .unwrap();
        let dump = result.file().dump().unwrap();
        let replay = litchi_ops::create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for file in [result.file(), replay.file()] {
            for (k, v) in a {
                if k == "text" {
                    assert_eq!(file.get(LINK).unwrap().view().text().unwrap().unwrap(), v);
                } else {
                    assert_eq!(property(file, LINK, k), v, "{k}");
                }
            }
        }
    }
}

#[test]
#[cfg(all(feature = "conversion", feature = "docx"))]
fn converted_hyperlink_keeps_its_color() {
    let file = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("p").prop(Key::wire("text"), "Before"),
        )
        .unwrap()
        .file;
    let link = file
        .apply(item(
            "hyperlink",
            &[
                ("url", "https://example.org/link"),
                ("text", "Visit"),
                ("color", "#C000A0"),
            ],
        ))
        .unwrap();
    let data = link.file().convert_to(FileFormat::Rtf).unwrap().output;
    let rtf = open_bytes(data).unwrap();
    assert_eq!(property(&rtf, LINK, "color"), "#C000A0");
}

#[test]
fn warnings_keep_the_spelled_key_and_the_other_edit() {
    let source = open_bytes(RICH).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [
        ("cOlor", "#11223380"),
        ("aNchor", "Target"),
        ("ToolTip", "Next"),
        ("tgtFrame", "Window"),
        ("fOnt", "a;b"),
        ("docLOCATION", "a\nb"),
        ("teXT", "a\nb"),
    ] {
        let cmd = set(&[(key, value), ("url", "https://new")]);
        let once = source.apply_with(&cmd, &warn).unwrap();
        assert_eq!(once.value().warnings[0].property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = source.batch_with([&cmd], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(ok) = &result.value()[0] else {
                panic!("{key}")
            };
            assert_eq!(ok.warnings[0].property_wire(), Some(key));
            assert_eq!(property(result.file(), LINK, "url"), "https://new");
        }
    }
}

#[test]
fn insert_a_missing_operand_and_keep_the_rest_of_the_field() {
    let bytes=br#"{\rtf1\ansi\pard X{\field{\*\fldinst HYPERLINK \\l "Here" \\o "tip" {\*\extra opaque}}{\fldrslt }}\par}"#;
    let before = open_bytes(bytes).unwrap();
    let after = before
        .apply(set(&[
            ("url", "https://example.org/test"),
            ("text", "Visit"),
            ("underline", "true"),
        ]))
        .unwrap();
    assert_eq!(property(after.file(), LINK, "docLocation"), "Here");
    assert_eq!(property(after.file(), LINK, "underline"), "single");
    let data = after.file().to_bytes().unwrap();
    let raw = std::str::from_utf8(&data).unwrap();
    assert!(
        raw.contains(
            r#"HYPERLINK "https://example.org/test" \\l "Here" \\o "tip" {\*\extra opaque}"#
        ),
        "{raw}"
    );
    let plain = open_bytes(
        br#"{\rtf1\ansi\pard X{\field{\*\fldinst HYPERLINK "link" \\n}{\fldrslt click}}\par}"#,
    )
    .unwrap();
    let edited = plain
        .apply(set(&[("docLocation", "Part"), ("underline", "dashdot")]))
        .unwrap();
    assert_eq!(property(edited.file(), LINK, "docLocation"), "Part");
    assert_eq!(property(edited.file(), LINK, "underline"), "dotDash");
}

#[test]
fn equal_targets_preserve_word_cache_and_changed_targets_invalidate_it() {
    let raw=br#"{\rtf1\ansi\pard X{\field{\*\fldinst HYPERLINK \\l "Test"{\*\datafield 08d0c9ea79f9bace118c8200aa004ba90b02000000080000000500000054006500730074000000}}{\fldrslt here}}\par}"#;
    let file = open_bytes(raw).unwrap();
    let set_target = |v| set(&[("docLocation", v)]);
    assert_eq!(
        file.apply(set_target("Test"))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        raw
    );
    let edited = file.apply(set_target("New")).unwrap();
    assert!(
        !std::str::from_utf8(&edited.file().to_bytes().unwrap())
            .unwrap()
            .contains("datafield")
    );
    let stale = std::str::from_utf8(raw)
        .unwrap()
        .replace("540065", "460065");
    let fixed = open_bytes(stale.as_bytes())
        .unwrap()
        .apply(set_target("Test"))
        .unwrap();
    assert!(
        !std::str::from_utf8(&fixed.file().to_bytes().unwrap())
            .unwrap()
            .contains("datafield")
    );
}

#[test]
fn formatting_does_not_displace_a_replayable_link() {
    let label = "x".repeat(32_496);
    let body =
        format!(r#"{{\field{{\*\fldinst HYPERLINK "link"}}{{\fldrslt \b\i\uldb\fs30 {label}}}}}"#)
            .repeat(64);
    let file = open_bytes(format!(r"{{\rtf1\ansi\pard X{body}\par}}").into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.file().query("hyperlink").unwrap().count(), 64);
    }
}

#[test]
fn a_selection_checks_each_link_and_conflicts_are_atomic() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let before=open_bytes(br#"{\rtf1\ansi\pard {\field{\*\fldinst HYPERLINK "same"}{\fldrslt\b First}}{\field{\*\fldinst HYPERLINK "other"}{\fldrslt\b0 Second}}\par}"#).unwrap();
    let all = Query::parse("hyperlink")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/").unwrap())));
    let after = before
        .set(all, wire_props! {"url"=>"same","bold"=>true})
        .unwrap();
    assert_eq!(
        after
            .query("hyperlink[url=same][bold=true]")
            .unwrap()
            .count(),
        2
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    let repeated = set(&[("url", "http://one"), ("URL", "http://two")]);
    assert_eq!(
        before.apply_with(&repeated, &warn).unwrap_err().code(),
        Code::InvalidArgument
    );
    let mut oversized = set(&[]);
    oversized.props = Some(
        wire_props! {"url"=>"short","DocLocation"=>"x".repeat(65_536)}
            .into_iter()
            .collect(),
    );
    let edited = before.apply_with(oversized, &warn).unwrap();
    assert_eq!(
        edited.value().warnings[0].property_wire(),
        Some("DocLocation")
    );
    assert_eq!(property(edited.file(), LINK, "url"), "short");
}

#[path = "links/admission.rs"]
mod admission;

#[path = "links/cache.rs"]
mod cache;

#[path = "links/budget.rs"]
mod budget;

#[path = "links/loss.rs"]
mod loss;
