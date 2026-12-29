use super::{certainly_fits, retained};
use crate::batch::{ItemResult, SourceLimits, from_bytes};
use crate::{BatchMode, create};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;
use serde_json::json;

#[test]
fn compressed_history_bounds_both_replay_modes() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut seed = 0xaba9_126d_u32;
    let mut pick = |n: usize| {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        (seed >> 8) as usize % n
    };
    let image = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/images/jpg/abstract3.jpg"
    ))
    .unwrap();
    let src = format!("data:image/jpeg;base64,{}", STANDARD.encode(image));
    let mut commands = 0;
    for case in 0..8 {
        let mut rows = Vec::new();
        let count = 8 + pick(12);
        let cover = 1 + pick(count);
        for p in 1..=count {
            let mut paragraph = json!({"command":"add", "parent":"/body", "type":"paragraph"});
            if pick(3) == 0 {
                paragraph["props"] = json!({"spaceBefore":format!("{}pt",pick(40)), "bold":true});
            }
            if p == cover || pick(5) == 0 {
                let key = if pick(2) == 0 {
                    "breakAfter"
                } else {
                    "breakBefore"
                };
                paragraph["props"][key] = json!(if key == "breakAfter" && pick(2) == 0 {
                    "page"
                } else {
                    "column"
                });
            }
            rows.push(paragraph);
            let parent = format!("/body/p[{p}]");
            if p == cover && case % 2 == 0 {
                rows.push(
                    json!({"command":"add", "parent":parent, "type":"picture","props":{"src":src}}),
                );
            }
            for _ in 0..pick(7) {
                let mut text = "Start".to_owned();
                for _ in 0..pick(80) {
                    text.push_str(
                        ["<", " ", "é", "&", "  ", "\t", "β", "'", "文", "Test"][pick(10)],
                    );
                }
                let mut props = json!({"text":text});
                if pick(2) == 0 {
                    props["bold"] = json!(true);
                    props["color"] = json!(format!("#{:06X}", pick(1 << 24)));
                    props["font"] = json!(format!("Font {}", pick(70)));
                }
                rows.push(json!({"command":"add", "parent":parent,"type":"run","props":props}));
            }
        }
        rows.push(json!({"command":"add","parent":"/body","type":"table","props":{"rows":1+pick(6),"cols":1+pick(4)}}));
        rows.push(json!({"command":"set","path":"/","props":{"title":"Guide","docDefaults.fontSize":"14pt","marginGutter":"12pt","pageWidth":"21cm"}}));
        for n in 0..=pick(6) {
            let mut props = json!({"text": "A & B's <note> ".repeat(pick(20)), "author":"Ed",
                                   "initials":"EA", "date":"2026-01-01", "done":pick(2) == 1});
            if n == 0 {
                props["range"] = json!(true);
                props["endParagraph"] = json!(count);
            } else {
                props["parentId"] = json!(1 + pick(n));
            }
            rows.push(
                json!({"command":"add", "parent":"/body/p[1]", "type":"comment","props":props}),
            );
        }
        let wire = serde_json::to_vec(&rows).unwrap();
        let source = from_bytes(&wire, &SourceLimits::default()).unwrap();
        let file = blank.batch(&source, BatchMode::Atomic).unwrap().into_file();
        let dump = file.dump().unwrap();
        let items = dump.items();
        commands += items.len();
        assert!(
            items
                .iter()
                .any(|item| item.kind.as_deref() == Some("comment"))
        );
        assert!(items.iter().any(|item| item.command == "set"
            && item.props.as_ref().is_some_and(|p| {
                p.iter()
                    .any(|(key, _)| matches!(key.as_str(), "breakBefore" | "breakAfter"))
            })));
        assert!(certainly_fits(items));
        for end in [items.len() / 2, items.len()] {
            let items = &items[..end];
            let bound = retained(&mut items.iter());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let done = blank.batch(items, mode).unwrap();
                assert!(
                    !done
                        .value()
                        .iter()
                        .any(|r| matches!(r, ItemResult::Failed(_)))
                );
                let actual = done.diagnostics().snapshot_bytes();
                assert!(
                    actual <= bound,
                    "case {case} {mode:?}, {end} commands, {actual} > {bound}"
                );
            }
        }
    }
    assert!(commands > 300);
}

#[test]
fn ordinary_guides_fit_without_a_trial() {
    use crate::{BatchItem, Props};

    // Use run counts and payload lengths from ordinary formatted guides.
    for (paragraphs, runs, picture) in [(136, 1274, 0), (54, 482, 184_626)] {
        let mut items = Vec::new();
        let mut push = |kind: &'static str, props: Props<'static>| {
            let mut item = BatchItem::new("add");
            item.kind = Some(kind.into());
            item.props = Some(props);
            items.push(item);
        };
        for i in 0..paragraphs {
            let props = if i % 5 == 0 {
                Props::from_wire([
                    ("bold", "true"),
                    ("size", "16pt"),
                    ("spaceBefore", "9pt"),
                    ("spaceAfter", "6pt"),
                ])
            } else {
                Props::new()
            };
            push("paragraph", props);
        }
        if picture > 0 {
            push("picture", Props::from_wire([("src", "a".repeat(picture))]));
        }
        for i in 0..runs {
            let mut props = Props::from_wire([("text", "a".repeat(30))]);
            if i % 2 == 0 {
                props.push(crate::Key::wire("bold"), true);
            }
            push("run", props);
        }
        push(
            "comment",
            Props::from_wire([("text", "check"), ("author", "Ed")]),
        );
        let mut set = BatchItem::new("set");
        set.props = Some(Props::from_wire([
            ("title", "Guide"),
            ("docDefaults.fontSize", "12pt"),
        ]));
        items.push(set);
        assert!(certainly_fits(&items));
    }
}

#[test]
fn a_comment_with_many_xml_events_needs_a_trial() {
    use crate::{BatchItem, Props};
    for field in ["text", "author", "initials"] {
        let mut item = BatchItem::new("add");
        item.kind = Some("comment".into());
        item.props = Some(Props::from_wire([(field, "&".repeat(1_000_000))]));
        assert!(!certainly_fits(&[item]), "{field}");
    }
}

#[test]
fn only_a_large_comment_needs_both_trial_modes() {
    use crate::batch::dump::trial::REPLAYS;

    let blank = create(FileFormat::Odt).unwrap();
    for (length, expected) in [(20, 0), (80_000, 2)] {
        let commands = json!([
            {"command": "add", "parent": "/body", "type": "paragraph"},
            {"command": "add", "parent": "/body/p[1]", "type": "comment",
             "props": {"text": "&".repeat(length)}}
        ]);
        let wire = serde_json::to_vec(&commands).unwrap();
        let source = from_bytes(&wire, &SourceLimits::default()).unwrap();
        let file = blank.batch(&source, BatchMode::Atomic).unwrap().into_file();
        REPLAYS.set(0);
        let dump = file.dump().unwrap();
        assert_eq!(REPLAYS.get(), expected);
        assert_eq!(
            dump.items().last().unwrap().kind.as_deref(),
            Some("comment")
        );
    }
}

fn check_charge(blank: &crate::File, items: &[crate::BatchItem<'static>], name: &str) {
    let bound = retained(&mut items.iter());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(items, mode).unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|r| !matches!(r, ItemResult::Failed(_))),
            "{name}"
        );
        let actual = replay.diagnostics().snapshot_bytes();
        assert!(actual <= bound, "{name} {mode:?}: {actual} > {bound}");
    }
}

#[test]
fn repeated_short_runs_are_certain_without_trial() {
    use crate::batch::dump::trial::REPLAYS;
    let blank = create(FileFormat::Odt).unwrap();
    let spans =
        "<text:span>start</text:span><text:span>middle</text:span><text:span>end</text:span>";
    for (name, style, mark) in [
        (
            "comment",
            "",
            r#"<office:annotation office:name="1"><text:p>Single</text:p></office:annotation><office:annotation-end office:name="1"/>"#,
        ),
        ("page break", r#" text:style-name="Break""#, ""),
    ] {
        let mut body = format!("<text:p>{spans}</text:p>").repeat(699);
        body.push_str(&format!("<text:p{style}>{spans}{mark}</text:p>"));
        let xml = format!(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:styles/><office:automatic-styles><style:style style:family="paragraph" style:name="Break"><style:paragraph-properties fo:break-after="page"/></style:style></office:automatic-styles><office:body><office:text>{body}</office:text></office:body></office:document>"#
        );
        let source = crate::open_bytes(xml.into_bytes()).unwrap();
        REPLAYS.set(0);
        let dump = source.dump().unwrap();
        let items = dump.items();
        assert_eq!(REPLAYS.get(), 0, "{name}");
        assert!(certainly_fits(items), "{name}");
        assert!(items.len() >= 2801);
        check_charge(&blank, items, name);
    }
}

#[test]
fn fixture_replays_never_exceed_the_history_bound() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut dirs = vec![std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data")];
    let mut checked = 0;
    while let Some(dir) = dirs.pop() {
        for entry in std::fs::read_dir(dir).unwrap() {
            let entry = entry.unwrap();
            let path = entry.path();
            if entry.file_type().unwrap().is_dir() {
                dirs.push(path);
                continue;
            }
            if !matches!(
                path.extension().and_then(|e| e.to_str()),
                Some("odt" | "fodt")
            ) {
                continue;
            }
            // Some malformed corpus inputs have no dump.
            let Ok(dump) =
                crate::open_bytes(std::fs::read(&path).unwrap()).and_then(|file| file.dump())
            else {
                continue;
            };
            check_charge(&blank, dump.items(), &path.to_string_lossy());
            checked += 1;
        }
    }
    assert!(checked > 0);
}

#[test]
fn a_table_of_contents_beside_plain_paragraphs_needs_no_trial() {
    use crate::batch::dump::trial::REPLAYS;
    let blank = create(FileFormat::Odt).unwrap();
    let mut commands = vec![
        json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"Words"}});
        700
    ];
    commands
        .push(json!({"command":"add","parent":"/body","type":"toc","props":{"title":"Contents"}}));
    let wire = serde_json::to_vec(&commands).unwrap();
    let source = from_bytes(&wire, &SourceLimits::default()).unwrap();
    let file = blank.batch(&source, BatchMode::Atomic).unwrap().into_file();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(dump.items().last().unwrap().kind.as_deref(), Some("toc"));
    let plain = dump.items().iter().filter(|item| {
        item.kind.as_deref() == Some("paragraph")
            && item
                .props
                .as_ref()
                .and_then(|p| p.get(crate::Key::wire("text")))
                .and_then(crate::PropValue::as_text)
                == Some("Words")
    });
    assert_eq!(plain.count(), 700);
    check_charge(&blank, dump.items(), "toc");
}

#[test]
fn outline_replay_charges_its_publications_without_trials() {
    use crate::batch::dump::trial::REPLAYS;
    let blank = create(FileFormat::Odt).unwrap();
    for (n, bold) in [(250, false), (600, true), (1500, false)] {
        let mut xml = String::from(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:styles/><office:automatic-styles><style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style></office:automatic-styles><office:body><office:text>"#,
        );
        for i in 0..n {
            xml.push_str(&format!(
                r#"<text:h text:outline-level="1">Head {i}</text:h>"#
            ));
            if bold {
                xml.push_str(&format!(
                    r#"<text:p>t <text:span text:style-name="B">b{i}</text:span> u</text:p>"#
                ));
            } else {
                xml.push_str(&format!("<text:p>text {i}</text:p>"));
            }
        }
        xml.push_str("</office:text></office:body></office:document>");
        let file = crate::open_bytes(xml.into_bytes()).unwrap();
        let mut add = crate::BatchItem::new("add");
        add.kind = Some("toc".into());
        add.parent = Some("/body".into());
        add.index = Some(0);
        let source = file.apply(add).unwrap();
        REPLAYS.set(0);
        let dump = source.file().dump().unwrap();
        assert_eq!(REPLAYS.get(), 0, "{n} headings");
        assert_eq!(
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some("heading"))
                .count(),
            n
        );
        check_charge(&blank, dump.items(), "headings");
    }
}

fn formatted_outline(n: usize, paragraph: &str) -> crate::batch::Dump {
    let blocks = format!(r#"<text:h text:outline-level="1">Head</text:h>{paragraph}"#).repeat(n);
    dump_outline(&blocks)
}

fn dump_outline(blocks: &str) -> crate::batch::Dump {
    use crate::batch::dump::trial::REPLAYS;
    let xml = format!(
        r##"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <office:styles/><office:automatic-styles>
        <style:style style:name="C" style:family="text"><style:text-properties fo:color="#ff0000" fo:font-size="14pt"/></style:style>
        <style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>
        </office:automatic-styles><office:body><office:text>{blocks}</office:text></office:body></office:document>"##
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    let mut add = crate::BatchItem::new("add");
    add.kind = Some("toc".into());
    add.parent = Some("/body".into());
    add.index = Some(0);
    let source = file.apply(add).unwrap();
    REPLAYS.set(0);
    source.file().dump().unwrap()
}

#[test]
fn formatted_outlines_share_the_replay_budget() {
    use crate::batch::dump::trial::REPLAYS;
    let blank = create(FileFormat::Odt).unwrap();
    for (n, paragraph, expected) in [
        (
            600,
            r#"<text:p>t <text:span text:style-name="C">red</text:span> u</text:p>"#,
            "run",
        ),
        (
            600,
            r#"<text:p>x<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>NT</text:p></text:note-body></text:note></text:p>"#,
            "footnote",
        ),
        (
            1500,
            r#"<text:p text:style-name="P">c</text:p>"#,
            "paragraph",
        ),
    ] {
        let dump = formatted_outline(n, paragraph);
        assert_eq!(REPLAYS.get(), 0, "{expected}");
        let count = |kind| {
            dump.items()
                .iter()
                .filter(|i| i.kind.as_deref() == Some(kind))
                .count()
        };
        assert_eq!(count("heading"), n);
        assert_eq!(count("bookmark"), n);
        assert!(count(expected) >= n);
        assert_eq!(count("toc"), 1);
        check_charge(&blank, dump.items(), expected);
    }
}

#[test]
fn an_uncertain_comment_and_outline_share_the_trial_budget() {
    use crate::batch::dump::trial::REPLAYS;
    let blank = create(FileFormat::Odt).unwrap();
    let mut commands = json!([
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Body"}},
        {"command":"add","parent":"/body/p[1]","type":"comment","props":{"text":"&".repeat(80_000)}},
        {"command":"add","parent":"/body","type":"heading","props":{"text":"Header","level":1}},
        {"command":"add","parent":"/body","type":"toc","props":{"title":"Contents"}}
    ]);
    // More than a window of individual rewrites. The comment already
    // needs a trial, so its two replays can check the outline too.
    let p = json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"a".repeat(1030)}});
    commands
        .as_array_mut()
        .unwrap()
        .extend(std::iter::repeat_n(p, 130));
    let wire = serde_json::to_vec(&commands).unwrap();
    let items = from_bytes(&wire, &SourceLimits::default()).unwrap();
    let file = blank.batch(&items, BatchMode::Atomic).unwrap().into_file();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert!(REPLAYS.get() <= 2, "{} trials", REPLAYS.get());
    for kind in ["comment", "heading", "toc"] {
        assert!(
            dump.items().iter().any(|i| i.kind.as_deref() == Some(kind)),
            "{kind}"
        );
    }
    check_charge(&blank, dump.items(), "combined");
}

#[test]
fn styled_paragraphs_fit_even_without_cached_links() {
    use crate::batch::dump::trial::REPLAYS;
    let body = r#"<text:p><text:span text:style-name="C">red</text:span></text:p>"#.repeat(1800);
    let xml = format!(
        r##"<office:document office:mimetype="application/vnd.oasis.opendocument.text" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <office:automatic-styles><style:style style:name="C" style:family="text"><style:text-properties fo:color="#ff0000"/></style:style></office:automatic-styles>
        <office:body><office:text>{body}<text:h text:outline-level="1">Last</text:h><text:table-of-content text:name="Table of Contents1"><text:table-of-content-source text:outline-level="3"/><text:index-body/></text:table-of-content></office:text></office:body></office:document>"##
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert!(certainly_fits(dump.items()));
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("toc"))
    );
    assert_eq!(REPLAYS.get(), 0);
    check_charge(
        &create(FileFormat::Odt).unwrap(),
        dump.items(),
        "empty index",
    );
}

#[test]
fn a_full_batch_of_coloured_centred_text_needs_no_trial() {
    use crate::batch::dump::trial::REPLAYS;
    let paragraph = r#"<text:p text:style-name="P">t <text:span text:style-name="C">red</text:span> u<text:note text:note-class="footnote"><text:note-body><text:p>NT</text:p></text:note-body></text:note></text:p>"#;
    let dump = formatted_outline(3000, paragraph);
    assert_eq!(REPLAYS.get(), 0);
    assert!(certainly_fits(dump.items()));
    assert_eq!(dump.items().len(), 10000);
    check_charge(&create(FileFormat::Odt).unwrap(), dump.items(), "full");
}

fn table_report(sections: usize) -> crate::batch::Dump {
    use std::fmt::Write;
    let mut body = String::new();
    let paragraph = format!("<text:p>{}</text:p>", "sample ".repeat(40)).repeat(5);
    let row = format!(
        "<table:table-row>{}</table:table-row>",
        "<table:table-cell><text:p>ordinary cell value</text:p></table:table-cell>".repeat(3)
    )
    .repeat(5);
    for i in 0..sections {
        write!(body, r#"<text:h text:outline-level="1">Chapter {i}</text:h>{paragraph}<table:table table:name="T{i}"><table:table-column table:number-columns-repeated="3"/>{row}</table:table>"#).unwrap();
    }
    dump_outline(&body)
}

#[test]
fn table_cell_runs_share_history_in_outline_reports() {
    use crate::batch::dump::trial::REPLAYS;
    let dump = table_report(60);
    let count = |kind| {
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some(kind))
            .count()
    };
    assert_eq!(count("heading"), 60);
    assert_eq!(count("toc"), 1);
    assert_eq!(count("table"), 60);
    assert_eq!(count("run"), 900);
    assert_eq!(REPLAYS.get(), 0);
    check_charge(&create(FileFormat::Odt).unwrap(), dump.items(), "tables");
}

#[test]
fn a_large_table_report_keeps_its_outline() {
    use crate::batch::dump::trial::REPLAYS;
    let dump = table_report(200);
    let count = |kind| {
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some(kind))
            .count()
    };
    assert_eq!(count("heading"), 200);
    assert_eq!(count("toc"), 1);
    assert_eq!(count("table"), 200);
    assert!(REPLAYS.get() <= 2);
}

#[test]
fn outline_headings_take_precedence_over_cached_links() {
    let dump = formatted_outline(3330, "<text:p>Body text</text:p>");
    let count = |kind| {
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some(kind))
            .count()
    };
    assert_eq!(count("heading"), 3330);
    assert_eq!(count("toc"), 1);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("cached entries") && w.message().contains("/toc[1]"))
    );
    assert!(dump.items().len() <= 10000);
    check_charge(
        &create(FileFormat::Odt).unwrap(),
        dump.items(),
        "near limit",
    );
}

#[test]
fn a_table_at_the_command_limit_leaves_room_for_headings() {
    let plain = r#"<text:h text:outline-level="1">Header</text:h><text:p>Text</text:p>"#;
    let mut body = plain.repeat(2499);
    let cell = "<table:table-cell><text:p>Value</text:p></table:table-cell>";
    body.push_str(&format!(
        r#"<table:table table:name="Last"><table:table-row>{}</table:table-row></table:table>"#,
        cell.repeat(5)
    ));
    let dump = dump_outline(&body);
    let count = |kind| {
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some(kind))
            .count()
    };
    assert_eq!(count("heading"), 2499);
    assert_eq!(count("table"), 1);
    assert_eq!(count("run"), 5);
    assert_eq!(count("toc"), 1);
    assert!(dump.items().len() <= 10_000);
    check_charge(
        &create(FileFormat::Odt).unwrap(),
        dump.items(),
        "cell boundary",
    );
}
