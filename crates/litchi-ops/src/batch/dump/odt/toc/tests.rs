//! What a dump with an outline keeps, and that no replay is tried for it.
use super::{Props, room};
use crate::batch::dump::trial::REPLAYS;
use crate::batch::{Dump, ItemResult, SourceLimits, from_bytes};
use crate::{BatchItem, BatchMode, File, create};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;
use serde_json::json;

/// Replay in both modes and compare the retained history with the estimate.
fn check_charge(blank: &File, items: &[BatchItem<'static>], name: &str) {
    let bound = room::charge(items);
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

fn count(dump: &Dump, kind: &str) -> usize {
    let items = dump.items().iter();
    items.filter(|i| i.kind.as_deref() == Some(kind)).count()
}

#[test]
fn a_table_of_contents_beside_plain_paragraphs_needs_no_trial() {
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
        let mut add = BatchItem::new("add");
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

fn formatted_outline(n: usize, paragraph: &str) -> Dump {
    let blocks = format!(r#"<text:h text:outline-level="1">Head</text:h>{paragraph}"#).repeat(n);
    dump_outline(&blocks)
}

fn dump_outline(blocks: &str) -> Dump {
    let file = with_index(blocks);
    REPLAYS.set(0);
    file.dump().unwrap()
}

fn with_index(blocks: &str) -> File {
    let xml = format!(
        r##"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <office:styles/><office:automatic-styles>
        <style:style style:name="C" style:family="text"><style:text-properties fo:color="#ff0000" fo:font-size="14pt"/></style:style>
        <style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>
        </office:automatic-styles><office:body><office:text>{blocks}</office:text></office:body></office:document>"##
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    let mut add = BatchItem::new("add");
    add.kind = Some("toc".into());
    add.parent = Some("/body".into());
    add.index = Some(0);
    file.apply(add).unwrap().file().clone()
}

#[test]
fn formatted_outlines_share_the_replay_budget() {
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
        assert_eq!(count(&dump, "heading"), n);
        assert_eq!(count(&dump, "bookmark"), n);
        assert!(count(&dump, expected) >= n);
        assert_eq!(count(&dump, "toc"), 1);
        check_charge(&blank, dump.items(), expected);
    }
}

#[test]
fn an_uncertain_comment_and_outline_share_the_trial_budget() {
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
    let body = r#"<text:p><text:span text:style-name="C">red</text:span></text:p>"#.repeat(1800);
    let xml = format!(
        r##"<office:document office:mimetype="application/vnd.oasis.opendocument.text" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0">
        <office:automatic-styles><style:style style:name="C" style:family="text"><style:text-properties fo:color="#ff0000"/></style:style></office:automatic-styles>
        <office:body><office:text>{body}<text:h text:outline-level="1">Last</text:h><text:table-of-content text:name="Table of Contents1"><text:table-of-content-source text:outline-level="3"/><text:index-body/></text:table-of-content></office:text></office:body></office:document>"##
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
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
    let paragraph = r#"<text:p text:style-name="P">t <text:span text:style-name="C">red</text:span> u<text:note text:note-class="footnote"><text:note-body><text:p>NT</text:p></text:note-body></text:note></text:p>"#;
    let dump = formatted_outline(3000, paragraph);
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(dump.items().len(), 10000);
    check_charge(&create(FileFormat::Odt).unwrap(), dump.items(), "full");
}

fn table_report(sections: usize) -> Dump {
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
    let dump = table_report(60);
    assert_eq!(count(&dump, "heading"), 60);
    assert_eq!(count(&dump, "toc"), 1);
    assert_eq!(count(&dump, "table"), 60);
    assert_eq!(count(&dump, "run"), 900);
    assert_eq!(REPLAYS.get(), 0);
    check_charge(&create(FileFormat::Odt).unwrap(), dump.items(), "tables");
}

#[test]
fn a_large_table_report_keeps_its_outline() {
    let dump = table_report(200);
    assert_eq!(count(&dump, "heading"), 200);
    assert_eq!(count(&dump, "toc"), 1);
    assert_eq!(count(&dump, "table"), 200);
    assert_eq!(REPLAYS.get(), 0);
}

/// Sections of a heading and a table with `rows` rows of three cells.
fn cell_report(sections: usize, rows: usize, cell: &str) -> Dump {
    let cell = format!("<table:table-cell>{cell}</table:table-cell>").repeat(3);
    let rows = format!("<table:table-row>{cell}</table:table-row>").repeat(rows);
    let blocks: String = (0..sections)
        .map(|i| format!(r#"<text:h text:outline-level="1">Chapter {i}</text:h><text:p>Some words</text:p><table:table table:name="T{i}"><table:table-column table:number-columns-repeated="3"/>{rows}</table:table>"#))
        .collect();
    dump_outline(&blocks)
}

#[test]
fn formatted_cells_and_many_small_tables_need_no_trial() {
    for (sections, rows, cell) in [
        (
            60,
            5,
            r#"<text:p text:style-name="P">centred cell</text:p>"#,
        ),
        (
            60,
            5,
            "<text:p>first line</text:p><text:p>second line</text:p>",
        ),
        (300, 1, "<text:p>value</text:p>"),
    ] {
        let dump = cell_report(sections, rows, cell);
        assert_eq!(REPLAYS.get(), 0, "{cell}");
        assert_eq!(count(&dump, "heading"), sections, "{cell}");
        assert_eq!(count(&dump, "toc"), 1, "{cell}");
        assert_eq!(count(&dump, "table"), sections, "{cell}");
    }
}

/// Replay in both modes. Returns the largest history and checks the text.
fn history(blank: &File, dump: &Dump, titles: &[String]) -> usize {
    let mut most = 0;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = blank.batch(dump.items(), mode).unwrap();
        let failed = |r: &ItemResult| matches!(r, ItemResult::Failed(_));
        assert!(!done.value().iter().any(failed));
        most = most.max(done.diagnostics().snapshot_bytes());
        let text = done.file().text().unwrap();
        for title in titles {
            assert!(text.contains(title), "{title} is missing, {mode:?}");
        }
    }
    most
}

#[test]
fn no_title_is_lost_around_the_history_limit() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut seed = 7_u32;
    let mut word = || {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        format!("{seed:08x} ")
    };
    let words: Vec<_> = (0..6_000).map(|_| word()).collect();
    let cells = r#"<table:table-cell><text:p text:style-name="P">cell</text:p></table:table-cell>"#
        .repeat(3);
    let rows = format!("<table:table-row>{cells}</table:table-row>").repeat(5);
    for shape in ["words", "escapes", "table", "long titles"] {
        let titles: Vec<_> = (0..40)
            .map(|i| {
                let long = if shape == "long titles" { 60 } else { 0 };
                format!("Title-{i}-{}end", words[i * 60..][..long].concat())
            })
            .collect();
        let blocks: String = titles
            .iter()
            .enumerate()
            .map(|(i, title)| {
                let body = match shape {
                    "words" | "long titles" => format!("<text:p>{}</text:p>", words[i * 150..][..150].concat()),
                    "escapes" => format!("<text:p>{}{}</text:p>", "&lt;&amp;&gt;".repeat(400), words[i]),
                    _ => format!(r#"<table:table table:name="T{i}"><table:table-column table:number-columns-repeated="3"/>{rows}</table:table>"#),
                };
                format!(r#"<text:h text:outline-level="1">{title}</text:h>{body}"#)
            })
            .collect();
        let file = furnish(&with_index(&blocks));
        // Without any room, the dump is that of a document without an outline.
        room::HISTORY.set(0);
        let plain = file.dump().unwrap();
        assert_eq!(count(&plain, "heading") + count(&plain, "toc"), 0);
        let floor = history(&blank, &plain, &titles);
        let mut last = usize::MAX;
        // From where the plain dump just fits to where all has room.
        let mut limit = floor;
        loop {
            room::HISTORY.set(limit);
            let dump = file.dump().unwrap();
            let headings = count(&dump, "heading");
            assert_furnished(&dump);
            assert!(headings == 0 || headings == titles.len(), "{shape} {limit}");
            if dump.items().len() != last {
                last = dump.items().len();
                assert!(history(&blank, &dump, &titles) <= limit, "{shape} {limit}");
            }
            if headings > 0 {
                break;
            }
            limit += limit / 30;
        }
        room::HISTORY.set(usize::MAX);
    }
}

/// Coloured paragraphs behind each of some headings.
fn coloured(headings: usize, paragraphs: usize) -> Dump {
    let blocks: String = (0..headings)
        .map(|i| {
            let n = paragraphs / headings + usize::from(i < paragraphs % headings);
            format!(r#"<text:h text:outline-level="1">Head {i}</text:h>"#)
                + &r#"<text:p><text:span text:style-name="C">red</text:span></text:p>"#.repeat(n)
        })
        .collect();
    dump_outline(&blocks)
}

#[test]
fn cached_lines_and_then_headings_give_way_to_formatting() {
    for (headings, paragraphs, kept, indexes) in [
        (150, 4800, 150, 1),
        (600, 4350, 600, 1),
        (40, 4950, 40, 1),
        // The text and 60 headings need 10,021 commands.
        (60, 4980, 39, 0),
    ] {
        let dump = coloured(headings, paragraphs);
        assert_eq!(REPLAYS.get(), 0);
        let colours = dump.items().iter().filter(|item| {
            let props = item.props.as_ref();
            props.is_some_and(|props| props.get(crate::Key::wire("color")).is_some())
        });
        assert_eq!(colours.count(), paragraphs);
        assert_eq!(count(&dump, "heading"), kept);
        assert_eq!(count(&dump, "toc"), indexes);
        assert!(dump.items().len() <= 10_000);
        let warned = |text: &str| dump.warnings().iter().any(|w| w.message().contains(text));
        assert!(warned("cached entries of the toc at /toc[1]"));
        assert_eq!(
            warned(
                "skipped 21 headings to stay within replay limits: /body/h[40], /body/h[41], /body/h[42], ..."
            ),
            kept < headings
        );
        if kept < headings {
            check_charge(&create(FileFormat::Odt).unwrap(), dump.items(), "colours");
        }
    }
}

#[test]
fn text_without_room_for_an_outline_keeps_the_cached_lines() {
    let dump = coloured(100, 5000);
    // As without an outline: a paragraph and a run for each coloured
    // paragraph, and a paragraph and a link for each cached line.
    assert_eq!(count(&dump, "paragraph"), 5100);
    assert_eq!(count(&dump, "hyperlink"), 100);
    assert_eq!(count(&dump, "heading") + count(&dump, "toc"), 0);
    let warned = |text: &str| dump.warnings().iter().any(|w| w.message().contains(text));
    assert!(warned("skipped 100 headings"));
    assert!(warned("skipped the toc at /toc[1]"));
    assert!(!warned("cached entries"));
}

/// Give a document a title, a subject, a header and a footer.
fn furnish(file: &File) -> File {
    let mut set = BatchItem::new("set");
    set.path = Some("/".into());
    set.props = Some(
        Props::new()
            .with(crate::Key::wire("title"), "Report")
            .with(crate::Key::wire("subject"), "Sizes"),
    );
    let mut items = vec![set];
    for kind in ["header", "footer"] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/".into());
        add.kind = Some(kind.into());
        add.props = Some(Props::new().with(crate::Key::wire("text"), format!("The {kind}")));
        items.push(add);
    }
    items.into_iter().fold(file.clone(), |file, item| {
        file.apply(item).unwrap().into_file()
    })
}

fn assert_furnished(dump: &Dump) {
    assert_eq!(count(dump, "header"), 1);
    assert_eq!(count(dump, "footer"), 1);
    for key in ["title", "subject"] {
        let has = |item: &BatchItem<'_>| {
            item.path.as_deref() == Some("/")
                && item
                    .props
                    .as_ref()
                    .is_some_and(|props| props.get(crate::Key::wire(key)).is_some())
        };
        assert!(dump.items().iter().any(has), "{key}");
    }
}

#[test]
fn a_dump_without_room_for_the_outline_keeps_what_one_without_an_index_has() {
    // A long text is a publication of its own, so packing it gains nothing.
    let long = |i: u64| {
        let words = (i * 200..(i + 1) * 200).map(|n| {
            let word = n.wrapping_mul(0x9e37_79b9_7f4a_7c15);
            format!("{word:x} ")
        });
        format!("<text:p>{}</text:p>", words.collect::<String>().trim_end())
    };
    let mixed = r#"<text:p text:style-name="P">Text</text:p><text:p>a <text:span text:style-name="C">red</text:span> b</text:p><text:list><text:list-item><text:p>Item</text:p></text:list-item></text:list><table:table><table:table-column/><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table>"#;
    // A dump without an index drops notes when they have no room. Whether
    // they have is for its own checks to say.
    let noted = r#"<text:p>a<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>N</text:p></text:note-body></text:note></text:p>"#;
    for (body, packed) in [(None, false), (Some(mixed), true), (Some(noted), false)] {
        let blocks: String = (0..30)
            .map(|i| {
                let body = body.map_or_else(|| long(i), String::from);
                format!(r#"<text:h text:outline-level="1">Title {i}</text:h>{body}"#)
            })
            .collect();
        let indexed = with_index(&blocks);
        let file = furnish(&indexed);
        let whole = file.dump().unwrap();
        assert_furnished(&whole);
        assert_eq!(count(&whole, "heading"), 30);
        room::HISTORY.set(0);
        let dump = file.dump().unwrap();
        room::HISTORY.set(usize::MAX);
        assert_furnished(&dump);
        assert_eq!(count(&dump, "heading") + count(&dump, "toc"), 0);
        assert_eq!(count(&dump, "hyperlink"), 30);

        // Without its index, the same document has no paragraph and link
        // for each line. It can still restore the headings and their runs
        // separately. Compare just the required body and its settings.
        let mut remove = BatchItem::new("remove");
        remove.path = Some("/toc[1]".into());
        let bare = furnish(&indexed.apply(remove).unwrap().into_file())
            .dump()
            .unwrap();
        let lines = bare
            .items()
            .iter()
            .filter(|item| {
                item.kind.as_deref() != Some("heading")
                    && !item
                        .parent
                        .as_deref()
                        .is_some_and(|p| p.starts_with("/body/h["))
            })
            .count()
            + 60;
        assert_eq!(dump.items().len() < lines, packed);
        assert!(dump.items().len() <= lines);
        for kind in ["footnote", "table", "header", "footer", "abstractNum"] {
            assert_eq!(count(&dump, kind), count(&bare, kind), "{kind}");
        }
        let around = |dump: &Dump| {
            let items = dump.items().iter().filter(|item| {
                let place = item.parent.as_deref().or(item.path.as_deref());
                !place.is_some_and(|path| path.starts_with("/body"))
            });
            items
                .map(|item| serde_json::to_string(item).unwrap())
                .collect::<Vec<_>>()
        };
        assert_eq!(around(&dump), around(&bare));
    }
}

#[test]
fn a_large_escaped_text_keeps_the_header_and_the_properties() {
    // Each quotation mark takes six bytes in the replayed document.
    let text = "\"".repeat(1200);
    let blocks: String = (0..1000)
        .map(|i| {
            format!(r#"<text:h text:outline-level="1">Title {i}</text:h><text:p>{text}</text:p>"#)
        })
        .collect();
    let file = furnish(&with_index(&blocks));
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert_furnished(&dump);
    assert_eq!(count(&dump, "heading"), 1000);
    assert_eq!(count(&dump, "toc"), 1);
}

#[test]
fn a_history_without_room_is_found_without_a_trial() {
    let mut seed = 7_u32;
    let mut word = || {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        format!("{seed:08x}")
    };
    let blocks: String = (0..100)
        .map(|i| {
            let text: String = (0..12_000).map(|_| word()).collect();
            format!(r#"<text:h text:outline-level="1">Head {i}</text:h><text:p>{text}</text:p>"#)
        })
        .collect();
    let dump = dump_outline(&blocks);
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(count(&dump, "heading") + count(&dump, "toc"), 0);
    assert_eq!(count(&dump, "paragraph"), 200);
}

#[test]
fn outline_headings_take_precedence_over_cached_links() {
    let dump = formatted_outline(3330, "<text:p>Body text</text:p>");
    assert_eq!(count(&dump, "heading"), 3330);
    assert_eq!(count(&dump, "toc"), 1);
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
    assert_eq!(count(&dump, "heading"), 2499);
    assert_eq!(count(&dump, "table"), 1);
    assert_eq!(count(&dump, "run"), 5);
    assert_eq!(count(&dump, "toc"), 1);
    assert!(dump.items().len() <= 10_000);
    check_charge(
        &create(FileFormat::Odt).unwrap(),
        dump.items(),
        "cell boundary",
    );
}

#[test]
fn comments_stay_when_only_shared_publications_leave_room_for_the_text() {
    const CHAPTERS: usize = 200;
    let add = |parent: String, kind: &'static str, props: &[(&'static str, String)]| {
        let mut add = BatchItem::new("add");
        add.parent = Some(parent.into());
        add.kind = Some(kind.into());
        let mut wire = Props::new();
        for (key, value) in props {
            wire.push(crate::Key::wire(*key), value.clone());
        }
        add.props = Some(wire);
        add
    };
    let body = || "/body".to_owned();
    // A picture that does not compress weighs down each later publication.
    let mut image =
        include_bytes!("../../../../../../../test-data/images/jpg/abstract4.jpg").to_vec();
    let noise = (0u64..180_000).flat_map(|n| {
        let word = (n + 1).wrapping_mul(0x9e37_79b9_7f4a_7c15);
        (word ^ word >> 29)
            .wrapping_mul(0xbf58_476d_1ce4_e5b9)
            .to_le_bytes()
    });
    image.extend(noise);
    let src = format!("data:image/jpeg;base64,{}", STANDARD.encode(image));
    let texts = (0..CHAPTERS).map(|i| add(body(), "paragraph", &[("text", format!("Text {i}"))]));
    let headings = (0..CHAPTERS).map(|i| {
        let mut heading = add(body(), "heading", &[("text", format!("Title {i}"))]);
        heading.before = Some(format!("/body/p[{}]", i + 1).into());
        heading
    });
    let comments = (1..=CHAPTERS).map(|i| {
        let props = [("author", "A".into()), ("text", format!("Comment {i}"))];
        add(format!("/body/p[{i}]"), "comment", &props)
    });
    let mut toc = add(body(), "toc", &[]);
    toc.index = Some(0);
    let first = format!("/body/p[{}]", CHAPTERS + 1);
    let picture = add(first, "picture", &[("src", src)]);
    let items: Vec<_> = texts.chain(headings).chain(comments).collect();
    let file = create(FileFormat::Odt).unwrap();
    let file = file.batch(&items, BatchMode::Atomic).unwrap().into_file();
    let file = file.apply(toc).unwrap().into_file();
    let file = file.apply(picture).unwrap().into_file();

    let dump = file.dump().unwrap();
    assert_eq!(count(&dump, "picture"), 1);
    assert_eq!(count(&dump, "comment"), CHAPTERS);
    let blank = create(FileFormat::Odt).unwrap();
    assert!(blank.batch(dump.items(), BatchMode::Atomic).is_ok());
}

#[test]
fn comments_before_independent_long_text_fit_without_a_trial() {
    let mut blocks = String::new();
    let mut seed = 7_u32;
    for i in 0..60 {
        let mut text = String::from("長い章 ");
        for _ in 0..320 {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            text.push_str(&format!("{seed:08x}"));
        }
        blocks.push_str(&format!(r#"<text:h text:outline-level="1">Title {i}</text:h><text:p>{text}</text:p><text:p>label{i}<office:annotation><text:p>comment{i}</text:p></office:annotation></text:p>"#));
    }
    let source = with_index(&blocks);
    room::HISTORY.set(2 << 20);
    REPLAYS.set(0);
    let dump = source.dump().unwrap();
    room::HISTORY.set(usize::MAX);
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(count(&dump, "comment"), 60);
    assert_eq!(dump.items().last().unwrap().kind.as_deref(), Some("run"));
    let blank = create(FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        for n in 1..=60 {
            let p = format!("/body/p[{}]", 60 + n * 2 - 1);
            assert_eq!(
                replay.file().get(&p).unwrap().view().text().unwrap(),
                source.get(&p).unwrap().view().text().unwrap()
            );
        }
    }
}

#[test]
fn indexed_headings_keep_notes_and_text_boxes_between_their_runs() {
    let dump = dump_outline(
        r#"
        <text:h text:outline-level="1">Intro</text:h>
        <text:p>Body</text:p>
        <text:h text:outline-level="2">Start<text:note text:note-class="footnote"><text:note-body><text:p>Source</text:p></text:note-body></text:note>Middle<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" svg:width="3cm" svg:height="2cm" style:rel-width="scale" style:rel-height="scale" text:anchor-type="paragraph"><draw:text-box><text:p text:style-name="P">Aside</text:p></draw:text-box></draw:frame>End</text:h>
        <text:h text:outline-level="1">After<text:span text:style-name="C"><text:note text:note-class="endnote"><text:note-body><text:p>Later</text:p></text:note-body></text:note></text:span></text:h>
        <text:h text:outline-level="1">Page <text:page-number>7</text:page-number><text:note text:note-class="footnote"><text:note-body><text:p>Note</text:p></text:note-body></text:note>!</text:h>
    "#,
    );
    assert_eq!(REPLAYS.get(), 0);
    for kind in ["toc", "footnote", "endnote", "textbox"] {
        assert_eq!(count(&dump, kind), 1, "{kind}");
    }
    assert_eq!(count(&dump, "bookmark"), 4);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("/body/h[4]") && w.message().contains("notes"))
    );
    let blank = create(FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = blank.batch(dump.items(), mode).unwrap();
        assert!(
            done.value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        let heading = done.file().get("/body/h[2]").unwrap();
        let xml = heading.as_odt().unwrap().leaf().unwrap().xml();
        let mut rest = xml;
        for text in ["Start", "Source", "Middle", "Aside", "End"] {
            rest = rest
                .split_once(text)
                .unwrap_or_else(|| panic!("{text}: {xml}"))
                .1;
        }
        assert_eq!(
            heading.view().text().unwrap().as_deref(),
            Some("StartMiddleEnd")
        );
        assert!(done.file().get("/body/h[3]/endnote[1]").is_ok());
        assert_eq!(
            done.file()
                .get("/body/h[4]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Page 7!")
        );
    }
}

#[test]
fn an_inline_box_with_its_own_heading_keeps_its_label() {
    let input = include_bytes!(
        "../../../../../../../test-data/libreoffice-core/sw/qa/extras/layout/data/toc-inline-heading-order.fodt"
    );
    let dump = crate::open_bytes(input.to_vec()).unwrap().dump().unwrap();
    assert_eq!(count(&dump, "textbox"), 1);
    let blank = create(FileFormat::Odt).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = blank.batch(dump.items(), mode).unwrap();
        let label = done.file().get("/body/h[2]/frame[1]/textbox[1]").unwrap();
        assert_eq!(label.view().text().unwrap().as_deref(), Some("Bar"));
    }
}

#[test]
fn heading_notes_never_displace_an_existing_section_or_its_comment() {
    let xml = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
        <office:body><office:text>
        <text:table-of-content text:name="Table of Contents1"><text:table-of-content-source text:outline-level="3"/><text:index-body/></text:table-of-content>
        <text:h text:outline-level="1">A<text:note text:note-class="footnote"><text:note-body><text:p>Note</text:p></text:note-body></text:note>B</text:h>
        {}<text:section text:name="Tail"><text:p>Keep<office:annotation><text:p>Check</text:p></office:annotation></text:p></text:section>
        </office:text></office:body></office:document>"#,
        "<text:p>x</text:p>".repeat(9993)
    );
    let file = crate::open_bytes(xml.into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(count(&dump, "section"), 1);
    assert_eq!(count(&dump, "comment"), 1);
    assert_eq!(count(&dump, "footnote"), 0);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("inline content of the heading"))
    );
}
