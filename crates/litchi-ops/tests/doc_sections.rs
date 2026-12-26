//! DOC section lookup and insertion through the unified API.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, File, ItemResult, Props,
    batch::{Options, SourceLimits, Unsupported, from_bytes},
    create, open_bytes,
};

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn section_add_clears_inherited_vertical_alignment_in_either_order() {
    let doc = create(FileFormat::Doc)
        .unwrap()
        .set("/section[1]", Props::from_wire([("vAlign", "bottom")]))
        .unwrap();
    for clear in [r#""off""#, r#""none""#, "null"] {
        for reverse in [true, false] {
            let mut keys = [
                format!(r#""vALIgn":{clear}"#),
                r#""MaRginLeft":"54pt""#.into(),
            ];
            if reverse {
                keys.reverse();
            }
            let commands = format!(
                r#"[{{"command":"add","parent":"/body","type":"section","props":{{{}}}}}]"#,
                keys.join(",")
            );
            let items = from_bytes(commands.as_bytes(), &SourceLimits::default()).unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = doc
                    .batch_with(
                        &items,
                        &Options::new().mode(mode).unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                assert!(
                    matches!(&batch.value()[0],ItemResult::Applied(a) if a.changed && a.warnings.is_empty())
                );
                assert_eq!(
                    prop(batch.file(), "/section[1]", "marginLeft").as_deref(),
                    Some("54pt")
                );
                assert_eq!(
                    prop(batch.file(), "/section[1]", "vAlign").as_deref(),
                    Some("top")
                );
                assert_eq!(
                    prop(batch.file(), "/section[2]", "vAlign").as_deref(),
                    Some("bottom")
                );
            }
        }
    }
}
fn paths(file: &File, query: &str) -> Vec<String> {
    file.query(query)
        .unwrap()
        .map(|n| n.unwrap().view().path().to_string())
        .collect()
}

#[test]
fn section_unions_keep_the_first_section_at_limit_one() {
    let file = open_bytes(
        include_bytes!("../../../test-data/poi/test-data/document/Bug53453Section.doc").to_vec(),
    )
    .unwrap();
    for selector in [
        "section[columns>0]",
        "section[columns>0], body > section",
        "body > section, section[columns>0]",
        "section[1], body > sectPr",
    ] {
        let mut hits = file.query(selector).unwrap().limit(1);
        let first = hits.next().unwrap().unwrap();
        assert_eq!(first.view().path().to_string(), "/section[1]", "{selector}");
        assert!(hits.next().is_none());
    }
}

#[test]
fn section_queries_scope_the_final_layout_without_duplicate_matches() {
    let file = open_bytes(
        include_bytes!("../../../test-data/poi/test-data/document/Bug53453Section.doc").to_vec(),
    )
    .unwrap();
    let body = "/body/section[1]";
    assert_eq!(paths(&file, "section"), ["/section[1]", "/section[2]"]);
    assert_eq!(
        paths(&file, "section, body > section"),
        ["/section[1]", "/section[2]"]
    );
    for query in [
        "body > section",
        "body section",
        "body > section[columns=3]",
        "/body/sectPr[1]",
        body,
    ] {
        assert_eq!(paths(&file, query), [body], "{query}");
    }
    assert_eq!(file.get(body).unwrap().view().path().to_string(), body);
    for alias in ["/body/sectPr[1]", "/body/sectionbreak[1]"] {
        let updated = file
            .set(alias, Props::from_wire([("marginLeft", "61pt")]))
            .unwrap();
        assert_eq!(
            prop(&updated, "/section[2]", "marginLeft").as_deref(),
            Some("61pt")
        );
    }
    let changed = file
        .set(
            body,
            Props::from_wire([("pgBorders.left", "double;12;FF0000;8")]),
        )
        .unwrap();
    assert_eq!(
        prop(&changed, body, "pgBorders.left").as_deref(),
        Some("double;12;FF0000;8")
    );
    assert_eq!(
        prop(&changed, "/section[2]", "pgBorders.left"),
        prop(&changed, body, "pgBorders.left")
    );
    assert_eq!(
        prop(&changed, "/section[1]", "pgBorders.left"),
        prop(&file, "/section[1]", "pgBorders.left")
    );
}

fn section(i: usize) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    let parents = ["/body", "/body[1]", "/body[last()]", "/"];
    item.parent = Some(parents[i % parents.len()].into());
    item.kind = Some("section".into());
    item.props = Some(Props::from_wire([
        ("type", "continuous".to_owned()),
        ("pageStart", (i + 1).to_string()),
    ]));
    item
}

#[test]
fn section_additions_retain_only_the_two_history_endpoints() {
    let doc = create(FileFormat::Doc).unwrap();
    let count = 646;
    let batch = doc
        .batch((0..count).map(section), BatchMode::Atomic)
        .unwrap();
    assert_eq!(batch.diagnostics().commits(), 1);
    let saved = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
    for (i, item) in batch.value().iter().enumerate() {
        let ItemResult::Applied(a) = item else {
            panic!("missing section {i}")
        };
        let path = format!("/section[{}]", i + 1);
        assert_eq!(a.path.as_ref().unwrap().to_string(), path);
        assert_eq!(prop(&saved, &path, "pageStart"), Some((i + 1).to_string()));
    }
    assert_eq!(
        prop(&saved, "/section[647]", "type").as_deref(),
        Some("nextPage")
    );
    assert_eq!(
        batch
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
}

#[test]
fn consecutive_breaks_preserve_each_warning_path_and_inherited_setting() {
    let doc = create(FileFormat::Doc).unwrap();
    let commands=from_bytes(br#"[
        {"command":"set","path":"/section[1]","props":{"marginLeft":"56pt","vAlign":"center"}},
        {"command":"add","parent":"/body","type":"section","props":{"vAlign":"none","marginLeft":"32pt"}},
        {"command":"add","path":"/","type":"sectPr","props":{"Columns":45,"pageStart":4}},
        {"command":"add","parent":"/body","type":"sectionbreak","props":{"endnotePr.Position":"docEnd","type":"continuous"}},
        {"command":"add","parent":"/body","type":"section"}
    ]"#,&SourceLimits::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = doc
            .batch_with(
                &commands,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        assert_eq!(batch.diagnostics().commits(), 2);
        for (i, key) in [
            (1, None),
            (2, Some("Columns")),
            (3, Some("endnotePr.Position")),
            (4, None),
        ] {
            let ItemResult::Applied(item) = &batch.value()[i] else {
                panic!("missing item {i}")
            };
            assert!(item.changed);
            assert_eq!(
                item.path.as_ref().unwrap().to_string(),
                format!("/section[{i}]")
            );
            assert_eq!(item.warnings.first().and_then(|e| e.property_wire()), key);
            assert!(item.warnings.iter().all(|e| e.item() == Some(i)));
        }
        let saved = batch.file();
        assert_eq!(prop(saved, "/section[1]", "vAlign").as_deref(), Some("top"));
        assert_eq!(
            prop(saved, "/section[2]", "pageStart").as_deref(),
            Some("4")
        );
        assert_eq!(
            prop(saved, "/section[3]", "type").as_deref(),
            Some("continuous")
        );
        for i in 2..=5 {
            let path = format!("/section[{i}]");
            assert_eq!(prop(saved, &path, "marginLeft").as_deref(), Some("56pt"));
            assert_eq!(prop(saved, &path, "vAlign").as_deref(), Some("center"));
        }
    }
}

#[test]
fn invalid_or_misplaced_breaks_do_not_join_the_successful_prefix() {
    let doc = create(FileFormat::Doc).unwrap();
    let mut bad = section(10);
    bad.props = Some(Props::from_wire([("vAlign", "garbage")]));
    let mut misplaced = section(11);
    misplaced.index = Some(0);
    let items = [
        section(0),
        section(1),
        bad,
        misplaced,
        section(2),
        section(3),
    ];
    let error = doc.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2));
    let batch = doc.batch(&items, BatchMode::BestEffort).unwrap();
    for i in [2, 3] {
        assert!(matches!(&batch.value()[i],ItemResult::Failed(e) if e.item()==Some(i)));
    }
    for i in 1..=4 {
        assert_eq!(
            prop(batch.file(), &format!("/section[{i}]"), "pageStart"),
            Some(i.to_string())
        );
    }
    assert!(batch.file().get("/section[6]").is_err());
}

#[test]
fn body_section_predicates_do_not_expand_the_wildcard_view() {
    let doc = create(FileFormat::Doc).unwrap();
    let query = "body:has(section)";
    assert_eq!(paths(&doc, query), ["/body"]);
    assert_eq!(paths(&doc, "body > *"), ["/body/p[1]"]);
}

fn paragraphs(file: &File) -> Vec<String> {
    file.query("body > p")
        .unwrap()
        .map(|n| {
            n.unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap_or_default()
                .into_owned()
        })
        .collect()
}

#[test]
fn section_predicates_select_the_same_text_for_reads_and_edits() {
    use litchi_ops::{
        Code, NewNode,
        query::{Plan, Query},
    };
    let mut doc = create(FileFormat::Doc).unwrap();
    for text in ["Before A", "Before B", "Keep"] {
        doc = doc
            .add(
                "/body",
                NewNode::wire("p")
                    .with_props(Props::from_wire([("text", text)]))
                    .unwrap(),
            )
            .unwrap()
            .file;
    }
    for (selector, matches) in [
        ("/body:not(:has(section)) > p:contains(Before)", 0),
        ("/body:has(section) > p:contains(Before)", 2),
        ("/body:has(sectPr) > p:contains(Before A)", 1),
        ("/body:not(:has(sectionBreak)) > p:contains(Before)", 0),
        (
            "/body:has(sectionbreak[columns=1]) > p:contains(Before) > r",
            2,
        ),
        ("/body:not(:not(:has(sectPr))) > p:contains(Before)", 2),
        (
            "/body:has(section[columns=2]) > p, body:has(sectPr) > p:contains(Before B)",
            1,
        ),
        (
            "/body:has(section) > p:contains(Before A), body:not(:has(section)) > p:contains(Before B)",
            1,
        ),
    ] {
        let plan = Plan::compile(&Query::parse(selector).unwrap(), FileFormat::Doc).unwrap();
        let selected = paths(&doc, selector);
        assert_eq!(selected.len(), matches, "{selector}");
        let mut set = paragraphs(&doc);
        let mut replace = set.clone();
        let mut remove = set.clone();
        for (index, text) in paragraphs(&doc).iter().enumerate().rev() {
            let path = format!("/body/p[{}]", index + 1);
            if selected.contains(&path) {
                remove.remove(index);
            } else if selected.contains(&format!("{path}/r[1]")) {
                remove[index].clear();
            } else {
                continue;
            }
            set[index] = "Changed".to_owned();
            replace[index] = text.replace("Before", "After");
        }
        for (name, result, expected) in [
            (
                "set",
                doc.set(selector, Props::from_wire([("text", "Changed")])),
                set,
            ),
            ("remove", doc.remove(&plan), remove),
            ("replace", doc.replace(selector, "Before", "After"), replace),
        ] {
            if matches == 0 && name != "replace" {
                assert_eq!(
                    result.unwrap_err().code(),
                    Code::ZeroMatches,
                    "{name} {selector}"
                );
            } else {
                let file = result.unwrap_or_else(|e| panic!("{name} {selector}: {e}"));
                assert_eq!(paragraphs(&file), expected, "{name} {selector}");
                if matches == 0 {
                    assert!(file.to_bytes().unwrap() == doc.to_bytes().unwrap());
                }
            }
        }
    }
}

#[test]
fn section_selector_unions_match_each_alternative_once() {
    use std::collections::BTreeSet;
    let file = open_bytes(
        include_bytes!("../../../test-data/poi/test-data/document/Bug53453Section.doc").to_vec(),
    )
    .unwrap();
    let queries = [
        "body > section",
        "body > section[columns=3]",
        "body:has(section)",
        "body:has(section) > p",
        "body:not(:has(section))",
        "body:has(sectPr[columns=3]) > p",
        "body:has(section) > *",
        "body > p",
        "section[columns=1]",
        "section[columns=3]",
        "section",
        "section:has(p)",
        "body > *",
        "*",
        "body:has(p)",
        "body:not(:has(section[columns=1]))",
    ];
    let logical = |q: &str| {
        let paths = paths(&file, q);
        let unique = paths
            .iter()
            .map(|p| p.replace("/body/section[1]", "/section[2]"))
            .collect::<BTreeSet<_>>();
        assert_eq!(paths.len(), unique.len(), "duplicate match in {q}");
        unique
    };
    let singles = queries.map(logical);
    for (i, a) in queries.iter().enumerate() {
        for (j, b) in queries.iter().enumerate() {
            if i != j {
                let query = format!("{a}, {b}");
                assert_eq!(logical(&query), &singles[i] | &singles[j], "{query}");
            }
        }
    }
    assert_eq!(
        paths(&file, "body:has(section) > *"),
        paths(&file, "body > *")
    );
}

#[test]
fn section_filters_keep_alias_matches_local_to_their_own_branch() {
    let file = open_bytes(
        include_bytes!("../../../test-data/poi/test-data/document/Bug53453Section.doc").to_vec(),
    )
    .unwrap();
    // A nonmatching section step cannot make another branch's wildcard
    // or positional counter see the alias.
    for other in ["*", "body > *", "body:has(p) > *", "section[1]"] {
        let q = format!("body > section[columns=1], {other}");
        assert_eq!(paths(&file, &q), paths(&file, other), "{q}");
    }
    for q in [
        "body:has(section[columns=3]):not(:has(section[columns=1]))",
        "body:has(sectPr[columns=1],sectionBreak[columns=3])",
        "body:has(section):not(:has(*:has(sectPr)))",
    ] {
        assert_eq!(paths(&file, q), ["/body"], "{q}");
    }
    let q = "body > section[columns=3], section[columns=3], body > p";
    let hits = paths(&file, q);
    assert_eq!(hits, ["/body/p[1]", "/body/p[2]", "/body/section[1]"]);
    assert_eq!(file.query(q).unwrap().limit(4).count(), 3);
}
