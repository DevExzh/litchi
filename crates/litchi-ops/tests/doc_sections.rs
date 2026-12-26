//! DOC section lookup and insertion through the unified API.
#![cfg(feature = "doc")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchMode, File, ItemResult, Props,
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
