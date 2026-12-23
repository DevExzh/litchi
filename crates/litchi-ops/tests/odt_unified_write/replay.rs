use super::{File, FileFormat, NewNode, prop, regressions::document};
use litchi_ops::{BatchItem, BatchMode, Key, Props};

fn add(kind: &'static str, pairs: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.kind = Some(kind.into());
    item.parent = Some(if kind == "style" { "/styles" } else { "/body" }.into());
    item.props = Some(Props::from_wire(pairs.iter().copied()));
    item
}

fn documents() -> [File; 2] {
    [
        litchi_ops::create(FileFormat::Odt).unwrap(),
        document("", ""),
    ]
}

#[test]
fn added_identifier_shadows_a_display_name_for_parent_and_next() {
    for blank in documents() {
        let file = blank
            .add(
                "/styles",
                NewNode::wire("style")
                    .prop(Key::wire("id"), "F")
                    .prop(Key::wire("name"), "New"),
            )
            .unwrap()
            .file;
        for key in ["basedOn", "next"] {
            let items = [
                add("style", &[("id", "New"), ("name", "Zed")]),
                add("style", &[("id", "Kid"), ("name", "Kid"), (key, "New")]),
            ];
            let first = file.batch(&items[..1], BatchMode::Atomic).unwrap();
            let single = first.file().batch(&items[1..], BatchMode::Atomic).unwrap();
            let batch = file.batch(&items, BatchMode::Atomic).unwrap();
            for result in [single.file(), batch.file()] {
                assert_eq!(
                    prop(result, "/styles/Kid", key).as_deref(),
                    Some("New"),
                    "{key}"
                );
            }
            assert_eq!(
                batch.file().to_bytes().unwrap(),
                single.file().to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn local_values_take_precedence_in_both_attribute_orders() {
    for other in ["line-height-at-least", "line-spacing"] {
        for reverse in [true, false] {
            let join = |a: &str, b: &str| {
                if reverse {
                    format!("{b} {a}")
                } else {
                    format!("{a} {b}")
                }
            };
            let paragraph = join(
                r#"fo:line-height="150%""#,
                &format!(r#"style:{other}="0.3cm""#),
            );
            let character = join(
                r##"fo:font-size="18pt" fo:color="#112233""##,
                r#"style:font-size-rel="2pt" style:use-window-font-color="true""#,
            );
            let file = document(
                &format!(
                    r#"<style:style style:name="P" style:family="paragraph"><style:paragraph-properties {paragraph}/><style:text-properties {character}/></style:style>"#
                ),
                r#"<text:p text:style-name="P">x</text:p>"#,
            );
            for target in ["/styles/P", "/body/p[1]"] {
                for (key, expected) in [
                    ("color", "#112233"),
                    ("size", "18pt"),
                    ("lineSpacing", "150%"),
                ] {
                    assert_eq!(
                        prop(&file, target, key).as_deref(),
                        Some(expected),
                        "{target} {key}"
                    );
                }
            }
        }
    }
}

#[test]
fn formatted_appends_share_a_commit_and_match_single_edits() {
    for blank in documents() {
        let file = blank
            .add(
                "/styles",
                NewNode::wire("style")
                    .prop(Key::wire("name"), "Named")
                    .prop(Key::wire("bold"), true),
            )
            .unwrap()
            .file;
        let mut items = vec![
            add("paragraph", &[("text", "first"), ("style", "Named")]),
            add(
                "paragraph",
                &[
                    ("text", "second"),
                    ("style", "Named"),
                    ("italic", "true"),
                    ("align", "center"),
                ],
            ),
            add("paragraph", &[("text", "third"), ("color", "#112233")]),
            add("paragraph", &[("color", "#112233")]),
        ];
        let mut single = file.clone();
        for item in &items {
            single = single
                .batch(std::slice::from_ref(item), BatchMode::BestEffort)
                .unwrap()
                .file()
                .clone();
        }
        let batch = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
        assert_eq!(
            prop(batch.file(), "/body/p[2]", "bold").as_deref(),
            Some("true")
        );
        assert_eq!(batch.file().to_bytes().unwrap(), single.to_bytes().unwrap());
        let original = file.to_bytes().unwrap();
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
        let bad = add("paragraph", &[("color", "wrong")]);
        let error = file
            .batch(std::slice::from_ref(&bad), BatchMode::Atomic)
            .unwrap_err();
        items.push(bad);
        let grouped = file.batch(&items, BatchMode::Atomic).unwrap_err();
        assert_eq!(grouped.code(), error.code());
        assert_eq!(grouped.item(), Some(4));
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}
