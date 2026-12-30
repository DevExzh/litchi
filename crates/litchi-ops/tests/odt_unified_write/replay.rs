use super::{File, FileFormat, NewNode, prop, regressions::document, text};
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

#[test]
fn inherited_formatting_replays_many_incompressible_paragraphs() {
    let mut state = 7_u32;
    let mut paragraphs = String::new();
    for _ in 0..400 {
        paragraphs.push_str(r#"<text:p text:style-name="Body">"#);
        for _ in 0..1200 {
            state = state.wrapping_mul(1664525).wrapping_add(1013904223);
            paragraphs.push(char::from(b'a' + ((state >> 24) % 26) as u8));
        }
        paragraphs.push_str("</text:p>");
    }
    let source = document(
        r##"<style:style style:name="Body" style:family="paragraph"><style:paragraph-properties fo:text-align="justify" fo:margin-top="0.1in" fo:line-height="115%"/><style:text-properties fo:font-weight="bold" fo:font-size="11pt" fo:color="#223344"/></style:style>"##,
        &paragraphs,
    );
    let dump = source.dump().unwrap();
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert!(replay.diagnostics().commits() <= 3);
    assert_eq!(text(replay.file(), "/body"), text(&source, "/body"));
    assert_eq!(
        prop(replay.file(), "/body/p[400]", "color").as_deref(),
        Some("#223344")
    );
}

#[test]
fn flat_appends_reuse_an_earlier_declaration_after_allocating_a_new_one() {
    let color = add("paragraph", &[("text", "same"), ("color", "#ff1100")]);
    let file = document("", "")
        .batch(std::slice::from_ref(&color), BatchMode::Atomic)
        .unwrap()
        .file()
        .clone();
    let items = [add("paragraph", &[("bold", "true")]), color];
    let grouped = file.batch(&items, BatchMode::Atomic).unwrap();
    let individual = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(grouped.diagnostics().commits(), 1);
    assert!(grouped.file().to_bytes().unwrap() == individual.file().to_bytes().unwrap());
}

#[test]
fn hyperlink_url_follows_scoped_xlink_declarations() {
    let file = document(
        "",
        r#"
        <text:p xmlns:xl="http://www.w3.org/1999/xlink">
          <text:a xl:href="https://one/">one</text:a>
          <text:a xmlns:xl="urn:other" xl:href="ignore" link:href="https://two/?a&amp;b" xmlns:link="http://www.w3.org/1999/xlink">two</text:a>
          <text:a xl:href="https://three/">three</text:a>
        </text:p>"#,
    );
    let check = |doc: &File| {
        for (i, url) in ["https://one/", "https://two/?a&b", "https://three/"]
            .iter()
            .enumerate()
        {
            let path = format!("/body/p[1]/hyperlink[{}]", i + 1);
            assert_eq!(prop(doc, &path, "url").as_deref(), Some(*url));
        }
    };
    check(&file);
    let path = "/body/p[1]/hyperlink[2]";
    let same = file
        .set(path, Props::from_wire([("url", "https://two/?a&b")]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let edited = file
        .set(path, Props::from_wire([("url", "https://new/")]))
        .unwrap();
    assert_eq!(prop(&edited, path, "url").as_deref(), Some("https://new/"));
    assert!(
        String::from_utf8(edited.to_bytes().unwrap())
            .unwrap()
            .contains(r#"link:href="https://new/""#)
    );
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    check(replay.file());
}

#[test]
fn a_batch_can_restore_the_source_url() {
    let flat = document(
        "",
        r#"<text:p><text:a xmlns:q="http://www.w3.org/1999/xlink" q:href='http://a/'>link</text:a></text:p>"#,
    );
    let path = "/body/p[1]/hyperlink[1]";
    let set = |url: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([("url", url)]));
        item
    };
    let package = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(flat.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    for file in [&flat, package.file()] {
        let items = [set("http://a/"), set("http://b/"), set("http://a/")];
        for commands in [&items[..], &items[1..]] {
            let commit = file.batch(commands, BatchMode::Atomic).unwrap();
            assert_eq!(
                prop(commit.file(), path, "url").as_deref(),
                Some("http://a/")
            );
            assert_eq!(file.to_bytes().unwrap(), commit.file().to_bytes().unwrap());
        }
    }
}

#[test]
fn a_foreign_href_is_never_the_destination_of_an_edit() {
    use litchi_ops::batch::{Options, Unsupported};
    let path = "/body/p[1]/hyperlink[1]";
    let foreign =
        r#"<text:p xmlns:xlink="urn:other"><text:a xlink:href="foreign">label</text:a></text:p>"#;
    let file = document("", foreign);
    assert_eq!(prop(&file, path, "url"), None);
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.property_wire() == Some("url"))
            .count(),
        1
    );
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(text(replay.file(), "/body/p[1]"), "label");
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([
        ("URL", "http://new/"),
        ("tooltip", "kept"),
    ]));
    let err = file
        .batch(std::slice::from_ref(&item), BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(err.code(), litchi_ops::Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("URL"));
    let kept = file
        .batch_with(&[item], &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(prop(kept.file(), path, "tooltip").as_deref(), Some("kept"));
    assert!(
        String::from_utf8(kept.file().to_bytes().unwrap())
            .unwrap()
            .contains(r#"xlink:href="foreign""#)
    );
    let file = document(
        "",
        &foreign.replace(
            "<text:a ",
            r#"<text:a xmlns:x="http://www.w3.org/1999/xlink" "#,
        ),
    );
    let edited = file
        .set(path, Props::from_wire([("url", "http://new/")]))
        .unwrap();
    assert_eq!(prop(&edited, path, "url").as_deref(), Some("http://new/"));
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(r#"xlink:href="foreign""#) && xml.contains(r#"x:href="http://new/""#));
}

#[test]
fn inline_space_collapses_across_runs_and_survives_replay() {
    let file = document(
        "",
        concat!(
            r#"<text:p>a <text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="https://example.org">LINK</text:a> b</text:p>"#,
            r#"<text:p>a<text:span> b </text:span> <text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="https://example.org"> c </text:a> d</text:p>"#,
            r#"<text:p><text:span>A<text:s/></text:span> B<text:tab/><text:span> C<text:line-break/></text:span> D</text:p>"#,
            r#"<text:p>a<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>note </text:p></text:note-body></text:note> b</text:p>"#,
            r#"<text:p>a<text:span><text:page-number>1</text:page-number></text:span> b</text:p>"#,
            r#"<text:p>a<text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="https://example.org"> b<text:tab/></text:a> c<text:s/><text:line-break/><text:s/>d</text:p>"#,
            "<text:p>A<text:line-break/> B<text:s/> C<text:tab/> D</text:p>",
            "<text:p><text:span><text:line-break/> X</text:span></text:p>",
            "<text:p><text:s/>  <text:span> X</text:span></text:p>",
            r#"<text:p>a <text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>note</text:p></text:note-body></text:note> b</text:p>"#,
            "<text:p>p <text:page-number/> next</text:p>",
        ),
    );
    let dump = file.dump().unwrap();
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for (i, expected) in [
        "a LINK b",
        "a b c d",
        "A  B\t C\n D",
        "a b",
        "a1 b",
        "a b\t c \n d",
        "A\n B  C\t D",
        "\n X",
        "  X",
        "a  b",
        "p  next",
    ]
    .iter()
    .enumerate()
    {
        let path = format!("/body/p[{}]", i + 1);
        for doc in [&file, replay.file()] {
            assert_eq!(text(doc, &path), *expected, "{path}");
        }
    }
}

#[test]
fn a_title_of_white_space_does_not_stop_the_replay() {
    let file = litchi_ops::open_bytes(
        br#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"><office:meta><dc:title>  </dc:title><dc:subject>Kept</dc:subject></office:meta><office:body><office:text><text:p>Text</text:p></office:text></office:body></office:document>"#
            .to_vec(),
    )
    .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.message().contains("white space"))
    );
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(prop(replay.file(), "/", "subject").as_deref(), Some("Kept"));
}
