//! An added node's path must select it in the visible story.
use super::{File, NewNode, PNG_URI, Placement, Position, open, package, property, reopen, text};
use litchi_ops::{BatchMode, ItemResult, Key, props};

fn mixed(eager: bool) -> File {
    open(
        eager,
        package(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>
        <w:p><m:oMathPara><m:oMath><m:r><m:t>q</m:t></m:r></m:oMath></m:oMathPara></w:p>
        <w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>
        <w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>
        <w:p><w:pPr><w:sectPr/></w:pPr><w:ins w:id="5" w:author="Ann"><w:r><w:t>Tracked</w:t></w:r></w:ins></w:p>
        <w:p><w:r><w:t>Pa</w:t></w:r></w:p>
        <w:p><w:r><w:t>Pb</w:t></w:r><w:r><w:t>tail</w:t></w:r></w:p>
        <w:sectPr/></w:body></w:document>"#,
        ),
    )
}

#[test]
fn read_back_added_body_blocks_and_inlines_at_each_supported_placement() {
    let math = "<m:oMath><m:r><m:t>NEW</m:t></m:r></m:oMath>";
    let named = |kind| NewNode::wire(kind).prop(Key::wire("text"), "NEW");
    let bookmark = named("bookmark").prop(Key::wire("name"), "NEW");
    let field = named("field").prop(Key::wire("fieldType"), "PAGE");
    let equation = NewNode::wire("equation").prop(Key::wire("omml"), math);
    let list = named("paragraph").prop(Key::wire("listStyle"), "bullet");
    let table = NewNode::wire("table")
        .prop(Key::wire("rows"), 2)
        .prop(Key::wire("cols"), 2);
    let toc = NewNode::wire("toc")
        .prop(Key::wire("levels"), "1-2")
        .prop(Key::wire("title"), "Title");
    let link = named("hyperlink").prop(Key::wire("url"), "https://example.org/");
    let picture = NewNode::wire("picture")
        .prop(Key::wire("src"), PNG_URI)
        .prop(Key::wire("alt"), "NEW");
    let column = NewNode::wire("break").prop(Key::wire("type"), "column");
    let section = NewNode::wire("section").prop(Key::wire("orientation"), "landscape");
    let shape = NewNode::wire("shape").prop(Key::wire("alt"), "NEW");
    let chart = NewNode::wire("chart")
        .prop(Key::wire("title"), "NEW")
        .prop(Key::wire("chartType"), "column")
        .prop(Key::wire("categories"), "A,B")
        .prop(Key::wire("data"), "East:1,2");
    let paragraph = "/body/p[3]";
    let cases = [
        ("/body", named("paragraph"), "text", "NEW"),
        ("/body", list, "text", "NEW"),
        ("/body", table, "rows", "2"),
        ("/body", equation.clone(), "omml", ">NEW<"),
        ("/body", field.clone(), "text", "NEW"),
        ("/body", bookmark.clone(), "name", "NEW"),
        ("/body", toc, "levels", "1-2"),
        (paragraph, named("run"), "text", "NEW"),
        (paragraph, field, "text", "NEW"),
        (paragraph, bookmark, "name", "NEW"),
        (paragraph, equation, "omml", ">NEW<"),
        (paragraph, link, "text", "NEW"),
        (paragraph, column, "breakType", "column"),
        (paragraph, picture, "alt", "NEW"),
        ("/body", named("sdt"), "text", "NEW"),
        ("/body", named("textbox"), "text", "NEW"),
        ("/body", shape, "alt", "NEW"),
        ("/body", section, "orientation", "landscape"),
        (paragraph, named("sdt"), "text", "NEW"),
        (paragraph, chart, "title", "NEW"),
    ];
    for eager in [false, true] {
        let file = mixed(eager);
        for (parent, node, key, wanted) in cases.clone() {
            let append_only = matches!(
                node.kind_name(),
                "sdt" | "textbox" | "shape" | "section" | "chart"
            );
            let (sibling, index) = if parent == "/body" {
                ("/body/p[2]", 3)
            } else {
                ("/body/p[3]/r[1]", 1)
            };
            for place in [
                Placement::End,
                Placement::before(sibling).unwrap(),
                Placement::after(sibling).unwrap(),
                Placement::Position(Position::new(index)),
            ] {
                if append_only && !matches!(place, Placement::End) {
                    continue;
                }
                let case = format!("{parent} {} {place:?}", node.kind_name());
                let added = file
                    .add(parent, node.clone().at(place))
                    .unwrap_or_else(|e| panic!("{case}: {e}"));
                let path = added.path.to_string();
                let saved = reopen(&added.file, eager);
                let value = if key == "text" {
                    text(&saved, &path)
                } else {
                    property(&saved, &path, key).unwrap_or_default()
                };
                if key == "omml" {
                    assert!(
                        value.contains(wanted),
                        "{case} returned {path} with {value}"
                    );
                } else {
                    assert_eq!(value, wanted, "{case} returned {path}");
                }
            }
        }
    }
}

#[test]
fn a_batch_can_address_new_paragraphs_and_runs_beside_equations() {
    let items = litchi_ops::batch::from_bytes(br#"[
        {"command":"add","parent":"/body","type":"paragraph","before":"/body/p[2]","props":{"text":"NEW"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"text":"!"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Last"}},
        {"command":"add","parent":"/body/p[5]","type":"run","props":{"text":"?"}},
        {"command":"set","path":"/body/p[5]/r[2]","props":{"text":"."}}
    ]"#, &Default::default()).unwrap();
    for eager in [false, true] {
        let file = mixed(eager);
        let commit = file.batch(&items, BatchMode::Atomic).unwrap();
        let saved = reopen(commit.file(), eager);
        for (item, wanted) in commit.value().iter().zip(["NEW!", "!", "Last.", "."]) {
            let ItemResult::Applied(result) = item else {
                panic!("{item:?}")
            };
            assert_eq!(
                text(&saved, &result.path.as_ref().unwrap().to_string()),
                wanted
            );
        }
        assert_eq!(text(&saved, "/body/p[3]"), "Pa");
        assert_eq!(text(&saved, "/body/p[4]"), "Pbtail");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let changed = file
            .edit(|tx| {
                let path = tx.add(
                    "/body",
                    NewNode::wire("paragraph").prop(Key::wire("text"), "Extra"),
                )?;
                let run = tx.add(&path, NewNode::wire("run").prop(Key::wire("text"), "A"))?;
                tx.set(&run, props! { Key::wire("text") => "B" })?;
                Ok(path)
            })
            .unwrap();
        assert_eq!(text(changed.file(), &changed.value().to_string()), "ExtraB");
    }
}

#[test]
fn wrappers_and_tracked_insertions_count_only_on_the_visible_axis() {
    let file = open(
        false,
        package(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:ins w:id="3" w:author="Ann"><w:r><w:t>A</w:t></w:r></w:ins><w:r><w:t>B</w:t></w:r></w:p>
        <w:customXml><w:p><w:r><w:t>Wrapped</w:t></w:r></w:p></w:customXml><w:p/><w:sectPr/>
    </w:body></w:document>"#,
        ),
    );
    for (parent, kind, sibling) in [
        ("/body", "p", "/body/p[1]"),
        ("/body/p[1]", "r", "/body/p[1]/r[2]"),
    ] {
        for place in [
            Placement::before(sibling).unwrap(),
            Placement::after(sibling).unwrap(),
            Placement::Position(Position::new(0)),
            Placement::End,
        ] {
            let added = file
                .add(
                    parent,
                    NewNode::wire(kind).prop(Key::wire("text"), "NEW").at(place),
                )
                .unwrap();
            assert_eq!(
                text(&added.file, &added.path.to_string()),
                "NEW",
                "{}",
                added.path
            );
        }
    }
}

#[test]
fn inserting_a_second_identical_toc_returns_its_own_ordinal() {
    let file = mixed(false)
        .add("/body", NewNode::wire("toc"))
        .unwrap()
        .file;
    let added = file
        .add(
            "/body",
            NewNode::wire("toc").at(Placement::before("/body/p[2]").unwrap()),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/toc[1]");
    let changed = added
        .file
        .set(&added.path, props! { Key::wire("levels") => "1-2" })
        .unwrap();
    assert_eq!(
        property(&changed, "/toc[1]", "levels").as_deref(),
        Some("1-2")
    );
    assert_eq!(
        property(&changed, "/toc[2]", "levels").as_deref(),
        Some("1-3")
    );
}

#[test]
fn inserts_before_an_equation_or_a_paragraph_keep_each_projected_path() {
    for eager in [false, true] {
        let file = mixed(eager);
        for anchor in ["equation[1]", "p[2]", "p[3]"] {
            let first = if anchor == "equation[1]" {
                anchor
            } else {
                "p[2]"
            };
            let json = format!(
                r#"[
                {{"command":"add","parent":"/body","type":"p","before":"/body/{first}","props":{{"text":"A"}}}},
                {{"command":"add","parent":"/body","type":"p","before":"/body/{anchor}","props":{{"text":"B"}}}}
            ]"#
            );
            let items =
                litchi_ops::batch::from_bytes(json.as_bytes(), &Default::default()).unwrap();
            let grouped = file.batch(&items, BatchMode::Atomic).unwrap();
            assert_eq!(grouped.diagnostics().commits(), 1, "{anchor}");
            let mut expected = file.clone();
            for (item, result) in items.iter().zip(grouped.value()) {
                let single = expected.apply(item).unwrap();
                let ItemResult::Applied(done) = result else {
                    panic!("{result:?}")
                };
                assert_eq!(done.path, single.value().path);
                expected = single.into_file();
            }
            assert_eq!(
                grouped.file().to_bytes().unwrap(),
                expected.to_bytes().unwrap()
            );
            assert_eq!(
                grouped
                    .patch()
                    .inverse()
                    .apply(grouped.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn replay_remaps_every_grouped_numbering_id() {
    let batch = litchi_ops::batch::from_bytes(br#"[
        {"command":"meta","dumpVersion":2},
        {"command":"add","parent":"/numbering","type":"abstractNum","props":{"id":100,"type":"singleLevel","level0.format":"decimal","level0.text":"%1."}},
        {"command":"add","parent":"/numbering","type":"num","props":{"id":1,"abstractNumId":100,"continue":true}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"end"}},
        {"command":"add","parent":"/body","type":"p","before":"/body/p[1]","props":{"text":"one","numId":1,"numLevel":0}},
        {"command":"add","parent":"/body","type":"p","before":"/body/p[1]","props":{"text":"two","numId":"1","numLevel":0}}
    ]"#, &Default::default()).unwrap();
    let file = litchi_ops::create(litchi_core::FileFormat::Docx).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = file.batch(&batch, mode).unwrap();
        let id = property(done.file(), "/body/p[2]", "numId").unwrap();
        assert_ne!(id, "1");
        assert_eq!(property(done.file(), "/body/p[1]", "numId"), Some(id));
    }
}

#[test]
fn relative_run_insertions_keep_the_named_side_of_a_wrapper() {
    for (name, content) in [
        ("ins", "<w:r><w:t>tracked</w:t></w:r>"),
        ("del", "<w:r><w:delText>removed</w:delText></w:r>"),
        ("moveFrom", "<w:r><w:t>old</w:t></w:r>"),
        ("moveTo", "<w:r><w:t>new</w:t></w:r>"),
        ("smartTag", "<w:r><w:t>tag</w:t></w:r>"),
        ("customXml", "<w:r><w:t>custom</w:t></w:r>"),
        (
            "sdt",
            "<w:sdtPr/><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent>",
        ),
    ] {
        let wrapper = format!(r#"<w:{name} w:id="3" w:author="Ann">{content}</w:{name}>"#);
        let data = package(&format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>A</w:t></w:r>{wrapper}<w:r><w:t>B</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
        ));
        for eager in [true, false] {
            let file = open(eager, data.clone());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                for track in ["", r#","revision.author":"Bob""#] {
                    let json = format!(
                        r#"[{{"command":"add","parent":"/body/p[1]","type":"run","after":"/body/p[1]/r[1]","props":{{"text":"NEW"{track}}}}}]"#
                    );
                    let items = litchi_ops::batch::from_bytes(json.as_bytes(), &Default::default())
                        .unwrap();
                    let edit = file.batch(items, mode).unwrap();
                    let ItemResult::Applied(added) = &edit.value()[0] else {
                        panic!("{name} {track}")
                    };
                    let saved = reopen(edit.file(), eager);
                    let path = added.path.as_ref().unwrap().to_string();
                    assert_eq!(path, "/body/p[1]/r[2]", "{name} {track}");
                    assert_eq!(text(&saved, &path), "NEW");
                    let xml = super::document_xml(&saved);
                    let (before, after) = xml.split_once(&wrapper).unwrap();
                    assert!(
                        before.contains(">A<") && before.contains(">NEW<") && after.contains(">B<"),
                        "{xml}"
                    );
                    assert_eq!(
                        edit.patch()
                            .inverse()
                            .apply(edit.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        data
                    );
                }
            }
        }
    }
}

#[test]
fn inline_objects_stay_next_to_their_anchor() {
    let control =
        "<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>Label</w:t></w:r></w:sdtContent></w:sdt>";
    let bytes = package(&format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><w:r><w:t>A</w:t></w:r>{control}<w:r><w:t>B</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
    ));
    let anchor = "/body/p[1]/r[1]";
    let math = "<m:oMath><m:r><m:t>NEW</m:t></m:r></m:oMath>";
    for eager in [false, true] {
        let file = open(eager, bytes.clone());
        for node in [
            NewNode::wire("equation").prop(Key::wire("omml"), math),
            NewNode::wire("bookmark")
                .prop(Key::wire("name"), "NEW")
                .prop(Key::wire("text"), "NEW"),
            NewNode::wire("break").prop(Key::wire("type"), "column"),
            NewNode::wire("field")
                .prop(Key::wire("fieldType"), "PAGE")
                .prop(Key::wire("text"), "NEW"),
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG_URI)
                .prop(Key::wire("alt"), "NEW"),
            NewNode::wire("hyperlink")
                .prop(Key::wire("url"), "https://example.org/")
                .prop(Key::wire("text"), "NEW"),
        ] {
            for (placement, after) in [
                (Placement::before(anchor).unwrap(), false),
                (Placement::after(anchor).unwrap(), true),
            ] {
                let added = file.add("/body/p[1]", node.clone().at(placement)).unwrap();
                let result = reopen(&added.file, eager);
                let xml = super::document_xml(&result);
                let (before, _) = xml.split_once(control).unwrap();
                let token = if node.kind_name() == "break" {
                    "<w:br"
                } else {
                    "NEW"
                };
                let inserted = before.find(token).unwrap_or_else(|| panic!("{xml}"));
                assert_eq!(before.find(">A<").unwrap() < inserted, after, "{xml}");
                result.get(added.path.to_string().as_str()).unwrap();
            }
        }
    }
}

#[test]
fn a_guide_counts_inside_its_run_and_a_later_link_does_not_move_the_anchor() {
    let ruby = "<w:r><w:ruby><w:rt><w:r><w:t>Guide</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>Base</w:t></w:r></w:rubyBase></w:ruby></w:r>";
    let control =
        "<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>Control</w:t></w:r></w:sdtContent></w:sdt>";
    let link = r#"<w:hyperlink w:anchor="ref"><w:r><w:t>Link</w:t></w:r></w:hyperlink>"#;
    let plain = "<w:r><w:t>A</w:t></w:r>";
    for (run, suffix, ordinal) in [(ruby, "", 4), (plain, link, 2)] {
        let p = format!("<w:p>{run}{control}{plain}{suffix}</w:p>");
        let f = open(
            false,
            package(&format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{p}<w:tbl><w:tr><w:tc>{p}</w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>"#
            )),
        );
        for (i, parent) in ["/body/p[1]", "/body/tbl[1]/tr[1]/tc[1]/p[1]"]
            .into_iter()
            .enumerate()
        {
            let target = format!("{parent}/r[1]");
            let added = f
                .add(
                    parent,
                    NewNode::wire("run")
                        .prop(Key::wire("text"), "NEW")
                        .at(Placement::after(target.as_str()).unwrap()),
                )
                .unwrap();
            let result = reopen(&added.file, false);
            assert_eq!(added.path.to_string(), format!("{parent}/r[{ordinal}]"));
            assert_eq!(text(&result, &added.path.to_string()), "NEW");
            let xml = super::document_xml(&result);
            assert_eq!(
                xml.split_once(">NEW<").unwrap().0.matches(control).count(),
                i,
                "{xml}"
            );
        }
    }
}
