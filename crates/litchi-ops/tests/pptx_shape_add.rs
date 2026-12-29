//! The unified creation-to-publication loop uses native text-box authoring.
#![cfg(feature = "pptx")]
use litchi_core::{FileFormat, Position};
use litchi_ops::node::Value;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{Code, File, NewNode, OpenOptions, Placement, SourceMode, props};

fn shape() -> NewNode<'static> {
    NewNode::wire("shape")
        .prop(litchi_ops::Key::wire("width"), "2in")
        .prop(litchi_ops::Key::wire("height"), "1in")
}
fn slide() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
}
fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}
fn length(file: &File, path: &str, key: &str) -> i64 {
    let node = file.get(path).unwrap();
    let prop = node
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .unwrap();
    let Value::Length(value) = prop.value() else {
        panic!("length property")
    };
    value.emu()
}
#[test]
fn added_table_columns_fill_the_frame() {
    use litchi_ops::Key;

    let file = slide()
        .add(
            "/slide[1]",
            NewNode::wire("table")
                .prop(Key::wire("width"), "1000001")
                .prop(Key::wire("cols"), 7)
                .prop(Key::wire("rows"), 1),
        )
        .unwrap()
        .file;
    let file = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    let width = (1..=7)
        .map(|col| length(&file, &format!("/slide[1]/table[1]/col[{col}]"), "width"))
        .sum::<i64>();
    assert_eq!(width, 1_000_001);
}

fn slide_xml(file: &File) -> String {
    use std::io::{Cursor, Read as _};
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut xml = String::new();
    zip.by_name("ppt/slides/slide1.xml")
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

#[test]
fn command_add_preserves_line_breaks_in_shape_text() {
    use litchi_ops::{BatchItem, BatchMode};

    let source = slide();
    let expected = "first\nsecond & third\nlast";
    let set = source
        .add("/slide[1]", shape())
        .unwrap()
        .file
        .set(
            "/slide[1]/shape[1]",
            props! { litchi_ops::Key::wire("text") => expected },
        )
        .unwrap();
    for kind in ["shape", "textbox"] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/slide[1]".into());
        add.kind = Some(kind.into());
        add.props = Some(litchi_ops::Props::from_wire([
            ("text", expected),
            ("width", "2in"),
            ("height", "1in"),
        ]));
        let result = source.batch([add], BatchMode::Atomic).unwrap();
        let file = litchi_ops::open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(slide_xml(&file), slide_xml(&set));
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(file.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        for doc in [&file, replay.file()] {
            assert_eq!(text(doc, "/slide[1]/shape[1]"), expected);
            assert_eq!(
                text(doc, "/slide[1]/shape[1]/paragraph[2]"),
                "second & third"
            );
            assert_eq!(doc.get("/slide[1]/shape[1]").unwrap().children().count(), 3);
            #[cfg(all(feature = "conversion", feature = "ppt"))]
            {
                let converted = doc.convert_to(FileFormat::Ppt).unwrap();
                let ppt = litchi_ops::open_bytes(converted.output).unwrap();
                assert_eq!(
                    text(&ppt, "/slide[1]/shape[1]/paragraph[2]"),
                    "second & third"
                );
            }
        }
    }
}

#[test]
fn command_add_and_replay_keep_soft_breaks_in_one_paragraph() {
    use litchi_ops::{BatchItem, BatchMode};
    let mut add = BatchItem::new("add");
    add.parent = Some("/slide[1]".into());
    add.kind = Some("shape".into());
    add.props = Some(litchi_ops::Props::from_wire([
        ("text", "one\u{b}two\nthree"),
        ("width", "2in"),
        ("height", "1in"),
    ]));
    let file = slide().apply(add).unwrap().into_file();
    let replay = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    for doc in [&file, replay.file()] {
        assert_eq!(doc.get("/slide[1]/shape[1]").unwrap().children().count(), 2);
        assert_eq!(text(doc, "/slide[1]/shape[1]/paragraph[1]"), "one\ntwo");
        doc.get("/slide[1]/shape[1]/paragraph[1]/linebreak[1]")
            .unwrap();
    }
}

#[test]
fn create_populate_edit_save_and_reopen_without_native_escape_hatches() {
    let source = litchi_ops::create(FileFormat::Pptx).unwrap();
    let before = source.to_bytes().unwrap();
    let commit = source
        .edit(|edit| {
            let slide = edit.add(
                "/",
                NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "Blank"),
            )?;
            let first = edit.add(
                &slide,
                shape()
                    .prop(litchi_ops::Key::wire("text"), "<&> first")
                    .prop(litchi_ops::Key::wire("x"), "-1in")
                    .prop(litchi_ops::Key::wire("y"), "36pt"),
            )?;
            assert_eq!(first.to_string(), "/slide[1]/shape[1]");
            edit.set(
                &first,
                props! { litchi_ops::Key::wire("text") => "edited & <escaped>" },
            )?;
            let second = edit.add(
                &slide,
                NewNode::wire("textbox")
                    .prop(litchi_ops::Key::wire("width"), "2in")
                    .prop(litchi_ops::Key::wire("height"), "1in"),
            )?;
            assert_eq!(second.to_string(), "/slide[1]/shape[2]");
            Ok(())
        })
        .unwrap();
    let file = commit.file();
    assert_eq!(text(file, "/slide[1]/shape[1]"), "edited & <escaped>");
    assert_eq!(text(file, "/slide[1]/shape[2]"), "");
    for (key, value) in [
        ("x", -914_400),
        ("y", 457_200),
        ("width", 1_828_800),
        ("height", 914_400),
    ] {
        assert_eq!(length(file, "/slide[1]/shape[1]", key), value);
    }
    assert_eq!(length(file, "/slide[1]/shape[2]", "x"), 0);
    assert_eq!(length(file, "/slide[1]/shape[2]", "y"), 0);
    assert_eq!(source.to_bytes().unwrap(), before);
    assert_eq!(
        commit.patch().apply(&source).unwrap().to_bytes().unwrap(),
        file.to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(file)
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("authored.pptx");
    file.save_as(&path).unwrap();
    let reopened = litchi_ops::open(&path).unwrap();
    assert_eq!(text(&reopened, "/slide[1]/shape[1]"), "edited & <escaped>");
}
#[test]
fn shape_paths_count_only_direct_shape_siblings() {
    let source = litchi_pptx::Package::new().unwrap();
    let mut edit = source.edit().unwrap();
    edit.insert_slide(Position::new(0), "Blank").unwrap();
    edit.add_table(
        Position::new(0),
        &[vec!["table\r\ncell".into()]],
        (0, 0, 914400, 914400),
    )
    .unwrap();
    edit.add_rectangle(Position::new(0), (0, 0, 914400, 914400), None)
        .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let source =
        litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager))
            .unwrap();
    assert_eq!(
        text(&source, "/slide[1]/table[1]/tr[1]/tc[1]"),
        "table\r\ncell"
    );
    let before = source.to_bytes().unwrap();
    let added = source
        .add(
            "/slide[1]",
            shape().prop(litchi_ops::Key::wire("text"), "after table and rectangle"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/slide[1]/shape[2]");
    assert_eq!(
        text(&added.file, "/slide[1]/shape[2]"),
        "after table and rectangle"
    );
    assert!(added.file.get("/slide[1]/table[1]").is_ok());
    let changed = added
        .file
        .set(
            &added.path,
            props! { litchi_ops::Key::wire("text") => "selected new shape" },
        )
        .unwrap();
    assert_eq!(text(&changed, "/slide[1]/shape[2]"), "selected new shape");
    assert_eq!(source.to_bytes().unwrap(), before);
}
#[test]
fn shape_addition_has_strict_properties_placement_and_atomic_limits() {
    let source = slide();
    let before = source.to_bytes().unwrap();
    for (node, code) in [
        (NewNode::wire("shape"), Code::MissingProperty),
        (
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("width"), 0)
                .prop(litchi_ops::Key::wire("height"), "1in"),
            Code::InvalidValue,
        ),
        (
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("width"), "-1in")
                .prop(litchi_ops::Key::wire("height"), "1in"),
            Code::InvalidValue,
        ),
        (
            shape().prop(litchi_ops::Key::wire("text"), "bad\u{0}"),
            Code::InvalidValue,
        ),
        (
            shape().prop(litchi_ops::Key::wire("zorder"), "ignored?"),
            Code::InvalidValue,
        ),
        (
            shape().prop(litchi_ops::Key::wire("opacity"), "0.5"),
            Code::UnsupportedProperty,
        ),
        (
            shape()
                .prop(litchi_ops::Key::wire("x"), 1)
                .prop(litchi_ops::Key::wire("x"), 2),
            Code::InvalidArgument,
        ),
        (
            shape().at(Placement::Position(Position::new(1))),
            Code::OutOfRange,
        ),
    ] {
        assert_eq!(source.add("/slide[1]", node).unwrap_err().code(), code);
        assert_eq!(source.to_bytes().unwrap(), before);
    }
    assert_eq!(
        source.add("/", shape()).unwrap_err().code(),
        Code::UnsupportedType
    );
    let limits = SemanticLimits::builder()
        .max_staged_bytes(35)
        .unwrap()
        .build()
        .unwrap();
    assert!(
        source
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |edit| edit.add(
                    "/slide[1]",
                    shape().prop(litchi_ops::Key::wire("text"), "abc")
                )
            )
            .is_ok()
    );
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| {
                edit.add(
                    "/slide[1]",
                    shape().prop(litchi_ops::Key::wire("text"), "abcd"),
                )
            },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::LimitExceeded);
    assert_eq!(source.to_bytes().unwrap(), before);
    let deferred = litchi_ops::open_bytes(before.clone()).unwrap();
    let source_added = deferred
        .add("/slide[1]", shape())
        .expect("the source-backed owner admits top-level text-box insertion");
    assert_eq!(source_added.path.to_string(), "/slide[1]/shape[1]");
    assert_eq!(text(&source_added.file, "/slide[1]/shape[1]"), "");
    let added = source.add("/slide[1]", shape()).unwrap();
    let resized = added
        .file
        .set(
            &added.path,
            props! { litchi_ops::Key::wire("width") => "3in" },
        )
        .unwrap();
    assert_eq!(length(&resized, "/slide[1]/shape[1]", "width"), 2_743_200);
}

#[test]
fn source_shape_add_is_reversible_and_keeps_source_adoption() {
    let eager = slide();
    let source = litchi_ops::open_bytes_with(
        eager.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(SourceMode::Auto),
    )
    .unwrap();
    let before = source.to_bytes().unwrap();
    let added = source
        .add(
            "/slide[1]",
            shape().prop(litchi_ops::Key::wire("text"), "source & <text>"),
        )
        .expect("source-backed text-box insertion");
    assert_eq!(added.path.to_string(), "/slide[1]/shape[1]");
    assert_eq!(
        text(&added.file, &added.path.to_string()),
        "source & <text>"
    );
    assert_eq!(source.to_bytes().unwrap(), before);
    let commit = source
        .edit(|edit| {
            edit.add(
                "/slide[1]",
                shape().prop(litchi_ops::Key::wire("text"), "transaction shape"),
            )
        })
        .expect("source-backed managed shape insertion");
    assert_eq!(
        commit.patch().apply(&source).unwrap().to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let updated = added
        .file
        .set(
            &added.path,
            props! { litchi_ops::Key::wire("text") => "edited source shape" },
        )
        .unwrap();
    assert_eq!(text(&updated, "/slide[1]/shape[1]"), "edited source shape");
    let reopened = litchi_ops::open_bytes(updated.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, "/slide[1]/shape[1]"), "edited source shape");
}

#[test]
fn warnings_keep_text_boxes_without_a_direct_paint() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, Props};
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [
        ("opacity", "0.8"),
        ("lineOpacity", "0.4"),
        ("gradient", "radial:FFE66D-FF6B35-center"),
    ] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/slide[1]".into());
        item.kind = Some("shape".into());
        item.props = Some(Props::from_wire([
            ("text", "Subtitle"),
            ("width", "2in"),
            ("height", "1in"),
            (key, value),
        ]));
        let saved = slide().apply_with(&item, &warn).unwrap();
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
        assert_eq!(text(saved.file(), "/slide[1]/shape[1]"), "Subtitle");
    }
}

#[test]
fn shape_batches_preserve_atomic_and_best_effort_boundaries() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};
    let source = slide();
    let before = source.to_bytes().unwrap();
    let commands = || {
        [false, true, false].into_iter().map(|invalid| {
            let mut item = BatchItem::new("add");
            item.parent = Some("/slide[1]".into());
            item.kind = Some("shape".into());
            let props = Props::new()
                .with(litchi_ops::Key::wire("text"), "batch text")
                .with(litchi_ops::Key::wire("width"), "1in")
                .with(litchi_ops::Key::wire("height"), "1in");
            item.props = Some(if invalid {
                props.with(litchi_ops::Key::wire("opacity"), "0.5")
            } else {
                props
            });
            item
        })
    };
    assert_eq!(
        source
            .batch(commands(), BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(1)
    );
    let result = source.batch(commands(), BatchMode::BestEffort).unwrap();
    assert!(matches!(&result.value()[1], ItemResult::Failed(error) if error.item() == Some(1)));
    assert_eq!(text(result.file(), "/slide[1]/shape[2]"), "batch text");
    assert!(result.file().get("/slide[1]/shape[3]").is_err());
    assert_eq!(source.to_bytes().unwrap(), before);
}

#[test]
fn authored_text_preserves_escaping_whitespace_and_unicode() {
    let source = slide();
    for value in [
        "<&> \"quotes\" 'apostrophe'",
        " leading\tand\ntrailing ",
        "line\rbreak\r\nend",
        "你好 🙂",
    ] {
        let added = source
            .add(
                "/slide[1]",
                shape().prop(litchi_ops::Key::wire("text"), value),
            )
            .unwrap();
        assert_eq!(text(&added.file, "/slide[1]/shape[1]"), value);
        let reopened = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
        assert_eq!(text(&reopened, "/slide[1]/shape[1]"), value);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let original = litchi_ops::open_bytes_with(
                added.file.to_bytes().unwrap(),
                &OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            let replacement = format!("updated\r{value}");
            let commit = original
                .edit(|edit| {
                    edit.set(
                        "/slide[1]/shape[1]",
                        props! { litchi_ops::Key::wire("text") => replacement.as_str() },
                    )
                })
                .unwrap();
            assert_eq!(text(commit.file(), "/slide[1]/shape[1]"), replacement);
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn preset_shapes_are_ordinary_shapes_on_source_and_eager_slides() {
    let bytes = slide().to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let added = file
            .add(
                "/slide[1]",
                shape().prop(litchi_ops::Key::wire("geometry"), "ellipse"),
            )
            .unwrap();
        let xml = added.get("/slide[1]/shape[1]").unwrap();
        let mut formats = xml.view().format().unwrap();
        assert_eq!(
            formats
                .find(|p| p.key() == "geometry")
                .unwrap()
                .value()
                .to_string(),
            "ellipse"
        );
        let saved = added.to_bytes().unwrap();
        let reopened = litchi_pptx::Package::from_bytes(&saved).unwrap();
        let presentation = reopened.presentation().unwrap();
        let slide = presentation.slide(0).unwrap().unwrap();
        let scene = slide.scene().unwrap();
        let shape = scene.roots().next().unwrap();
        let bytes = shape.view().xml().unwrap();
        assert!(!bytes.windows(6).any(|b| b == b"txBox="));
    }
}

#[test]
fn command_add_allows_notes_and_placeholder_paragraphs() {
    use litchi_ops::{BatchItem, Props};
    for (kind, target) in [("notes", "notes"), ("placeholder", "shape[1]")] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/slide[1]".into());
        add.kind = Some(kind.into());
        let mut props = Props::from_wire([("text", "first\nsecond")]);
        if kind == "placeholder" {
            props.push(litchi_ops::Key::wire("phType"), "body");
        }
        add.props = Some(props);
        let file = slide().apply(add).unwrap().into_file();
        assert_eq!(
            text(&file, &format!("/slide[1]/{target}/paragraph[2]")),
            "second"
        );
    }
}

#[test]
fn notes_with_a_lone_carriage_return_report_invalid_text() {
    use litchi_ops::{BatchItem, Props};
    for input in ["first\rsecond", "first\rsecond\nthird", "a\r\nb\r"] {
        let mut add = BatchItem::new("add");
        add.parent = Some("/slide[1]".into());
        add.kind = Some("notes".into());
        add.props = Some(Props::from_wire([("TeXt", input)]));
        let file = slide();
        let before = file.to_bytes().unwrap();
        let error = file.apply(add).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{error}");
        assert_eq!(error.property_wire(), Some("TeXt"));
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

#[test]
fn warning_names_the_skipped_notes_assignment_and_preserves_the_slide_name_edit() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    let mut set = BatchItem::new("set");
    set.path = Some("/slide[1]".into());
    set.props = Some(Props::from_wire([("NoTeS", "a\nb"), ("name", "Renamed")]));
    let file = slide();
    let result = file
        .apply_with(&set, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(result.value().warnings[0].property_wire(), Some("NoTeS"));
    assert!(result.diagnostics().changed());
}

#[test]
fn placeholder_soft_break_warning_keeps_the_type() {
    use litchi_ops::{
        BatchItem, Props,
        batch::{Options, Unsupported},
    };
    let mut item = BatchItem::new("add");
    item.kind = Some("placeholder".into());
    item.parent = Some("/slide[1]".into());
    item.props = Some(Props::from_wire([("phType", "body"), ("TeXt", "a\u{b}b")]));
    let result = slide()
        .apply_with(item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    let warning = &result.value().warnings[0];
    assert_eq!(warning.property_wire(), Some("TeXt"));
    assert_eq!(warning.code(), Code::UnsupportedProperty);
    assert!(result.file().get("/slide[1]/shape[1]").is_ok());
}

#[test]
fn dumping_a_notes_page_reports_one_omission_per_slide() {
    use litchi_ops::Key;
    let blank = slide();
    assert!(blank.dump().unwrap().warnings().is_empty());
    let deck = blank
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .set("/slide[1]", props! {Key::wire("notes") => "First\nline"})
        .unwrap()
        .set("/slide[2]", props! {Key::wire("notes") => "Second"})
        .unwrap();
    let source = deck.to_bytes().unwrap();
    for file in [deck, litchi_ops::open_bytes(source).unwrap()] {
        let dump = file.dump().unwrap();
        let notes = dump
            .warnings()
            .iter()
            .filter(|e| e.property_wire() == Some("notes"))
            .collect::<Vec<_>>();
        assert_eq!(notes.len(), 2);
        assert!(notes[0].message().contains("/slide[1]"));
        assert!(notes[1].message().contains("/slide[2]"));
    }
}

#[test]
fn transparent_fills_and_outline_colors_keep_their_alpha() {
    use litchi_ops::Key;
    let deck = slide();
    let shape = shape()
        .prop(Key::wire("fill"), "00000000")
        .prop(Key::wire("line"), "#23567980:2pt")
        .prop(Key::wire("text"), "Visible");
    let edited = deck.add("/slide[1]", shape).unwrap().file;
    let xml = slide_xml(&edited);
    assert!(xml.contains(r#"val="000000"><a:alpha val="0"/>"#), "{xml}");
    assert!(
        xml.contains(r#"val="235679"><a:alpha val="50196"/>"#),
        "{xml}"
    );
    let bytes = edited.to_bytes().unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let path = "/slide[1]/shape[1]";
    let again = reopened
        .set(
            path,
            props! {Key::wire("fill")=>"#00000000",Key::wire("line")=>"80235679"},
        )
        .unwrap();
    assert_eq!(again.to_bytes().unwrap(), bytes);
    let changed = again
        .set(path, props! {Key::wire("fill")=>"40FFA500"})
        .unwrap();
    assert!(slide_xml(&changed).contains(r#"val="FFA500"><a:alpha val="25098"/>"#));
    let connector = NewNode::wire("connector")
        .prop(Key::wire("from"), "")
        .prop(Key::wire("to"), "")
        .prop(Key::wire("color"), "80123456");
    let xml = slide_xml(&changed.add("/slide[1]", connector).unwrap().file);
    assert!(xml.contains(r#"val="123456"><a:alpha val="50196"/>"#));
    assert!(!xml.contains("stCxn") && !xml.contains("endCxn"));
}

/// PowerPoint opens a connector with a text body and shows none of its text.
#[test]
fn a_connector_takes_no_text() {
    use litchi_ops::Key;

    let connector = || NewNode::wire("connector").prop(Key::wire("width"), "2in");
    let file = slide().add("/slide[1]", connector()).unwrap().file;
    let added = file
        .add("/slide[1]", connector().prop(Key::wire("text"), "yes"))
        .unwrap_err();
    let set = file
        .set(
            "/slide[1]/connector[1]",
            props! { Key::wire("text") => "yes" },
        )
        .unwrap_err();
    for error in [added, set] {
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("text"));
        assert!(format!("{error}").contains("text box"), "{error}");
    }
}

#[path = "pptx_shape_add/placement.rs"]
mod placement;
