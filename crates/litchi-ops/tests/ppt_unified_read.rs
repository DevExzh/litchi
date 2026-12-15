//! Public unified-read coverage for the legacy PowerPoint adapter.
//!
//! The fixture is deliberately authored through the native PPT builder.  The
//! assertions then stay on `File` and its generic node surface, so the test
//! covers both the eager and source-backed owners without duplicating CFB
//! records in the facade test suite.

#![cfg(feature = "ppt")]

use std::io::Cursor;

use litchi_ops::node::{Node, ViewOptions};
use litchi_ops::view::Mode;
use litchi_ops::{Code, File, OpenOptions, SourceMode};
use litchi_ppt::Shape as _;
use litchi_ppt::writer::Builder;

fn presentation_bytes() -> Vec<u8> {
    let mut builder = Builder::new();
    let first = builder.add_slide().expect("first slide");
    builder
        .add_textbox(first, 10, 10, 240, 40, "Quarterly Review")
        .expect("first title");
    builder
        .add_textbox(first, 10, 70, 240, 40, "Revenue grew 25%")
        .expect("first body");

    let second = builder.add_slide().expect("second slide");
    builder
        .add_textbox(second, 10, 10, 240, 40, "Risks")
        .expect("second title");
    builder
        .add_textbox(second, 10, 70, 240, 40, "Follow-up detail")
        .expect("second body");

    builder
        .build()
        .expect("build PPT")
        .to_bytes()
        .expect("encode PPT")
}

fn signed_presentation_bytes() -> Vec<u8> {
    let mut ole = litchi_cfb::OleFile::open(
        Cursor::new(presentation_bytes()),
        litchi_cfb::OleFileLimits::default(),
    )
    .expect("open native PPT package");
    let document = ole
        .open_stream(&["PowerPoint Document"])
        .expect("PowerPoint Document stream");
    let current_user = ole
        .open_stream(&["Current User"])
        .expect("Current User stream");

    let mut writer = litchi_cfb::OleWriter::new();
    writer
        .create_stream(&["PowerPoint Document"], &document)
        .expect("copy document stream");
    writer
        .create_stream(&["Current User"], &current_user)
        .expect("copy current-user stream");
    writer
        .create_stream(&["_signatures"], b"opaque-signature")
        .expect("add signature stream");

    let mut output = Cursor::new(Vec::new());
    writer
        .write_to(&mut output)
        .expect("write signed PPT package");
    output.into_inner()
}

fn eager(bytes: &[u8]) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(SourceMode::Eager),
    )
    .expect("open eager PPT")
}

fn source_file(bytes: &[u8]) -> (tempfile::NamedTempFile, File) {
    let temporary = tempfile::NamedTempFile::new().expect("temporary PPT");
    std::fs::write(temporary.path(), bytes).expect("write temporary PPT");
    let file = litchi_ops::open(temporary.path()).expect("open source-backed PPT");
    (temporary, file)
}

fn child_paths(node: &Node<'_>) -> Vec<String> {
    node.children()
        .map(|child| child.expect("child node").positional_path().to_string())
        .collect()
}

fn query_paths(file: &File, selector: &str) -> Vec<String> {
    file.query(selector)
        .unwrap_or_else(|error| panic!("{selector}: {error}"))
        .map(|node| {
            node.unwrap_or_else(|error| panic!("{selector}: {error}"))
                .positional_path()
                .to_string()
        })
        .collect()
}

fn text(node: &Node<'_>) -> Option<String> {
    node.view()
        .text()
        .expect("node text")
        .map(|text| text.into_owned())
}

fn assert_code(error: &litchi_ops::Error, code: Code) {
    assert_eq!(error.code(), code, "{error}");
}

fn first_shape_id(bytes: &[u8]) -> u32 {
    let package = litchi_ppt::Package::from_bytes(bytes).expect("parse native PPT");
    let presentation = package.presentation().expect("native presentation");
    let slide = presentation
        .slide_at(0)
        .expect("native first slide")
        .expect("first slide exists");
    slide
        .shapes()
        .expect("native first-slide shapes")
        .first()
        .expect("first shape exists")
        .as_textbox()
        .expect("textbox")
        .properties()
        .id
}

fn assert_navigation_and_views(file: &File) {
    assert_eq!(file.format(), Some(litchi_core::FileFormat::Ppt));
    assert_eq!(
        file.root().expect("presentation root").kind(),
        litchi_ops::ElementKind::Presentation
    );

    let root = file.get("/").expect("root");
    assert_eq!(root.positional_path().to_string(), "/");
    assert_eq!(child_paths(&root), ["/slide[1]", "/slide[2]"]);

    let first = file.get("/slide[1]").expect("first slide");
    assert_eq!(first.kind(), litchi_ops::ElementKind::Slide);
    assert_eq!(first.positional_path().to_string(), "/slide[1]");
    assert_eq!(
        child_paths(&first),
        ["/slide[1]/shape[1]", "/slide[1]/shape[2]"]
    );

    let title = file.get("/slide[1]/shape[1]").expect("first title shape");
    assert_eq!(title.kind(), litchi_ops::ElementKind::Shape);
    assert_eq!(title.positional_path().to_string(), "/slide[1]/shape[1]");
    assert_eq!(text(&title).as_deref(), Some("Quarterly Review"));

    let body = file
        .find("/slide[1]/shape[2]")
        .expect("find body shape")
        .expect("body shape exists");
    assert_eq!(text(&body).as_deref(), Some("Revenue grew 25%"));
    assert!(
        file.find("/slide[9]")
            .expect("find missing slide")
            .is_none()
    );
    assert!(
        file.find("/slide[1]/shape[9]")
            .expect("find missing shape")
            .is_none()
    );

    assert_eq!(query_paths(file, "slide"), ["/slide[1]", "/slide[2]"]);
    assert_eq!(
        query_paths(file, "shape"),
        [
            "/slide[1]/shape[1]",
            "/slide[1]/shape[2]",
            "/slide[2]/shape[1]",
            "/slide[2]/shape[2]",
        ]
    );

    let node_json = serde_json::to_value(title.view_with(ViewOptions::default().depth(1)))
        .expect("serialize shape node view");
    assert_eq!(node_json["type"], "shape");
    assert_eq!(node_json["path"], "/slide[1]/shape[1]");
    assert!(node_json.to_string().contains("Quarterly Review"));

    for mode in [Mode::Text, Mode::Annotated, Mode::Outline, Mode::Stats] {
        let rendered = file
            .view(mode)
            .unwrap_or_else(|error| panic!("{mode:?}: {error}"));
        assert!(!rendered.is_empty(), "empty {mode:?} view");
        let json = serde_json::to_value(
            file.view_json(mode)
                .unwrap_or_else(|error| panic!("{mode:?} JSON: {error}")),
        )
        .unwrap_or_else(|error| panic!("serialize {mode:?} JSON: {error}"));
        assert!(!json.is_null(), "null {mode:?} JSON view");
    }

    let text_view = file.view(Mode::Text).expect("text view");
    assert!(text_view.contains("Quarterly Review"));
    assert!(text_view.contains("Follow-up detail"));
}

#[test]
fn navigation_query_views_and_owner_parity_are_public() {
    let bytes = presentation_bytes();
    let (temporary, source) = source_file(&bytes);
    let eager = eager(&bytes);
    let _keep_source_alive = temporary;

    assert_navigation_and_views(&source);
    assert_navigation_and_views(&eager);
    assert_eq!(
        source.text().expect("source text"),
        eager.text().expect("eager text")
    );
    assert_eq!(
        source.view(Mode::Text).expect("source text view"),
        eager.view(Mode::Text).expect("eager text view")
    );
}

#[test]
fn native_shape_id_requires_the_explicit_raw_path_escape() {
    let bytes = presentation_bytes();
    let file = eager(&bytes);
    let shape_id = first_shape_id(&bytes);
    let identity_path = format!("/slide[1]/shape[@id={shape_id}]");

    let ordinary = file
        .get(identity_path.as_str())
        .expect_err("native identity must not be ordinary path syntax");
    assert_code(&ordinary, Code::InvalidPath);

    let raw = litchi_ops::path::raw::path(identity_path.as_str()).expect("raw native-id path");
    let shape = file.get(raw).expect("raw shape lookup");
    assert_eq!(shape.positional_path().to_string(), "/slide[1]/shape[1]");
    assert_eq!(text(&shape).as_deref(), Some("Quarterly Review"));
}

#[test]
fn released_ppt_sources_keep_read_navigation_and_views() {
    let file = litchi_ops::open_bytes_with(
        presentation_bytes(),
        &OpenOptions::new().retain_source(false),
    )
    .expect("open released PPT");

    assert_navigation_and_views(&file);
    assert_eq!(
        file.get("/slide[2]/shape[2]")
            .expect("released shape")
            .view()
            .text()
            .expect("released shape text")
            .as_deref(),
        Some("Follow-up detail")
    );
}

#[test]
fn signed_ppt_remains_readable_through_the_unified_surface() {
    let file = litchi_ops::open_bytes(signed_presentation_bytes()).expect("open signed PPT");
    assert!(file.is_signed());
    assert!(matches!(file, File::Signed(_)));

    assert_eq!(
        file.get("/slide[1]/shape[1]")
            .expect("signed shape")
            .view()
            .text()
            .expect("signed shape text")
            .as_deref(),
        Some("Quarterly Review")
    );
    assert_eq!(
        query_paths(&file, "shape"),
        [
            "/slide[1]/shape[1]",
            "/slide[1]/shape[2]",
            "/slide[2]/shape[1]",
            "/slide[2]/shape[2]",
        ]
    );
    assert!(
        file.view(Mode::Text)
            .expect("signed text view")
            .contains("Risks")
    );
}

#[cfg(any(unix, windows))]
#[test]
fn source_nodes_queries_and_views_refuse_a_changed_ppt_source() {
    let bytes = presentation_bytes();
    let (temporary, file) = source_file(&bytes);
    let node = file.get("/slide[1]/shape[1]").expect("source shape");
    let node_view = node.view();
    let mut query = file.query("shape").expect("source query");
    let root = file.root().expect("source root");
    let mut children = root.children();

    std::fs::write(temporary.path(), b"changed PPT source").expect("change source");

    assert_code(
        &node_view.text().expect_err("stale node view"),
        Code::IoError,
    );
    assert_code(
        &query
            .next()
            .expect("stale query reports one item")
            .expect_err("stale query item"),
        Code::IoError,
    );
    assert_code(
        &children
            .next()
            .expect("stale child reports one item")
            .expect_err("stale child item"),
        Code::IoError,
    );
    assert!(query.next().is_none(), "query fuses after a source error");
    assert!(
        children.next().is_none(),
        "children fuse after a source error"
    );
    assert_code(
        &file.view(Mode::Text).expect_err("stale presentation view"),
        Code::IoError,
    );
}

#[cfg(any(unix, windows))]
#[test]
fn released_positional_projection_still_fences_cached_reads() {
    let temporary = tempfile::NamedTempFile::new().expect("PPT file");
    std::fs::write(temporary.path(), presentation_bytes()).expect("fixture");
    let file = litchi_ops::open_with(temporary.path(), &OpenOptions::new().retain_source(false))
        .expect("released projection");
    let node = file.get("/slide[1]/shape[1]").expect("cached shape");
    let root = file.root().expect("root");
    std::fs::write(temporary.path(), b"changed source").expect("change source");
    assert_code(
        &node
            .view()
            .text()
            .expect_err("cached text must fence source"),
        Code::IoError,
    );
    assert_code(
        &root
            .view()
            .child_count()
            .expect_err("cached catalog must fence source"),
        Code::IoError,
    );
    assert_code(
        &file.view(Mode::Stats).expect_err("stats must fence source"),
        Code::IoError,
    );
}

#[test]
fn selectors_paths_and_raw_properties_share_the_read_registry() {
    let file = eager(&presentation_bytes());
    assert_eq!(
        query_paths(&file, "shape:contains(revenue)"),
        ["/slide[1]/shape[2]"]
    );
    assert_eq!(
        query_paths(&file, "slide > shape[2]"),
        ["/slide[1]/shape[2]"]
    );
    assert_eq!(
        file.get("/slide[last()]/shape[last()]")
            .expect("last shape")
            .positional_path()
            .to_string(),
        "/slide[2]/shape[2]"
    );
    assert_code(
        &file.get("/slide[9]").expect_err("missing"),
        Code::PathNotFound,
    );
    assert_code(
        &file.get("/body/p[1]").expect_err("word axis"),
        Code::UnsupportedPath,
    );
    let node = file.get("/slide[1]/shape[1]").expect("shape");
    let json = serde_json::to_value(node.view()).expect("view");
    assert!(
        json["format"].get("id").is_none(),
        "ordinary node views omit native identity"
    );
    assert!(
        !format!("{node:?}").contains("Quarterly Review"),
        "Debug must redact document text"
    );
}

#[test]
fn native_geometry_retains_typed_emu_values_and_query_units() {
    let file = eager(&presentation_bytes());
    let node = file.get("/slide[1]/shape[1]").expect("shape");
    let view = node.view();
    let geometry: Vec<_> = view.format().expect("geometry").collect();
    for (key, emu) in [
        ("x", 127_000),
        ("y", 127_000),
        ("width", 3_048_000),
        ("height", 508_000),
    ] {
        let property = geometry
            .iter()
            .find(|property| property.key() == key)
            .expect("geometry property");
        assert_eq!(
            property.value(),
            &litchi_ops::node::Value::Length(litchi_ops::value::Length::from_emu(emu))
        );
    }
    assert_eq!(
        query_paths(&file, "shape[x=10pt]"),
        [
            "/slide[1]/shape[1]",
            "/slide[1]/shape[2]",
            "/slide[2]/shape[1]",
            "/slide[2]/shape[2]"
        ]
    );
}

#[test]
fn typed_ppt_nodes_are_shareable_cheap_clones() {
    fn assert_traits<T: Send + Sync + Clone>() {}
    assert_traits::<litchi_ops::format::ppt::Node<'static>>();
    let file = eager(&presentation_bytes());
    let node = file.get("/slide[1]/shape[1]").expect("shape");
    let typed = node.as_ppt().expect("PPT node");
    let copy = typed.clone();
    assert!(std::ptr::eq(
        typed.shape().expect("shape"),
        copy.shape().expect("cloned shape")
    ));
}

#[test]
fn placeholder_queries_preserve_physical_shape_paths() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt");
    let bytes = std::fs::read(path).expect("POI fixture");
    let package = litchi_ppt::Package::from_bytes(&bytes).expect("native PPT");
    let presentation = package.presentation().expect("presentation");
    let mut expected = Vec::new();
    for position in 0..presentation.slide_count() {
        let slide = presentation
            .slide_at(position)
            .expect("slide")
            .expect("present");
        let mut shape_ordinal = 0;
        for shape in slide.shapes().expect("shapes") {
            use litchi_ppt::shapes::ShapeEnum;
            if matches!(
                shape,
                ShapeEnum::TextBox(_) | ShapeEnum::AutoShape(_) | ShapeEnum::Placeholder(_)
            ) {
                shape_ordinal += 1;
            }
            if matches!(shape, ShapeEnum::Placeholder(_)) {
                expected.push(format!("/slide[{}]/shape[{shape_ordinal}]", position + 1));
            }
        }
    }
    assert!(!expected.is_empty(), "fixture must contain placeholders");
    let file = eager(&bytes);
    assert_eq!(query_paths(&file, "slide > placeholder"), expected);
    for path in expected {
        let node = file.get(&path).expect("physical path");
        assert!(matches!(
            node.as_ppt().expect("PPT").shape(),
            Some(litchi_ppt::shapes::ShapeEnum::Placeholder(_))
        ));
    }
}

/// A compound file holding `streams`, as an older `PowerPoint` writes it.
fn legacy_presentation(streams: &[(&str, &[u8])]) -> Vec<u8> {
    let mut writer = litchi_cfb::OleWriter::new();
    for (name, data) in streams {
        writer.create_stream(&[name], data).expect("legacy stream");
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).expect("legacy compound file");
    output.into_inner()
}

fn assert_unsupported_version(bytes: Vec<u8>, name: &str) {
    let directory = tempfile::tempdir().expect("legacy source directory");
    let path = directory.path().join("legacy.ppt");
    std::fs::write(&path, &bytes).expect("write legacy source");
    for mode in [SourceMode::Eager, SourceMode::Auto] {
        let options = OpenOptions::new().source_mode(mode);
        let opened = [
            litchi_ops::open_bytes_with(bytes.clone(), &options),
            litchi_ops::open_with(&path, &options),
        ];
        for result in opened {
            assert_unsupported_version_error(result, name);
        }
    }
    assert_unsupported_version_error(litchi_ops::open_bytes(bytes), name);
}

fn assert_unsupported_version_error(result: litchi_ops::Result<File>, name: &str) {
    let error = match result {
        Ok(_) => panic!("{name} presentation opened"),
        Err(error) => error,
    };
    assert_eq!(error.code(), Code::UnsupportedFormat, "{error}");
    let mut chain = error.to_string();
    let mut cause = std::error::Error::source(&error);
    while let Some(current) = cause {
        chain.push_str(&current.to_string());
        cause = current.source();
    }
    assert!(chain.contains(name), "{chain}");
    assert!(chain.contains("predate the PowerPoint 97"), "{chain}");
}

#[test]
fn powerpoint_95_presentations_are_unsupported_versions() {
    // PowerPoint 95 writes a length-prefixed user name as its Current User
    // stream, `Header` and `PersistentStorage Directory` streams, and a
    // document stream without any UserEditAtom.
    let mut document = vec![0x03, 0, 0, 0, 0xFF, 0xFF, 0, 0];
    document.extend_from_slice(&[0x5A; 120]);
    let bytes = legacy_presentation(&[
        ("Current User", b"\x04\0\0\0USGS"),
        ("Header", &[0x11; 57]),
        ("PersistentStorage Directory", &[0x22; 62]),
        ("PowerPoint Document", &document),
    ]);
    assert_unsupported_version(bytes, "PowerPoint 95");
}

#[test]
fn powerpoint_4_presentations_are_unsupported_versions() {
    let bytes = legacy_presentation(&[
        ("Current User", b"\x04USGS"),
        ("Current ID", &[1, 0, 0, 0]),
        ("PP40", &[0x33; 200]),
    ]);
    assert_unsupported_version(bytes, "PowerPoint 4.0");
}

/// A deck whose document stream ends with a record header declaring more
/// payload than the stream holds.
fn deck_with_overrunning_record() -> Vec<u8> {
    let bytes = presentation_bytes();
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["PowerPoint Document"] {
            data.extend_from_slice(&[0x0F, 0x00, 0xE8, 0x03, 0, 0, 0, 0x70]);
        }
        writer.create_stream(&names, &data).unwrap();
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
fn a_skipped_overrunning_record_surfaces_in_the_tolerance_report() {
    let file = litchi_ops::open_bytes(deck_with_overrunning_record()).unwrap();
    let litchi_ops::ToleranceReport::Ppt(report) = file.tolerance_report().unwrap() else {
        panic!("a PPT report");
    };
    assert!(
        report.defects().iter().any(|entry| matches!(
            entry.defect,
            litchi_ppt::Defect::RecordFraming(litchi_ppt::RecordFramingDefect::UnframedBytes {
                record_type: 0x03E8,
                declared_length: 0x7000_0000,
                skipped_bytes: 8,
            })
        )),
        "{report:?}"
    );
}

#[test]
fn authored_officeart_and_paragraph_properties_are_queryable() {
    use litchi_ppt::transition::{TransitionInfo, TransitionType};
    use litchi_ppt::writer::text_format::TextAlign;
    use litchi_ppt::writer::{
        FillStyle, LineStyleConfig, Paragraph, ShapeColor, ShapeOptions, ShapeProperties,
    };
    let mut b = Builder::new();
    let s = b.add_slide().unwrap();
    b.add_shape_with(
        s,
        ShapeProperties {
            fill: Some(FillStyle::solid_rgb(17, 34, 51)),
            line: Some(LineStyleConfig::with_color_and_width(
                ShapeColor::rgb(17, 51, 85),
                2.0,
            )),
            paragraphs: Some(vec![
                Paragraph::new("日本😀")
                    .with_bullet('•')
                    .align(TextAlign::JustifyLow)
                    .left_margin(24)
                    .first_line_indent(-12),
            ]),
            ..Default::default()
        },
        ShapeOptions::new(),
    )
    .unwrap();
    let png = include_bytes!("../../../test-data/officecli/examples/ppt/ole/thumb-docx.png");
    let image = b.add_picture_data(png.to_vec()).unwrap();
    b.add_shape_with(
        s,
        ShapeProperties {
            shape_type: litchi_ppt::writer::ShapeType::Picture,
            picture_index: Some(image),
            ..Default::default()
        },
        ShapeOptions::new().crop(litchi_ppt::writer::PictureCrop {
            left: 12500,
            top: 25000,
            right: 12345,
            ..Default::default()
        }),
    )
    .unwrap();
    b.set_slide_transition(
        s,
        TransitionInfo::with_type(TransitionType::Wipe)
            .with_direction(litchi_ppt::transition::TransitionDirection::FromLeft),
    )
    .unwrap();
    let bytes = b.build().unwrap().to_bytes().unwrap();
    for file in [eager(&bytes), litchi_ops::open_bytes(bytes).unwrap()] {
        let prop = |path: &str, key: &str| {
            file.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .map(|p| p.to_string())
        };
        for (path, key, value) in [
            ("/slide[1]/picture[1]", "cropLeft", "12.5"),
            ("/slide[1]/picture[1]", "cropTop", "25"),
            ("/slide[1]/picture[1]", "crop", "12.5,25,12.344,0"),
            ("/slide[1]", "transition", "wipe"),
            ("/slide[1]/shape[1]", "geometry", "rect"),
            ("/slide[1]/shape[1]", "fill", "#112233"),
            ("/slide[1]/shape[1]", "line", "#113355"),
            ("/slide[1]/shape[1]/paragraph[1]", "list", "bullet"),
            ("/slide[1]/shape[1]/paragraph[1]", "align", "justLow"),
        ] {
            assert_eq!(prop(path, key).as_deref(), Some(value), "{path} {key}");
        }
        let paragraph = file.get("/slide[1]/shape[1]/paragraph[1]").unwrap();
        let indent = paragraph
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "indent")
            .unwrap();
        assert_eq!(
            indent.into_value(),
            litchi_ops::node::Value::Length(litchi_ops::value::Length::from_emu(-57_150))
        );
        let align = paragraph
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "align")
            .unwrap();
        assert_eq!(
            align.into_value(),
            litchi_ops::node::Value::Token("justLow")
        );
    }
}

#[test]
fn random_bars_transition_reads_as_the_pptx_token() {
    use litchi_ppt::transition::{TransitionInfo, TransitionType};
    let mut b = Builder::new();
    let s = b.add_slide().unwrap();
    b.set_slide_transition(
        s,
        TransitionInfo::with_type(TransitionType::RandomBars)
            .with_direction(litchi_ppt::transition::TransitionDirection::Vertical),
    )
    .unwrap();
    let bytes = b.build().unwrap().to_bytes().unwrap();
    let transition = |file: &File| {
        file.get("/slide[1]")
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "transition")
            .map(|p| p.to_string())
    };
    let value = transition(&eager(&bytes)).unwrap();
    assert_eq!(value, "randomBar");
    assert_eq!(
        transition(&litchi_ops::open_bytes(bytes).unwrap()).as_deref(),
        Some("randomBar")
    );
    // The value read from PPT is accepted as is by the PPTX writer.
    #[cfg(feature = "pptx")]
    {
        let pptx = include_bytes!(
            "../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx"
        );
        let edited = litchi_ops::open_bytes(pptx.to_vec())
            .unwrap()
            .set(
                "/slide[1]",
                litchi_ops::props! { litchi_ops::Key::wire("transition") => value },
            )
            .unwrap();
        assert_eq!(transition(&edited).as_deref(), Some("randomBar"));
    }
}

#[test]
fn repeated_shape_queries_keep_properties_local_to_each_slide() {
    let bytes = presentation_bytes();
    let source = eager(&bytes);
    let nodes = source
        .query("shape")
        .unwrap()
        .collect::<Result<Vec<_>, _>>()
        .unwrap();
    assert_eq!(nodes.len(), 4);
    let expected: Vec<_> = nodes
        .iter()
        .map(|node| {
            let file = eager(&bytes);
            let fresh = file
                .get(node.positional_path().to_string().as_str())
                .unwrap();
            serde_json::to_vec(&fresh.view()).unwrap()
        })
        .collect();
    for index in [0, 1, 0, 2, 3, 2, 1, 0] {
        assert_eq!(
            serde_json::to_vec(&nodes[index].view()).unwrap(),
            expected[index]
        );
    }
}
