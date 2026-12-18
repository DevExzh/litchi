//! Unified immutable writes for legacy PowerPoint presentations.
//!
//! The fixture is authored by the native PPT writer and is then opened through
//! both the byte/eager and filesystem/positional owner routes.  Assertions use
//! only the public [`litchi_ops::File`] surface; the native package is used
//! separately only to verify that a published edit can be reopened.

#![cfg(feature = "ppt")]

use std::io::Cursor;

use litchi_core::selector::{Path as SelectorPath, Query, Scope};
use litchi_ops::node::Value;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{BatchItem, BatchMode, Code, File, OpenOptions, Props, SourceMode, props};
use litchi_ppt::writer::Builder;

const FIRST: &str = "/slide[1]/shape[1]";
const SECOND: &str = "/slide[2]/shape[1]";

fn fixture() -> Vec<u8> {
    let mut builder = Builder::new();
    let first = builder.add_slide().expect("first slide");
    builder
        .set_slide_timing(first, litchi_ppt::writer::SlideTiming::default())
        .expect("editable timing record");
    builder
        .add_textbox(first, 10, 10, 240, 40, "first")
        .expect("first textbox");
    builder
        .add_textbox(first, 10, 70, 240, 40, "other")
        .expect("second textbox");

    let second = builder.add_slide().expect("second slide");
    builder
        .set_slide_timing(second, litchi_ppt::writer::SlideTiming::default())
        .expect("editable timing record");
    builder
        .add_textbox(second, 10, 10, 240, 40, "second")
        .expect("third textbox");
    builder
        .add_textbox(second, 10, 70, 240, 40, "untouched")
        .expect("fourth textbox");

    builder
        .build()
        .expect("build PPT fixture")
        .to_bytes()
        .expect("serialize PPT fixture")
}

fn signed_fixture() -> Vec<u8> {
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(fixture()), litchi_cfb::OleFileLimits::default())
            .expect("open PPT fixture");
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
        .expect("copy Current User stream");
    writer
        .create_stream(&["_signatures"], b"opaque-signature")
        .expect("add signature stream");
    let mut bytes = Cursor::new(Vec::new());
    writer.write_to(&mut bytes).expect("write signed PPT");
    bytes.into_inner()
}

fn eager(bytes: &[u8]) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(SourceMode::Eager),
    )
    .expect("open eager PPT")
}

fn source(bytes: &[u8]) -> (tempfile::TempDir, File) {
    let directory = tempfile::tempdir().expect("PPT source directory");
    let path = directory.path().join("source.ppt");
    std::fs::write(&path, bytes).expect("write PPT source");
    let file = litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto))
        .expect("open positional PPT");
    (directory, file)
}

fn each_owner(bytes: &[u8], mut test: impl FnMut(File)) {
    test(eager(bytes));
    let (_directory, file) = source(bytes);
    test(file);
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .text()
        .unwrap_or_else(|error| panic!("read {path}: {error}"))
        .expect("text-bearing shape")
        .into_owned()
}

fn length(file: &File, path: &str, key: &str) -> i64 {
    let node = file
        .get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"));
    let property = node
        .view()
        .format()
        .unwrap_or_else(|error| panic!("read {path} properties: {error}"))
        .find(|property| property.key() == key)
        .unwrap_or_else(|| panic!("missing {key} on {path}"));
    let Value::Length(value) = property.value() else {
        panic!("{key} is not a length")
    };
    value.emu()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap_or_else(|error| panic!("read {path} properties: {error}"))
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn hidden(file: &File, path: &str) -> bool {
    property(file, path, "hidden").as_deref() == Some("true")
}

fn scoped_shapes() -> Query<'static> {
    Query::parse("shape")
        .expect("shape query")
        .with_scope(Scope::Path(Box::new(
            SelectorPath::parse("/slide[1]").expect("slide scope"),
        )))
}

fn batch_set(path: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

#[test]
fn shape_text_and_geometry_round_trip_without_mutating_the_source() {
    let bytes = fixture();
    each_owner(&bytes, |source| {
        let before = source.to_bytes().expect("source bytes");
        let updated = source
            .set(
                FIRST,
                props! {
                    litchi_ops::Key::wire("text") => "changed & <escaped>",
                    litchi_ops::Key::wire("x") => "1in",
                    litchi_ops::Key::wire("y") => "2in",
                    litchi_ops::Key::wire("width") => "3in",
                    litchi_ops::Key::wire("height") => "4in",
                },
            )
            .expect("shape write");

        assert_eq!(text(&updated, FIRST), "changed & <escaped>");
        assert_eq!(length(&updated, FIRST, "x"), 914_400);
        assert_eq!(length(&updated, FIRST, "y"), 1_828_800);
        assert_eq!(length(&updated, FIRST, "width"), 2_743_200);
        assert_eq!(length(&updated, FIRST, "height"), 3_657_600);
        assert_eq!(text(&updated, SECOND), "second");
        assert_eq!(text(&source, FIRST), "first");
        assert_eq!(source.to_bytes().expect("unchanged source"), before);

        let reopened = eager(&updated.to_bytes().expect("serialize update"));
        assert_eq!(text(&reopened, FIRST), "changed & <escaped>");
        assert_eq!(length(&reopened, FIRST, "height"), 3_657_600);

        let noop = source
            .set(
                FIRST,
                props! {
                    litchi_ops::Key::wire("text") => "first",
                    litchi_ops::Key::wire("x") => "10pt",
                    litchi_ops::Key::wire("y") => "10pt",
                    litchi_ops::Key::wire("width") => "240pt",
                    litchi_ops::Key::wire("height") => "40pt",
                },
            )
            .expect("equal properties are a no-op");
        assert_eq!(noop.to_bytes().expect("no-op bytes"), before);
    });
}

#[test]
fn scoped_queries_and_slide_visibility_write_only_selected_nodes() {
    let bytes = fixture();
    each_owner(&bytes, |source| {
        let updated = source
            .set(
                scoped_shapes(),
                props! { litchi_ops::Key::wire("text") => "scoped" },
            )
            .expect("scoped shape write");
        assert_eq!(text(&updated, "/slide[1]/shape[1]"), "scoped");
        assert_eq!(text(&updated, "/slide[1]/shape[2]"), "scoped");
        assert_eq!(text(&updated, SECOND), "second");

        let hidden_slide = updated
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("hidden") => true },
            )
            .expect("hide slide");
        assert!(hidden(&hidden_slide, "/slide[1]"));
        let released = litchi_ops::open_bytes_with(
            hidden_slide.to_bytes().expect("hidden bytes"),
            &OpenOptions::new().retain_source(false),
        )
        .expect("released projection");
        assert!(hidden(&released, "/slide[1]"));
        assert!(!hidden(&hidden_slide, "/slide[2]"));
        let visible_slide = hidden_slide
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("hidden") => false },
            )
            .expect("show slide");
        assert!(!hidden(&visible_slide, "/slide[1]"));
    });
}

#[test]
fn edit_history_batch_modes_and_rollback_are_atomic() {
    let bytes = fixture();
    each_owner(&bytes, |source| {
        let before = source.to_bytes().expect("source bytes");
        let commit = source
            .edit(|edit| {
                edit.set(FIRST, props! { litchi_ops::Key::wire("text") => "staged" })?;
                edit.set(
                    SECOND,
                    props! { litchi_ops::Key::wire("text") => "second staged" },
                )
            })
            .expect("transaction");
        assert!(commit.diagnostics().changed());
        let reopened = eager(&before);
        assert_eq!(
            commit
                .patch()
                .apply(&reopened)
                .expect("a byte-identical copy takes the patch")
                .to_bytes()
                .expect("publish reopened replay"),
            commit.file().to_bytes().expect("publish committed file")
        );
        assert_eq!(text(commit.file(), FIRST), "staged");
        assert_eq!(
            commit
                .patch()
                .apply(&source)
                .expect("replay patch")
                .to_bytes()
                .expect("replayed bytes"),
            commit.file().to_bytes().expect("commit bytes")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .expect("inverse patch")
                .to_bytes()
                .expect("inverse bytes"),
            before
        );

        let noop = source
            .edit(|edit| edit.set(FIRST, props! { litchi_ops::Key::wire("text") => "first" }))
            .expect("transactional no-op");
        assert!(noop.patch().is_noop());
        assert!(!noop.diagnostics().changed());

        let poisoned = source.edit(|edit| {
            edit.set(
                FIRST,
                props! { litchi_ops::Key::wire("text") => "discarded" },
            )?;
            let _ = edit.set(FIRST, props! { litchi_ops::Key::wire("id") => 1 });
            Ok::<_, litchi_ops::Error>(())
        });
        assert!(poisoned.is_err());
        assert_eq!(source.to_bytes().expect("source after rollback"), before);

        let commands = || {
            [
                batch_set(
                    FIRST,
                    Props::new().with(litchi_ops::Key::wire("text"), "batch changed"),
                ),
                batch_set(FIRST, Props::new().with(litchi_ops::Key::wire("id"), 1)),
                batch_set(
                    SECOND,
                    Props::new().with(litchi_ops::Key::wire("text"), "batch later"),
                ),
            ]
        };
        let atomic = source
            .batch(commands(), BatchMode::Atomic)
            .expect_err("atomic batch failure");
        assert_eq!(atomic.item(), Some(1));
        assert_eq!(source.to_bytes().expect("atomic source"), before);

        let best_effort = source
            .batch(commands(), BatchMode::BestEffort)
            .expect("best effort batch");
        assert_eq!(text(best_effort.file(), FIRST), "batch changed");
        assert_eq!(text(best_effort.file(), SECOND), "batch later");
        assert!(matches!(
            &best_effort.value()[1],
            litchi_ops::ItemResult::Failed(error) if error.item() == Some(1)
        ));
        assert_eq!(text(&source, FIRST), "first");
    });
}

#[test]
fn unsupported_properties_invalid_values_and_limits_leave_input_unchanged() {
    let bytes = fixture();
    each_owner(&bytes, |source| {
        let before = source.to_bytes().expect("source bytes");
        assert_eq!(
            source
                .set(FIRST, props! { litchi_ops::Key::wire("id") => 1 })
                .expect_err("read-only id")
                .code(),
            Code::UnsupportedProperty
        );
        assert_eq!(
            source
                .set(FIRST, props! { litchi_ops::Key::wire("width") => "-1pt" })
                .expect_err("negative width")
                .code(),
            Code::InvalidValue
        );
        assert_eq!(
            source
                .edit_with_options(
                    litchi_ops::EditOptions::new().semantic_limits(
                        SemanticLimits::builder()
                            .max_operations(1)
                            .expect("operation limit")
                            .build()
                            .expect("limits")
                    ),
                    |edit| {
                        edit.set(FIRST, props! { litchi_ops::Key::wire("text") => "one" })?;
                        edit.set(SECOND, props! { litchi_ops::Key::wire("text") => "two" })
                    },
                )
                .expect_err("operation limit")
                .code(),
            Code::LimitExceeded
        );
        assert_eq!(source.to_bytes().expect("unchanged source"), before);
    });
}

#[test]
fn released_and_signed_sources_refuse_changed_writes_with_typed_errors() {
    let bytes = fixture();
    let released =
        litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().retain_source(false))
            .expect("released PPT");
    assert_eq!(
        released
            .set(FIRST, props! { litchi_ops::Key::wire("text") => "refused" })
            .expect_err("released source")
            .code(),
        Code::UnsupportedCapability
    );

    let signed = litchi_ops::open_bytes(signed_fixture()).expect("signed PPT");
    assert!(matches!(signed, File::Signed(_)));
    assert_eq!(
        signed
            .set(FIRST, props! { litchi_ops::Key::wire("text") => "refused" })
            .expect_err("signed source")
            .code(),
        Code::DocumentProtected
    );
}

#[cfg(any(unix, windows))]
#[test]
fn positional_source_freshness_is_checked_before_a_write() {
    use std::io::Write as _;

    let directory = tempfile::tempdir().expect("PPT source directory");
    let path = directory.path().join("stale.ppt");
    std::fs::write(&path, fixture()).expect("write source");
    let source = litchi_ops::open_with(&path, &OpenOptions::new()).expect("open source");
    let mut changed = std::fs::OpenOptions::new()
        .append(true)
        .open(&path)
        .expect("reopen source");
    changed.write_all(b"changed").expect("change source");
    changed.flush().expect("flush source");

    assert_eq!(
        source
            .set(FIRST, props! { litchi_ops::Key::wire("text") => "stale" })
            .expect_err("stale source")
            .code(),
        Code::IoError
    );
    assert_eq!(
        source.to_bytes().expect_err("stale publication").code(),
        Code::IoError
    );
}

#[test]
fn positional_save_reopens_the_native_revision_and_preserves_the_old_handle() {
    let directory = tempfile::tempdir().expect("PPT source directory");
    let path = directory.path().join("saved.ppt");
    let bytes = fixture();
    std::fs::write(&path, &bytes).expect("write source");
    let source = litchi_ops::open_with(&path, &OpenOptions::new()).expect("open source");
    let updated = source
        .set(
            FIRST,
            props! { litchi_ops::Key::wire("text") => "saved revision" },
        )
        .expect("set source");
    updated.save().expect("save source revision");

    let reopened = litchi_ops::open(&path).expect("reopen saved PPT");
    assert_eq!(text(&reopened, FIRST), "saved revision");
    assert_eq!(text(&source, FIRST), "first");
    assert_eq!(source.to_bytes().expect("old source bytes"), bytes);
}

#[test]
fn physical_shape_ordinal_maps_to_native_source_order_after_a_picture() {
    let mut builder = Builder::new();
    let slide = builder.add_slide().expect("slide");
    let image = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/images/png/lena.png"),
    )
    .expect("PNG fixture");
    builder
        .add_picture(slide, 1, 1, 20, 20, image)
        .expect("picture");
    builder
        .add_textbox(slide, 10, 10, 100, 40, "selected")
        .expect("text");
    let bytes = builder.build().expect("package").to_bytes().expect("bytes");
    each_owner(&bytes, |source| {
        assert!(source.get("/slide[1]/picture[1]").is_ok());
        assert_eq!(text(&source, FIRST), "selected");
        let edited = source
            .set(
                FIRST,
                props! { litchi_ops::Key::wire("text") => "correct target" },
            )
            .expect("set text after picture");
        assert_eq!(text(&edited, FIRST), "correct target");
        assert!(edited.get("/slide[1]/picture[1]").is_ok());
        assert_eq!(text(&source, FIRST), "selected");
    });
}

/// A slide without slide-show information gains the atom
/// when it is hidden; showing it is an exact no-op.
#[test]
fn absent_visibility_record_is_inserted_when_hidden() {
    let mut builder = Builder::new();
    builder.add_slide().expect("slide without timing");
    let bytes = builder.build().expect("package").to_bytes().expect("bytes");
    each_owner(&bytes, |file| {
        assert!(property(&file, "/slide[1]", "hidden").is_none());
        let shown = file
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("hidden") => false },
            )
            .expect("showing a shown slide");
        assert_eq!(shown.to_bytes().expect("unchanged"), bytes);
        let hidden = file
            .set(
                "/slide[1]",
                props! { litchi_ops::Key::wire("hidden") => true },
            )
            .expect("native timing insertion");
        assert_eq!(
            property(&hidden, "/slide[1]", "hidden").as_deref(),
            Some("true")
        );
        assert_eq!(file.to_bytes().expect("unchanged"), bytes);
    });
}

#[test]
fn binary_ppt_soft_line_breaks_are_not_subject_to_xml_character_rules() {
    let bytes = fixture();
    let file = eager(&bytes);
    let value = "first\u{b}second";
    let edited = file
        .set(FIRST, props! { litchi_ops::Key::wire("text") => value })
        .expect("native soft break");
    let package = litchi_ppt::Package::from_bytes(&bytes).expect("native");
    let mut native = package.edit().expect("edit");
    native
        .set_shape_text(
            litchi_ppt::text_edit::Target::new(
                litchi_core::Position::new(0),
                litchi_core::Position::new(0),
            ),
            value,
        )
        .expect("native set");
    assert_eq!(
        edited.to_bytes().expect("facade bytes"),
        native
            .commit()
            .expect("commit")
            .into_package()
            .to_bytes()
            .expect("native bytes")
    );
    assert_eq!(text(&edited, FIRST), value);
}

#[test]
fn expansion_staging_and_snapshot_limits_refuse_without_publication() {
    let source = eager(&fixture());
    let before = source.to_bytes().expect("source");
    for limits in [
        SemanticLimits::builder()
            .max_expanded_targets(1)
            .expect("target limit")
            .build()
            .expect("limits"),
        SemanticLimits::builder()
            .max_staged_bytes(1)
            .expect("staging limit")
            .build()
            .expect("limits"),
        SemanticLimits::builder()
            .max_snapshot_bytes(1)
            .expect("snapshot limit")
            .build()
            .expect("limits"),
    ] {
        let error = source
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |edit| {
                    edit.set(
                        scoped_shapes(),
                        props! { litchi_ops::Key::wire("text") => "bounded" },
                    )
                },
            )
            .expect_err("bounded fanout");
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(source.to_bytes().expect("unchanged"), before);
    }
}

#[test]
fn geometry_quantization_and_full_anchor_noops_preserve_native_contract() {
    let bytes = fixture();
    let native = litchi_ppt::Package::from_bytes(&bytes).expect("native");
    let mut edit = native.edit().expect("edit");
    edit.set_shape_anchor(
        litchi_ppt::text_edit::Target::new(
            litchi_core::Position::new(0),
            litchi_core::Position::new(0),
        ),
        litchi_ppt::Anchor::full(80, 80, 2000, 400).expect("full anchor"),
    )
    .expect("native full encoding");
    let full = edit
        .commit()
        .expect("native commit")
        .into_package()
        .to_bytes()
        .expect("bytes");
    let file = eager(&full);
    let noop = file
        .set(FIRST, props! { litchi_ops::Key::wire("x") => "10pt", litchi_ops::Key::wire("width") => "240pt" })
        .expect("same bounds");
    assert_eq!(noop.to_bytes().expect("no-op bytes"), full);
    let rounded = file
        .set(FIRST, props! { litchi_ops::Key::wire("x") => "1600emu", litchi_ops::Key::wire("width") => "0emu" })
        .expect("quantized geometry");
    assert_eq!(length(&rounded, FIRST, "x"), 1587);
    assert_eq!(length(&rounded, FIRST, "width"), 0);
}

#[test]
fn empty_properties_preserve_bytes_and_history() {
    each_owner(&fixture(), |source| {
        let before = source.to_bytes().unwrap();
        for path in [FIRST, "/slide[1]"] {
            let commit = source.edit(|edit| edit.set(path, Props::new())).unwrap();
            assert!(commit.patch().is_noop());
            assert!(!commit.diagnostics().changed());
            assert_eq!(commit.file().to_bytes().unwrap(), before);
            assert_eq!(
                commit.patch().apply(&source).unwrap().to_bytes().unwrap(),
                before
            );
        }
        assert_eq!(
            source
                .set(scoped_shapes(), Props::new())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        assert!(source.set("/slide[99]", Props::new()).is_err());
    });
}

#[test]
fn text_fanout_crosses_native_batch_boundary() {
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    let count = litchi_ppt::slide_order::MAX_SHAPE_TEXT_REPLACEMENTS + 1;
    for _ in 0..count {
        builder
            .add_textbox(slide, 10, 10, 240, 40, "before")
            .unwrap();
    }
    let bytes = builder.build().unwrap().to_bytes().unwrap();
    each_owner(&bytes, |source| {
        let before = source.to_bytes().unwrap();
        let changed = source
            .set(
                scoped_shapes(),
                props! { litchi_ops::Key::wire("text") => "after" },
            )
            .unwrap();
        for position in 1..=count {
            assert_eq!(
                text(&changed, &format!("/slide[1]/shape[{position}]")),
                "after"
            );
        }
        assert_eq!(source.to_bytes().unwrap(), before);
    });
}

/// A dual-format copy of a one-slide deck: its streams in
/// `PP97_DUALSTORAGE` beside a root copy standing in for the PowerPoint 95
/// presentation.
fn dual_format_deck() -> Vec<u8> {
    let mut builder = Builder::new();
    let slide = builder.add_slide().expect("slide");
    builder
        .add_textbox(slide, 10, 10, 200, 40, "Title")
        .expect("title");
    let single = builder.build().expect("deck").to_bytes().expect("bytes");
    let mut ole = litchi_cfb::OleFile::open(
        Cursor::new(single.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .expect("deck compound file");
    let mut dual = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let data = ole.open_stream(&names).expect("stream");
        let mut nested = vec!["PP97_DUALSTORAGE"];
        nested.extend_from_slice(&names);
        dual.create_stream(&nested, &data).expect("dual stream");
        dual.create_stream(&names, &data).expect("root stream");
    }
    dual.create_stream(&["Header"], &[0; 57]).expect("header");
    let mut output = Cursor::new(Vec::new());
    dual.write_to(&mut output).expect("dual compound file");
    output.into_inner()
}

#[test]
fn a_dual_format_presentation_promotes_shape_text_on_both_owners() {
    let source = dual_format_deck();
    each_owner(&source, |file| {
        assert_eq!(text(&file, FIRST), "Title");
        let error = file
            .set(
                "/metadata",
                props! { litchi_ops::Key::wire("title") => "LitchiMarker" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        let edited = file
            .set(
                FIRST,
                props! { litchi_ops::Key::wire("text") => "LitchiMarker" },
            )
            .unwrap();
        assert_eq!(text(&edited, FIRST), "LitchiMarker");
        assert!(
            edited
                .tolerance_report()
                .unwrap()
                .repairs()
                .contains(&litchi_ppt::leniency::Defect::RemovedPowerPoint95Copy.repair())
        );
        assert_eq!(file.to_bytes().unwrap(), source);
    });
}

#[test]
fn slide_dimensions_reopen_without_moving_shapes_or_changing_the_other_axis() {
    let bytes = fixture();
    each_owner(&bytes, |file| {
        let original_height = length(&file, "/", "slideHeight");
        let original_x = length(&file, FIRST, "x");
        let wider = file
            .set(
                "/",
                props! { litchi_ops::Key::wire("slideWidth") => "12in" },
            )
            .unwrap();
        let reopened = eager(&wider.to_bytes().unwrap());
        assert_eq!(length(&reopened, "/", "slideWidth"), 12 * 914_400);
        assert_eq!(length(&reopened, "/", "slideHeight"), original_height);
        assert_eq!(length(&reopened, FIRST, "x"), original_x);
        let resized = reopened
            .set(
                "/",
                props! {
                    litchi_ops::Key::wire("slideWidth") => "11in",
                    litchi_ops::Key::wire("slideHeight") => "8in",
                },
            )
            .unwrap();
        let resized_bytes = resized.to_bytes().unwrap();
        let package = litchi_ppt::Package::from_bytes(&resized_bytes).unwrap();
        let atom = package
            .presentation()
            .unwrap()
            .document_atom()
            .unwrap()
            .unwrap();
        assert_eq!(
            atom.slide_size,
            litchi_ppt::DocumentDimensions::new(11 * 576, 8 * 576).unwrap()
        );
        assert_eq!(atom.slide_size_type, litchi_ppt::SlideSizeType::Custom);
        let unchanged = resized
            .set(
                "/",
                props! { litchi_ops::Key::wire("slideHeight") => "8in" },
            )
            .unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), resized_bytes);
        let err = file
            .set(
                "/",
                props! {
                    litchi_ops::Key::wire("slideWidth") => "11in",
                    litchi_ops::Key::wire("slideHeight") => "57in",
                },
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(file.to_bytes().unwrap(), bytes);
    });
}

#[test]
fn mirror_flags_compose_with_text_and_preserve_the_unassigned_axis() {
    let source = eager(&fixture());
    let commit = source.edit(|edit| {
        edit.set(FIRST, props! { litchi_ops::Key::wire("flipH") => true, litchi_ops::Key::wire("text") => "mirrored" })?;
        edit.set(FIRST, props! { litchi_ops::Key::wire("flipV") => true })?;
        edit.set(FIRST, props! { litchi_ops::Key::wire("flipH") => false })
    }).unwrap();
    let reopened = eager(&commit.file().to_bytes().unwrap());
    assert_eq!(property(&reopened, FIRST, "flipV").as_deref(), Some("true"));
    assert_eq!(property(&reopened, FIRST, "flipH"), None);
    assert_eq!(property(&source, FIRST, "flipV"), None);
    assert_eq!(text(&reopened, FIRST), "mirrored");
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&reopened)
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    let result = source.set(
        FIRST,
        props! {
            litchi_ops::Key::wire("flipV") => true,
            litchi_ops::Key::wire("flipH") => "sideways",
        },
    );
    assert_eq!(result.unwrap_err().code(), Code::InvalidValue);
    assert_eq!(property(&source, FIRST, "flipV"), None);
}

#[test]
fn a_mirrored_picture_keeps_its_frame_and_ignores_repeated_assignments() {
    let input = include_bytes!("../../../test-data/ole/ppt/ppt_with_png.ppt");
    let picture = "/slide[1]/picture[1]";
    each_owner(input, |source| {
        let x = length(&source, picture, "x");
        let value = property(&source, picture, "flipH").is_none();
        let set = source
            .set(picture, props! { litchi_ops::Key::wire("flipH") => value })
            .unwrap();
        let bytes = set.to_bytes().unwrap();
        let reopened = eager(&bytes);
        assert_eq!(property(&reopened, picture, "flipH").is_some(), value);
        assert_eq!(length(&reopened, picture, "x"), x);
        assert_eq!(
            reopened
                .set(picture, props! { litchi_ops::Key::wire("flipH") => value })
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    });
}

#[test]
fn mirroring_an_embedded_object_frame_is_refused_before_publication() {
    let input = include_bytes!("../../../test-data/ole/ppt/graph-freeform.ppt");
    let file = eager(input);
    let picture = "/slide[1]/picture[1]";
    assert_eq!(
        property(&file, picture, "frameKind").as_deref(),
        Some("OleObject")
    );
    let new_value = property(&file, picture, "flipH").is_none();
    let error = file
        .set(
            picture,
            props! { litchi_ops::Key::wire("flipH") => new_value },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(file.to_bytes().unwrap(), input);
}

#[test]
fn horizontal_title_placeholder_mirrors_are_refused_and_vertical_mirrors_reopen() {
    let bytes = include_bytes!("../../../test-data/ole/ppt/SampleShow.ppt");
    let native = litchi_ppt::Package::from_bytes(bytes).unwrap();
    let mut edit = native.edit().unwrap();
    let target = litchi_ppt::text_edit::Target::new(
        litchi_core::Position::new(0),
        litchi_core::Position::new(0),
    );
    edit.set_shape_flip(target, Some(false), None).unwrap();
    assert!(edit.set_shape_flip(target, Some(true), Some(true)).is_err());
    assert_eq!(
        edit.commit().unwrap().into_package().to_bytes().unwrap(),
        bytes
    );
    let title = "/slide[1]/placeholder[1]";
    each_owner(bytes, |file| {
        for path in [title, "/slide[1]/shape[1]", "/slide[1]/placeholder[2]"] {
            assert_eq!(
                file.set(path, props! { litchi_ops::Key::wire("flipH") => true })
                    .unwrap_err()
                    .code(),
                Code::UnsupportedProperty
            );
        }
        let rotated = file
            .set(title, props! { litchi_ops::Key::wire("flipV") => true })
            .unwrap();
        assert_eq!(
            property(&eager(&rotated.to_bytes().unwrap()), title, "flipV").as_deref(),
            Some("true")
        );
    });
}

#[cfg(all(feature = "conversion", feature = "pptx"))]
#[test]
fn a_converted_graph_frame_keeps_its_sibling_textbox_editable() {
    use litchi_ppt::embedded::object::{ExternalObject, ObjectSubtype};

    // Place the real Graph storage and its embedded preview beside a single textbox.
    let source = litchi_ppt::Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/42520.ppt"
    ))
    .unwrap();
    let presentation = source.presentation().unwrap();
    let objects = presentation.ole_objects().unwrap().unwrap();
    let graph = objects
        .objects
        .iter()
        .find(|obj| matches!(obj, ExternalObject::Object(d) if d.object.subtype == ObjectSubtype::Graph))
        .unwrap();
    let payload = presentation
        .ole_storage(graph.persist_id())
        .unwrap()
        .unwrap()
        .decompressed_bytes(presentation.source_limits().max_entry_bytes())
        .unwrap();
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 10, 10, 100, 20, "Sibling")
        .unwrap();
    builder
        .add_ole_object(
            slide,
            10,
            40,
            100,
            80,
            payload,
            ObjectSubtype::Graph,
            "MSGraph.Chart.8",
            "Microsoft Graph Chart",
        )
        .unwrap();

    let input = builder.build().unwrap().to_bytes().unwrap();
    let converted = eager(&input)
        .convert_to(litchi_core::FileFormat::Pptx)
        .unwrap();
    let file = litchi_ops::open_bytes(converted.output).unwrap();
    assert_eq!(text(&file, FIRST), "Sibling");
    let moved = file
        .set(FIRST, props! { litchi_ops::Key::wire("x") => "70pt" })
        .unwrap();
    let filled = moved
        .set(FIRST, props! { litchi_ops::Key::wire("fill") => "#804040" })
        .unwrap();
    let bytes = filled.to_bytes().unwrap();
    let reread = eager(&bytes);
    assert_eq!(length(&reread, FIRST, "x"), 70 * 12_700);
    assert_eq!(property(&reread, FIRST, "fill").as_deref(), Some("#804040"));
    let pkg = litchi_pptx::Package::from_bytes(&bytes).unwrap();
    let deck = pkg.presentation().unwrap();
    let slides = deck.slides().unwrap();
    let xml = std::str::from_utf8(slides[0].part().part().blob()).unwrap();
    assert!(xml.contains("MSGraph.Chart.8") && xml.contains("<a:blip r:embed="));
}

#[test]
fn drawing_and_text_format_batches_keep_atomic_rollback_and_replay() {
    use litchi_ops::Key;
    each_owner(&fixture(), |source| {
        let before = source.to_bytes().unwrap();
        let commands = || {
            [
                batch_set(
                    FIRST,
                    Props::new()
                        .with(Key::wire("name"), "New title")
                        .with(Key::wire("fill"), "AABBCC"),
                ),
                batch_set(
                    SECOND,
                    Props::new()
                        .with(Key::wire("align"), "center")
                        .with(Key::wire("spaceAfter"), "6pt"),
                ),
            ]
        };
        let commit = source.batch(commands(), BatchMode::Atomic).unwrap();
        assert_eq!(
            property(commit.file(), FIRST, "name").as_deref(),
            Some("New title")
        );
        assert_eq!(
            property(commit.file(), FIRST, "fill").as_deref(),
            Some("#AABBCC")
        );
        assert_eq!(
            property(commit.file(), SECOND, "align").as_deref(),
            Some("center")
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
        let mut invalid = commands();
        invalid[1].props = Some(
            Props::new()
                .with(Key::wire("align"), "center")
                .with(Key::wire("lineSpacing"), "bad"),
        );
        assert_eq!(
            source.batch(invalid, BatchMode::Atomic).unwrap_err().item(),
            Some(1)
        );
        assert_eq!(source.to_bytes().unwrap(), before);
    });
}

#[test]
fn direct_style_edits_refuse_dual_storage() {
    use litchi_ops::Key;
    let original = dual_format_deck();
    each_owner(&original, |source| {
        for (key, value) in [("fill", "FF00AA"), ("align", "right"), ("name", "New name")] {
            assert_eq!(
                source
                    .set(FIRST, props! {Key::wire(key)=>value})
                    .unwrap_err()
                    .code(),
                Code::UnsupportedCapability
            );
        }
        assert_eq!(source.to_bytes().unwrap(), original);
    });
}

#[test]
fn placeholder_names_round_trip_through_both_paths_and_owners() {
    use litchi_ops::Key;
    let bytes = include_bytes!("../../../test-data/ole/ppt/SampleShow.ppt");
    each_owner(bytes, |file| {
        for (path, alias, original) in [
            ("/slide[1]/placeholder[1]", FIRST, "The Title"),
            (
                "/slide[1]/shape[2]",
                "/slide[1]/placeholder[2]",
                "Another Subtitle",
            ),
        ] {
            let name = "Résumé 東京 📊";
            let same = file
                .set(path, props! {Key::wire("name")=>original})
                .unwrap();
            assert!(same.to_bytes().unwrap() == bytes);
            let edited = file
                .set(
                    path,
                    props! {Key::wire("alt")=>"Description", Key::wire("name")=>name},
                )
                .unwrap();
            let updated = edited.to_bytes().unwrap();
            let reopened = eager(&updated);
            for selected in [path, alias] {
                assert_eq!(property(&reopened, selected, "name").as_deref(), Some(name));
                assert_eq!(
                    property(&reopened, selected, "alt").as_deref(),
                    Some("Description")
                );
                assert_eq!(
                    property(&reopened, selected, "placeholderType"),
                    property(&file, selected, "placeholderType")
                );
            }
            let repeated = reopened
                .set(alias, props! {Key::wire("name")=>name})
                .unwrap();
            assert!(repeated.to_bytes().unwrap() == updated);
            assert_eq!(property(&file, alias, "name").as_deref(), Some(original));
        }
    });
}

#[test]
fn existing_placeholder_names_and_bytes_after_the_terminator_survive() {
    use litchi_ops::Key;
    use litchi_ppt::package::edit::{Position, Target};
    use litchi_ppt::slide_order::DrawingChange;

    let mut bytes = include_bytes!("../../../test-data/ole/ppt/SampleShow.ppt").to_vec();
    let mut raw: Vec<_> = "The Title\0"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let start = bytes.windows(raw.len()).position(|w| w == raw).unwrap();
    for (separator, name) in [(0, "The"), (b'\t', "The\tTitle")] {
        // The reader stops at NUL but retains a tab in an existing name.
        raw[6] = separator;
        bytes[start..start + raw.len()].copy_from_slice(&raw);
        let file = eager(&bytes);
        assert_eq!(property(&file, FIRST, "name").as_deref(), Some(name));
        let same = file
            .set("/slide[1]/placeholder[1]", props! {Key::wire("name")=>name})
            .unwrap();
        assert!(same.to_bytes().unwrap() == bytes);

        let source = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        let mut edit = source.edit().unwrap();
        let target = Target::new(Position::new(0), Position::new(0));
        edit.set_drawing(target, None, &[DrawingChange::Name(name.into())])
            .unwrap();
        let committed = edit.commit().unwrap();
        assert!(committed.patch().is_noop());
        assert!(committed.package().to_bytes().unwrap() == bytes);

        let edited = file
            .set(FIRST, props! {Key::wire("alt")=>"Description"})
            .unwrap();
        let updated = edited.to_bytes().unwrap();
        let package = litchi_ppt::Package::from_bytes(&updated).unwrap();
        let reader = package.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let drawing = slide.officeart_drawing().unwrap().unwrap();
        let stored = drawing.shapes()[0]
            .props()
            .get_binary(litchi_ppt::odraw::prop::Id::GroupName);
        assert_eq!(stored, Some(raw.as_slice()));
    }
}

#[test]
fn invalid_placeholder_names_discard_the_entire_assignment() {
    use litchi_ops::Key;
    let bytes = include_bytes!("../../../test-data/ole/ppt/SampleShow.ppt");
    let file = eager(bytes);
    let long = "📊".repeat(16384);
    for name in ["", "A\0B", "A\nB", "A\u{85}B", &long] {
        let err = file
            .set(
                "/slide[1]/placeholder[1]",
                props! {
                    Key::wire("alt")=>"Discard", Key::wire("name")=>name
                },
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn plain_save_keeps_the_entire_compound_file_before_and_after_property_reads() {
    let input = include_bytes!("../../../test-data/poi/test-data/slideshow/41246-1.ppt");
    each_owner(input, |file| {
        assert_eq!(file.to_bytes().unwrap(), input);
        let metadata = file.metadata().unwrap();
        let title = property(&file, "/", "title");
        assert_eq!(title, metadata.and_then(|m| m.title));
        let mut out = Vec::new();
        assert_eq!(file.write_to(&mut out).unwrap(), input.len() as u64);
        assert_eq!(out, input);
        assert_eq!(file.clone().to_bytes().unwrap(), input);
    });
}
