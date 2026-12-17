//! PPTX direct shape-set coalescing and transaction barriers.
#![cfg(feature = "pptx")]

use std::io::{Cursor, Read as _, Write as _};

use litchi_ops::node::Value;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, NewNode, OpenOptions, Props, SourceMode, props,
};

const LARGE_SHAPE_COUNT: usize = 1_000;

fn fixture(shape_count: usize) -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().expect("create presentation builder");
    let slide = builder
        .presentation()
        .expect("create presentation")
        .add_slide()
        .expect("create slide");
    for index in 0..shape_count {
        slide.add_text_box(
            &format!("original-{index}"),
            i64::try_from(index).expect("shape index") * 100,
            0,
            914_400,
            914_400,
        );
    }
    builder
        .build()
        .expect("build presentation")
        .to_bytes()
        .expect("serialize presentation")
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .expect("open presentation")
}

fn shape_path(index: usize) -> String {
    format!("/slide[1]/shape[{index}]")
}

fn shape_item(index: usize, properties: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(shape_path(index).into());
    item.props = Some(properties);
    item
}

fn full_bounds(x: &'static str) -> Props<'static> {
    Props::new()
        .with(litchi_ops::Key::wire("x"), x)
        .with(litchi_ops::Key::wire("y"), "1in")
        .with(litchi_ops::Key::wire("width"), "1in")
        .with(litchi_ops::Key::wire("height"), "1in")
}

fn meta_item() -> BatchItem<'static> {
    let mut item = BatchItem::new("meta");
    item.dump_version = Some(2);
    item
}

fn text(file: &File, index: usize) -> String {
    let path = shape_path(index);
    file.get(&path)
        .expect("resolve shape")
        .view()
        .text()
        .expect("read shape text")
        .expect("shape has a text body")
        .into_owned()
}

fn length(file: &File, index: usize, key: &str) -> i64 {
    let path = shape_path(index);
    let node = file.get(&path).expect("resolve shape");
    let property = node
        .view()
        .format()
        .expect("read shape properties")
        .find(|property| property.key() == key)
        .expect("shape property");
    let Value::Length(value) = property.value() else {
        panic!("expected a length property");
    };
    value.emu()
}

fn rewrite_final_transform(bytes: &[u8]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("open presentation zip");
    let mut members = Vec::with_capacity(archive.len());
    for index in 0..archive.len() {
        let mut member = archive.by_index(index).expect("read zip member");
        let name = member.name().expect("valid ZIP member name").into_owned();
        let mut payload = Vec::new();
        member.read_to_end(&mut payload).expect("read zip payload");
        if name == "ppt/slides/slide1.xml" {
            let mut xml = String::from_utf8(payload).expect("slide XML");
            let start = xml
                .rfind("<a:xfrm>")
                .expect("last shape has a local transform");
            xml.replace_range(
                start..start + "<a:xfrm>".len(),
                "<a:xfrm rot=\"private-invalid\">",
            );
            payload = xml.into_bytes();
        }
        members.push((name, payload));
    }
    drop(archive);

    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, payload) in members {
        writer.start_file(name, options).expect("write zip member");
        writer.write_all(&payload).expect("write zip payload");
    }
    writer
        .finish()
        .expect("finish presentation zip")
        .into_inner()
}

#[test]
fn shape_commands_defer_rewritten_scenes_and_roll_back_a_late_refusal() {
    let mut package = litchi_opc::OpcPackage::from_bytes(&fixture(3), Default::default()).unwrap();
    let slide = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let mut xml = String::from_utf8(slide.blob().to_vec()).unwrap();
    let last = xml.rfind("<p:sp>").unwrap();
    let end = last + xml[last..].find("</p:sp>").unwrap() + "</p:sp>".len();
    let shape = &xml[last..end];
    let alternate = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14">{shape}</mc:Choice><mc:Fallback>{shape}</mc:Fallback></mc:AlternateContent>"#
    );
    xml.replace_range(last..end, &alternate);
    slide.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(Cursor::new(&mut bytes)).unwrap();
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().unwrap();
        let props = Props::from_wire([("text", "new text")]);
        let expected = source.set("/slide[1]/shape[1]", props.clone()).unwrap();
        let item = shape_item(1, props.clone());
        let applied = source.apply(&item).unwrap();
        let batch = source.batch([&item], BatchMode::Atomic).unwrap();
        for edited in [applied.file(), batch.file()] {
            assert_eq!(edited.to_bytes().unwrap(), expected.to_bytes().unwrap());
            assert_eq!(text(edited, 1), "new text");
            assert_eq!(text(edited, 3), text(&source, 3));
        }
        let refused = shape_item(3, props);
        let failure = source
            .batch([&item, &refused], BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(failure.item(), Some(1));
        assert_eq!(failure.code(), Code::UnsupportedCapability);
        assert_eq!(source.to_bytes().unwrap(), before);
    }
}

#[test]
fn structured_text_commands_use_the_same_edit_as_direct_set() {
    let mut package = litchi_opc::OpcPackage::from_bytes(&fixture(2), Default::default()).unwrap();
    let slide = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = String::from_utf8(slide.blob().to_vec()).unwrap();
    let split = "first</a:t></a:r><a:br/><a:r><a:t>second";
    slide.set_blob(xml.replace("original-0", split).into_bytes());
    let mut bytes = Vec::new();
    package.write_to(Cursor::new(&mut bytes)).unwrap();
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let original = source.to_bytes().unwrap();
        for (index, new) in [(1, "single line"), (2, "first\nsecond")] {
            let props = Props::from_wire([("text", new)]);
            let direct = source.set(&shape_path(index), props.clone()).unwrap();
            let item = shape_item(index, props);
            let applied = source.apply(&item).unwrap();
            let batch = source.batch([&item], BatchMode::Atomic).unwrap();
            for edited in [applied.file(), batch.file()] {
                assert_eq!(edited.to_bytes().unwrap(), direct.to_bytes().unwrap());
                assert_eq!(text(edited, index), text(&direct, index));
            }
            let missing = shape_item(3, Props::from_wire([("text", "unreachable")]));
            let err = source
                .batch([&item, &missing], BatchMode::Atomic)
                .unwrap_err();
            assert_eq!(err.item(), Some(1));
            assert_eq!(source.to_bytes().unwrap(), original);
        }
    }
}

#[test]
fn atomic_batch_coalesces_one_thousand_distinct_shapes_with_per_item_changes() {
    let bytes = fixture(LARGE_SHAPE_COUNT);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize source");
        let items = (1..=LARGE_SHAPE_COUNT)
            .map(|index| {
                let value = if index == 1 {
                    "original-0".to_owned()
                } else {
                    format!("batch-{index}")
                };
                shape_item(
                    index,
                    Props::new().with(litchi_ops::Key::wire("text"), value),
                )
            })
            .collect::<Vec<_>>();

        let commit = source
            .batch(items, BatchMode::Atomic)
            .expect("coalesced thousand-item batch");
        assert_eq!(commit.value().len(), LARGE_SHAPE_COUNT);
        assert_eq!(commit.diagnostics().operations(), LARGE_SHAPE_COUNT);
        assert_eq!(commit.diagnostics().commits(), 1);
        assert!(commit.diagnostics().changed());
        assert!(matches!(
            &commit.value()[0],
            ItemResult::Applied(applied) if !applied.changed
        ));
        assert!(commit.value()[1..].iter().all(|result| matches!(
            result,
            ItemResult::Applied(applied) if applied.changed
        )));
        assert_eq!(text(commit.file(), 1), "original-0");
        assert_eq!(text(commit.file(), 256), "batch-256");
        assert_eq!(text(commit.file(), LARGE_SHAPE_COUNT), "batch-1000");
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
        assert_eq!(
            commit
                .patch()
                .apply(&source)
                .expect("replay batch")
                .to_bytes()
                .expect("serialize replay"),
            commit.file().to_bytes().expect("serialize target")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .expect("inverse batch")
                .to_bytes()
                .expect("serialize inverse"),
            before
        );
    }
}

#[test]
fn reported_values_share_a_batch_and_recheck_after_an_overlapping_change() {
    let bytes = fixture(2);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let original = source
            .get("/slide[1]/shape[1]")
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|prop| prop.key() == "x")
            .unwrap()
            .to_string();
        let restore = || {
            shape_item(
                1,
                Props::new().with(litchi_ops::Key::wire("x"), original.clone()),
            )
        };
        let commit = source
            .batch(
                [
                    restore(),
                    shape_item(
                        2,
                        Props::new().with(litchi_ops::Key::wire("text"), "updated"),
                    ),
                    shape_item(1, Props::new().with(litchi_ops::Key::wire("x"), "1in")),
                    restore(),
                ],
                BatchMode::Atomic,
            )
            .unwrap();
        assert_eq!(commit.diagnostics().operations(), 4);
        assert_eq!(commit.diagnostics().commits(), 2);
        let changed: Vec<_> = commit
            .value()
            .iter()
            .map(|item| match item {
                ItemResult::Applied(applied) => applied.changed,
                other => panic!("unexpected batch result: {other:?}"),
            })
            .collect();
        assert_eq!(changed, [false, true, true, true]);
        assert_eq!(length(commit.file(), 1, "x"), 0);
        assert_eq!(text(commit.file(), 2), "updated");
    }
}

#[test]
fn mixed_shape_batch_coalesces_geometry_and_text_and_reports_noops() {
    let bytes = fixture(4);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize source");
        let commit = source
            .batch(
                [
                    shape_item(
                        1,
                        Props::new()
                            .with(litchi_ops::Key::wire("text"), "original-0")
                            .with(litchi_ops::Key::wire("x"), "0in"),
                    ),
                    shape_item(
                        2,
                        Props::new()
                            .with(litchi_ops::Key::wire("text"), "changed")
                            .with(litchi_ops::Key::wire("x"), "1in")
                            .with(litchi_ops::Key::wire("width"), "2in"),
                    ),
                    shape_item(3, Props::new().with(litchi_ops::Key::wire("height"), "1in")),
                    shape_item(
                        4,
                        Props::new()
                            .with(litchi_ops::Key::wire("text"), "last")
                            .with(litchi_ops::Key::wire("y"), "2in")
                            .with(litchi_ops::Key::wire("height"), "3in"),
                    ),
                ],
                BatchMode::Atomic,
            )
            .expect("mixed coalesced batch");
        assert_eq!(commit.diagnostics().operations(), 4);
        assert_eq!(commit.diagnostics().commits(), 1);
        let changed = commit
            .value()
            .iter()
            .map(|result| match result {
                ItemResult::Applied(applied) => applied.changed,
                other => panic!("unexpected batch result: {other:?}"),
            })
            .collect::<Vec<_>>();
        assert_eq!(changed, [false, true, false, true]);
        assert_eq!(text(commit.file(), 2), "changed");
        assert_eq!(length(commit.file(), 2, "x"), 914_400);
        assert_eq!(length(commit.file(), 2, "width"), 1_828_800);
        assert_eq!(length(commit.file(), 4, "y"), 1_828_800);
        assert_eq!(length(commit.file(), 4, "height"), 2_743_200);
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
    }
}

#[test]
fn edit_coalesces_mixed_shape_sets_and_replays_one_native_step() {
    let bytes = fixture(3);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize source");
        let commit = source
            .edit(|edit| {
                edit.set(
                    &shape_path(1),
                    props! { litchi_ops::Key::wire("text") => "edited", litchi_ops::Key::wire("x") => "1in", litchi_ops::Key::wire("width") => "2in" },
                )?;
                edit.set(
                    &shape_path(2),
                    props! { litchi_ops::Key::wire("text") => "second", litchi_ops::Key::wire("y") => "2in", litchi_ops::Key::wire("height") => "3in" },
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("coalesced closure edit");
        assert_eq!(commit.diagnostics().operations(), 2);
        assert_eq!(commit.diagnostics().commits(), 1);
        assert!(commit.diagnostics().changed());
        assert_eq!(text(commit.file(), 1), "edited");
        assert_eq!(length(commit.file(), 1, "x"), 914_400);
        assert_eq!(length(commit.file(), 2, "height"), 2_743_200);
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
        assert_eq!(
            commit
                .patch()
                .apply(&source)
                .expect("replay closure edit")
                .to_bytes()
                .expect("serialize replay"),
            commit.file().to_bytes().expect("serialize target")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .expect("inverse closure edit")
                .to_bytes()
                .expect("serialize inverse"),
            before
        );
    }
}

#[test]
fn repeated_targets_reads_metadata_and_structure_close_direct_runs() {
    let bytes = fixture(3);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let repeated = source
            .edit(|edit| {
                edit.set(
                    &shape_path(1),
                    props! { litchi_ops::Key::wire("text") => "first" },
                )?;
                edit.set(
                    &shape_path(1),
                    props! { litchi_ops::Key::wire("text") => "second" },
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("repeated target edit");
        assert_eq!(repeated.diagnostics().commits(), 2);
        assert_eq!(text(repeated.file(), 1), "second");

        let read_barrier = source
            .edit(|edit| {
                edit.set(
                    &shape_path(1),
                    props! { litchi_ops::Key::wire("text") => "before read" },
                )?;
                let _ = edit.get(&shape_path(2))?.view().text()?;
                edit.set(
                    &shape_path(3),
                    props! { litchi_ops::Key::wire("text") => "after read" },
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("read barrier edit");
        assert_eq!(read_barrier.diagnostics().commits(), 2);
        assert_eq!(text(read_barrier.file(), 3), "after read");

        let structural_barrier = source
            .edit(|edit| {
                edit.set(
                    &shape_path(1),
                    props! { litchi_ops::Key::wire("text") => "before add" },
                )?;
                let added = edit.add(
                    "/",
                    NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "Blank"),
                )?;
                assert_eq!(added.to_string(), "/slide[2]");
                edit.set(
                    &shape_path(2),
                    props! { litchi_ops::Key::wire("text") => "after add" },
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("structural barrier edit");
        assert_eq!(structural_barrier.diagnostics().commits(), 3);
        assert_eq!(text(structural_barrier.file(), 1), "before add");
        assert_eq!(text(structural_barrier.file(), 2), "after add");

        let metadata = source
            .batch(
                [
                    shape_item(
                        1,
                        Props::new().with(litchi_ops::Key::wire("text"), "before metadata"),
                    ),
                    meta_item(),
                    shape_item(
                        2,
                        Props::new().with(litchi_ops::Key::wire("text"), "after metadata"),
                    ),
                ],
                BatchMode::Atomic,
            )
            .expect("metadata barrier batch");
        assert_eq!(metadata.diagnostics().operations(), 2);
        assert_eq!(metadata.diagnostics().commits(), 2);
        assert!(matches!(
            &metadata.value()[1],
            ItemResult::Applied(applied) if !applied.changed
        ));

        let query = source
            .batch(
                [
                    shape_item(
                        1,
                        Props::new().with(litchi_ops::Key::wire("text"), "before query"),
                    ),
                    shape_item(2, Props::new().with(litchi_ops::Key::wire("text"), "query")),
                    shape_item(
                        3,
                        Props::new().with(litchi_ops::Key::wire("text"), "after query"),
                    ),
                ],
                BatchMode::Atomic,
            )
            .expect("direct path batch");
        assert_eq!(query.diagnostics().commits(), 1);
        assert_eq!(text(query.file(), 3), "after query");
    }
}

#[test]
fn selector_and_metadata_are_explicit_batch_barriers() {
    let bytes = fixture(3);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let mut selector = BatchItem::new("set");
        selector.path = Some("/slide[1]/*".into());
        selector.props = Some(Props::new().with(litchi_ops::Key::wire("text"), "selected"));
        let commit = source
            .batch(
                [
                    shape_item(
                        1,
                        Props::new().with(litchi_ops::Key::wire("text"), "before selector"),
                    ),
                    selector,
                    shape_item(
                        3,
                        Props::new().with(litchi_ops::Key::wire("text"), "after selector"),
                    ),
                ],
                BatchMode::Atomic,
            )
            .expect("selector barrier batch");
        assert_eq!(commit.diagnostics().operations(), 3);
        assert_eq!(commit.diagnostics().commits(), 3);
        assert_eq!(text(commit.file(), 1), "selected");
        assert_eq!(text(commit.file(), 2), "selected");
        assert_eq!(text(commit.file(), 3), "after selector");
    }
}

#[test]
fn malformed_transform_failure_keeps_the_late_wire_index_and_rolls_back() {
    let bytes = rewrite_final_transform(&fixture(3));
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize malformed source");
        let error = source
            .batch(
                [
                    shape_item(1, Props::new().with(litchi_ops::Key::wire("x"), "1in")),
                    shape_item(3, Props::new().with(litchi_ops::Key::wire("x"), "2in")),
                    shape_item(2, Props::new().with(litchi_ops::Key::wire("x"), "3in")),
                ],
                BatchMode::Atomic,
            )
            .expect_err("malformed native transform must fail atomically");
        assert_eq!(error.item(), Some(1));
        assert!(matches!(
            error.code(),
            Code::CorruptFile | Code::MissingProperty | Code::InvalidValue
        ));
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
    }
}

#[test]
fn an_earlier_deferred_native_failure_precedes_later_set_admission_errors() {
    let bytes = rewrite_final_transform(&fixture(3));
    for eager in [false, true] {
        for later in [
            shape_item(
                1,
                Props::new().with(litchi_ops::Key::wire("unknownPptxProperty"), true),
            ),
            {
                let mut item = BatchItem::new("set");
                item.path = Some("/slide[1]/shape[".into());
                item.props = Some(Props::new().with(litchi_ops::Key::wire("text"), "bad path"));
                item
            },
            shape_item(1, Props::new()),
        ] {
            let source = open(&bytes, eager);
            let before = source.to_bytes().expect("serialize malformed source");
            let error = source
                .batch(
                    [
                        shape_item(1, full_bounds("1in")),
                        shape_item(3, full_bounds("2in")),
                        later,
                    ],
                    BatchMode::Atomic,
                )
                .expect_err("the pending native failure must win");
            assert_eq!(error.item(), Some(1));
            assert!(matches!(
                error.code(),
                Code::CorruptFile | Code::MissingProperty | Code::InvalidValue
            ));
            assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
        }
    }
}

#[test]
fn an_earlier_deferred_native_failure_precedes_a_later_remove_operation_limit() {
    let bytes = rewrite_final_transform(&fixture(3));
    let limits = SemanticLimits::builder()
        .max_operations(2)
        .expect("valid operation limit")
        .build()
        .expect("build operation limit");
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize malformed source");
        let error = source
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |edit| {
                    edit.set(shape_path(1).as_str(), full_bounds("1in"))?;
                    edit.set(shape_path(3).as_str(), full_bounds("2in"))?;
                    edit.remove(shape_path(2).as_str())
                },
            )
            .expect_err("the pending native failure must win");
        assert_eq!(error.item(), Some(1));
        assert!(matches!(
            error.code(),
            Code::CorruptFile | Code::MissingProperty | Code::InvalidValue
        ));
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
    }
}

#[test]
fn best_effort_isolates_a_late_malformed_transform_from_valid_shape_sets() {
    let bytes = rewrite_final_transform(&fixture(3));
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize malformed source");
        let commit = source
            .batch(
                [
                    shape_item(1, full_bounds("1in")),
                    shape_item(3, full_bounds("2in")),
                    shape_item(2, full_bounds("3in")),
                ],
                BatchMode::BestEffort,
            )
            .expect("best-effort batch should isolate malformed item");
        assert!(matches!(
            &commit.value()[0],
            ItemResult::Applied(applied) if applied.changed
        ));
        assert!(matches!(
            &commit.value()[1],
            ItemResult::Failed(error)
                if error.item() == Some(1)
                    && matches!(
                        error.code(),
                        Code::CorruptFile | Code::MissingProperty | Code::InvalidValue
                    )
        ));
        assert!(matches!(
            &commit.value()[2],
            ItemResult::Applied(applied) if applied.changed
        ));
        assert_eq!(length(commit.file(), 1, "x"), 914_400);
        assert_eq!(length(commit.file(), 2, "x"), 2_743_200);
        assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
        assert_eq!(
            commit
                .patch()
                .apply(&source)
                .expect("replay best-effort result")
                .to_bytes()
                .expect("serialize replay"),
            commit.file().to_bytes().expect("serialize target")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .expect("inverse best-effort result")
                .to_bytes()
                .expect("serialize inverse"),
            before
        );
    }
}

#[test]
fn coalesced_text_batches_split_the_native_text_cap_but_keep_one_commit() {
    let bytes = fixture(2);
    let source = open(&bytes, false);
    let before = source.to_bytes().expect("serialize source");
    let text_bytes = litchi_pptx::opened::Limits::default()
        .max_text_bytes()
        .checked_div(2)
        .expect("nonzero native text limit")
        .saturating_add(1);
    let first = "a".repeat(text_bytes);
    let second = "b".repeat(text_bytes);

    let commit = source
        .batch(
            [
                shape_item(1, Props::new().with(litchi_ops::Key::wire("text"), first)),
                shape_item(2, Props::new().with(litchi_ops::Key::wire("text"), second)),
            ],
            BatchMode::Atomic,
        )
        .expect("coalesced text batches split at the native aggregate cap");
    assert_eq!(commit.diagnostics().operations(), 2);
    assert_eq!(commit.diagnostics().commits(), 1);
    assert!(commit.diagnostics().changed());
    assert_eq!(text(commit.file(), 1).len(), text_bytes);
    assert_eq!(text(commit.file(), 2).len(), text_bytes);
    assert_eq!(source.to_bytes().expect("source remains unchanged"), before);
}

#[test]
fn operation_and_staged_byte_limits_reject_before_publication() {
    let bytes = fixture(3);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let before = source.to_bytes().expect("serialize source");
        let operation_limit = SemanticLimits::builder()
            .max_operations(2)
            .expect("valid operation limit")
            .build()
            .expect("build operation limit");
        let operation_error = source
            .batch_with_options(
                [
                    shape_item(1, Props::new().with(litchi_ops::Key::wire("text"), "one")),
                    shape_item(2, Props::new().with(litchi_ops::Key::wire("text"), "two")),
                    shape_item(3, Props::new().with(litchi_ops::Key::wire("text"), "three")),
                ],
                BatchMode::Atomic,
                litchi_ops::EditOptions::new().semantic_limits(operation_limit),
            )
            .expect_err("operation limit");
        assert_eq!(operation_error.code(), Code::LimitExceeded);
        assert_eq!(operation_error.item(), Some(2));
        assert_eq!(source.to_bytes().expect("source unchanged"), before);

        let staged_limit = SemanticLimits::builder()
            .max_staged_bytes(1)
            .expect("valid staged-byte limit")
            .build()
            .expect("build staged-byte limit");
        let staged_error = source
            .batch_with_options(
                [shape_item(
                    1,
                    Props::new().with(litchi_ops::Key::wire("text"), "too large"),
                )],
                BatchMode::Atomic,
                litchi_ops::EditOptions::new().semantic_limits(staged_limit),
            )
            .expect_err("staged-byte limit");
        assert_eq!(staged_error.code(), Code::LimitExceeded);
        assert_eq!(staged_error.item(), Some(0));
        assert_eq!(source.to_bytes().expect("source unchanged"), before);
    }
}

#[test]
fn alternating_text_and_geometry_commands_share_a_shape_run() {
    let bytes = fixture(LARGE_SHAPE_COUNT);
    for eager in [false, true] {
        let source = open(&bytes, eager);
        let commit = source
            .batch(
                (0..LARGE_SHAPE_COUNT).map(|index| {
                    shape_item(
                        index + 1,
                        if index % 2 == 0 {
                            Props::new().with(litchi_ops::Key::wire("text"), "alternating text")
                        } else {
                            Props::new().with(litchi_ops::Key::wire("x"), "1in")
                        },
                    )
                }),
                BatchMode::Atomic,
            )
            .expect("alternating same-slide shape commands");
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.value().len(), LARGE_SHAPE_COUNT);
        assert!(commit.value().iter().all(|item| matches!(item,
            ItemResult::Applied(applied) if applied.changed)));
        let output = commit.file().to_bytes().expect("serialize command result");
        let package = litchi_pptx::Package::from_bytes(&output).expect("open result");
        let presentation = package.presentation().expect("presentation");
        let slide = presentation.slide(0).expect("slide access").expect("slide");
        let scene = slide.shapes().expect("shape scene");
        for index in 0..LARGE_SHAPE_COUNT {
            let shape = scene.at(index).expect("shape");
            if index % 2 == 0 {
                assert_eq!(shape.text(), Some("alternating text"));
                assert_eq!(
                    shape.common().bounds().expect("bounds").x(),
                    index as i64 * 100
                );
            } else {
                let original = format!("original-{index}");
                assert_eq!(shape.text(), Some(original.as_str()));
                assert_eq!(shape.common().bounds().expect("bounds").x(), 914_400);
            }
        }
        assert_eq!(source.to_bytes().expect("immutable source"), bytes);
    }
}
