//! Layout and timing assignments through the binary PowerPoint facade.
#![cfg(feature = "ppt")]

#[path = "ppt_slide_layout/masters.rs"]
mod masters;
#[path = "ppt_slide_layout/timing.rs"]
mod timing;

use litchi_ops::{Code, File, OpenOptions, SourceMode, props::wire_entries};

const MASTERS: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/slide_master.ppt");
const SHAPES: &[u8] = include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt");
const SLIDE: &str = "/slide[1]";

fn owners(bytes: &[u8]) -> [File; 2] {
    [SourceMode::Auto, SourceMode::Eager].map(|mode| {
        litchi_ops::open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap()
    })
}

fn prop(file: &File, key: &str) -> String {
    file.get(SLIDE)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .value()
        .to_string()
}

fn change(file: &File, fields: &[&str]) -> File {
    let bytes = file
        .set(SLIDE, wire_entries(fields))
        .unwrap()
        .to_bytes()
        .unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert!(
        reopened
            .set(SLIDE, wire_entries(fields))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    reopened
}

#[test]
fn layout_values_identify_the_compatible_native_geometry() {
    for source in owners(SHAPES) {
        assert_eq!(prop(&source, "layout"), "Title Only");
        let file = change(
            &source,
            &["layout=Title and Content", "layoutType=titleBody"],
        );
        assert_eq!(prop(&file, "layoutType"), "titleBody");
        let file = change(&file, &["layoutType=twoColumns"]);
        assert_eq!(prop(&file, "layout"), "Two Content");
        assert_eq!(source.text().unwrap(), file.text().unwrap());
        let blank = change(&source, &["layout=blank", "hidden=true"]);
        assert_eq!(prop(&blank, "layoutType"), "blank");
        assert_eq!(prop(&blank, "title"), prop(&source, "title"));
        assert_eq!(blank.text().unwrap(), source.text().unwrap());
        for fields in [
            &["layoutType=titleOnly", "layout=Two Content"][..],
            &["masterId=2147483659"],
            &["layoutType=unknown"],
        ] {
            assert!(source.set(SLIDE, wire_entries(fields)).is_err());
            assert!(source.to_bytes().unwrap() == SHAPES);
        }
    }
}

#[test]
fn changes_master_by_native_id_and_preserves_the_other_slides() {
    for source in owners(MASTERS) {
        assert_eq!(prop(&source, "masterId"), "2147483649");
        let file = change(&source, &["masterId=2147483650"]);
        assert_eq!(prop(&file, "masterId"), "2147483650");
        assert_eq!(file.text().unwrap(), source.text().unwrap());
        assert_eq!(
            source
                .set(SLIDE, wire_entries(&["masterId=2147483651"][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedProperty
        );
    }
}

#[test]
fn missing_timing_is_inserted_once_with_effect_speed_and_automatic_advance() {
    for source in owners(SHAPES) {
        let file = change(
            &source,
            &[
                "transition=wipe",
                "transitionSpeed=fast",
                "advanceTime=5000",
                "advanceClick=false",
            ],
        );
        for (key, expected) in [
            ("transition", "wipe"),
            ("transitionSpeed", "fast"),
            ("advanceTime", "5000"),
            ("advanceClick", "false"),
        ] {
            assert_eq!(prop(&file, key), expected);
        }
        let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let reader = package.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        assert_eq!(
            slide.record().children[1].record_type,
            litchi_ppt::RecordType::SSSlideInfoAtom
        );
        let mut edit = package.edit().unwrap();
        assert!(
            edit.insert_slide_timing(
                litchi_core::Position::new(0),
                litchi_ppt::slide_order::SlideAdvance::on_click(),
                None,
                false
            )
            .is_err()
        );
        assert!(edit.commit().unwrap().patch().is_noop());
        let plain = change(&source, &["transitionSpeed=fast", "layout=titleBody"]);
        assert_eq!(prop(&plain, "transitionSpeed"), "fast");
        assert_eq!(prop(&plain, "layoutType"), "titleBody");
        assert!(source.to_bytes().unwrap() == SHAPES);
    }
}

#[test]
fn master_nodes_resolve_the_slide_and_title_master_references() {
    for file in owners(MASTERS) {
        let masters = file
            .query("slideMaster")
            .unwrap()
            .map(|result| {
                let node = result.unwrap();
                let direct = file.get(node.path().to_string().as_str()).unwrap();
                direct
                    .view()
                    .format()
                    .unwrap()
                    .map(|p| (p.key().to_string(), p.value().to_string()))
                    .collect::<std::collections::BTreeMap<_, _>>()
            })
            .collect::<Vec<_>>();
        assert_eq!(masters.len(), 3);
        assert_eq!(masters[0]["masterId"], prop(&file, "masterId"));
        assert_eq!(masters[0]["masterType"], "main");
        assert!(masters[0]["bodySizePt"].parse::<u32>().unwrap() > 0);
        assert_eq!(masters[2]["masterType"], "title");
        assert_eq!(masters[2]["parentMasterId"], masters[1]["masterId"]);
        assert_eq!(file.query("notesMaster").unwrap().count(), 0);
    }
    for file in owners(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt"
    )) {
        let notes = file.get("/notesMaster").unwrap();
        assert!(
            notes
                .view()
                .format()
                .unwrap()
                .any(|v| v.key() == "persistId")
        );
        assert_eq!(file.query("notesMaster").unwrap().count(), 1);
    }
}

#[test]
fn attach_and_detach_a_notes_page_without_changing_existing_notes() {
    use litchi_ops::{Key, NewNode};
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    for file in owners(bytes) {
        let note = || NewNode::wire("notes").prop(Key::wire("text"), "Speaker 123");
        let first = prop(&file, "notes");
        assert!(file.add(SLIDE, note()).is_err());
        let added = file.add("/slide[2]", note()).unwrap();
        let path = "/slide[2]/notes";
        assert_eq!(added.path.to_string(), path);
        let reopened = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
        assert_eq!(
            reopened
                .get(path)
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("Speaker 123")
        );
        assert_eq!(prop(&reopened, "notes"), first);
        let removed = reopened.remove(path).unwrap();
        let reopened = litchi_ops::open_bytes(removed.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.get(path).unwrap_err().code(), Code::PathNotFound);
        assert_eq!(prop(&reopened, "notes"), first);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_local_solid_background_preserves_other_master_inheritance() {
    let source = litchi_ppt::Package::from_bytes(MASTERS).unwrap();
    let reader = source.presentation().unwrap();
    let mut layout = reader.slide_at(0).unwrap().unwrap().layout().unwrap();
    layout.master_background = false;
    for file in owners(MASTERS) {
        let updated = change(&file, &["background=#123456"]);
        assert_eq!(prop(&updated, "background"), "#123456");
        let bytes = updated.to_bytes().unwrap();
        let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        let after = package.presentation().unwrap();
        assert_eq!(after.slide_at(0).unwrap().unwrap().layout(), Some(layout));
        let sibling =
            |p: &litchi_ppt::Presentation| p.slide_at(1).unwrap().unwrap().record().clone();
        assert_eq!(sibling(&after), sibling(&reader));
        assert_eq!(updated.text().unwrap(), file.text().unwrap());
        assert!(file.to_bytes().unwrap() == MASTERS);
        for set in [
            "background=garbage",
            "background.alpha=-1",
            "background=#XYZ123",
        ] {
            assert!(
                file.set(SLIDE, wire_entries(&["transition=wipe", set][..]))
                    .is_err()
            );
            assert!(file.to_bytes().unwrap() == MASTERS);
        }
    }
    let sample = include_bytes!("../../../test-data/ole/ppt/SampleShow.ppt");
    let file = litchi_ops::open_bytes(sample.to_vec()).unwrap();
    let updated = change(&file, &["background=#123456"]);
    assert_eq!(prop(&updated, "background"), "#123456");
    assert_eq!(updated.text().unwrap(), file.text().unwrap());
    assert!(file.to_bytes().unwrap() == sample);
}

#[test]
fn solid_background_and_timing_share_the_selected_slide() {
    for file in owners(SHAPES) {
        let edited = change(
            &file,
            &[
                "background=#654321",
                "layoutType=titleBody",
                "transition=wipe",
            ],
        );
        assert_eq!(prop(&edited, "background"), "#654321");
        assert_eq!(prop(&edited, "layoutType"), "titleBody");
        assert_eq!(prop(&edited, "transition"), "wipe");
    }
}

#[test]
fn title_writes_follow_the_title_placeholder_after_a_stacking_change() {
    for file in owners(SHAPES) {
        assert_eq!(prop(&file, "title"), "Title Placeholder");
        let moved = file
            .set("/slide[1]/placeholder[1]", wire_entries(&["zorder=3"][..]))
            .unwrap();
        let old = moved.to_bytes().unwrap();
        let change = moved
            .edit(|tx| tx.set(SLIDE, wire_entries(&["title=Résumé 2026"][..])))
            .unwrap();
        let bytes = change.file().to_bytes().unwrap();
        let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(prop(&reopened, "title"), "Résumé 2026");
        let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide_at(0).unwrap().unwrap();
        let (index, shape) = slide.title_placeholder().unwrap().unwrap();
        assert_eq!(index, 2);
        assert_eq!(shape.text().unwrap(), "Résumé 2026");
        assert_eq!(
            reopened.text().unwrap(),
            moved
                .text()
                .unwrap()
                .replace("Title Placeholder", "Résumé 2026")
        );
        assert!(
            reopened
                .set(SLIDE, wire_entries(&["title=Résumé 2026"][..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        assert!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == old
        );
        assert!(file.to_bytes().unwrap() == SHAPES);
    }
}

#[test]
fn a_title_requires_a_valid_assignment() {
    for file in owners(MASTERS) {
        let updated = change(&file, &["title=Annual review"]);
        assert_eq!(prop(&updated, "title"), "Annual review");
        for set in [
            &["title=Heading", "hidden=true"][..],
            &["hidden=true", "Title=Heading"],
            &["title="],
            &["title=Invalid\0text"],
            &["title=First", "Title=Second"],
        ] {
            assert!(file.set(SLIDE, wire_entries(set)).is_err());
            assert!(file.to_bytes().unwrap() == MASTERS);
        }
    }
}

#[test]
fn titles_keep_their_spaces_paragraphs_and_owner_across_edits_and_replay() {
    use litchi_core::FileFormat;
    use litchi_ops::{BatchItem, BatchMode, Key, NewNode, Props};
    let empty = || litchi_ops::create(FileFormat::Ppt).unwrap();
    let blank = empty().add("/", NewNode::wire("slide")).unwrap().file;
    let blank = blank.to_bytes().unwrap();
    let missing = include_bytes!("../../../test-data/ole/ppt/ppt_with_png.ppt");
    let inline =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    let title = "  First\u{b}Second 📊  ";
    let item = |value: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(SLIDE.into());
        item.props = Some(Props::new().with(Key::wire("title"), value));
        item
    };
    for (source, local) in [
        (&blank[..], true),
        (&missing[..], false),
        (
            &include_bytes!("../../../test-data/ole/ppt/graph-freeform.ppt")[..],
            true,
        ),
        (&inline[..], true),
        (MASTERS, false),
    ] {
        for file in owners(source) {
            let commit = file
                .edit(|tx| tx.set(SLIDE, wire_entries(&["title=  First\r\nSecond 📊  "][..])))
                .unwrap();
            let bytes = commit.file().to_bytes().unwrap();
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == source
            );
            let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
            assert_eq!(prop(&reopened, "title"), title);
            assert_eq!(prop(&reopened, "layout"), prop(&file, "layout"));
            assert!(
                reopened
                    .set(SLIDE, litchi_ops::props! {Key::wire("title") => title})
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let native = litchi_ppt::Package::from_bytes(&bytes).unwrap();
            let reader = native.presentation().unwrap();
            let slide = reader.slide_at(0).unwrap().unwrap();
            assert_eq!(slide.has_inline_title().unwrap(), local);
            let (_, shape) = slide.title_placeholder().unwrap().unwrap();
            assert_eq!(
                reader
                    .shared_shape_text_runs(0, shape.id())
                    .unwrap()
                    .unwrap()
                    .text(),
                title
            );
            let dump = reopened.dump().unwrap();
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let replay = empty().batch(dump.items(), mode).unwrap();
                assert_eq!(prop(replay.file(), "title"), title);
                let changes = [item(title), item("Other"), item("  First\nSecond 📊  ")];
                let batch = file.batch(&changes, mode).unwrap();
                assert_eq!(prop(batch.file(), "title"), title);
                assert!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == source
                );
            }
        }
    }
}

#[test]
fn notes_format_follows_text_and_undo_is_exact() {
    use litchi_ops::{Key, NewNode};
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    for source in owners(bytes) {
        let path = "/slide[2]/notes";
        let file = source
            .add(
                "/slide[2]",
                NewNode::wire("notes")
                    .prop(Key::wire("text"), "Speaker")
                    .prop(Key::wire("direction"), "rtl")
                    .prop(Key::wire("lang"), "ar-SA"),
            )
            .unwrap()
            .file;
        let before = file.to_bytes().unwrap();
        let repeat = ["dir=rtl", "lang=ar-SA"];
        assert!(
            file.set(path, wire_entries(&repeat[..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
        let mut assignment = ["lang=fr-FR", "direction=ltr", "text=New notes"];
        for _ in 0..2 {
            assignment.reverse();
            let commit = file
                .edit(|tx| tx.set(path, wire_entries(&assignment[..])))
                .unwrap();
            let changed = commit.file();
            assert_eq!(
                changed.get(path).unwrap().view().text().unwrap().unwrap(),
                "New notes"
            );
            assert_eq!(prop(changed, "notes"), prop(&source, "notes"));
            assert!(
                changed
                    .set(path, wire_entries(&assignment[..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == changed.to_bytes().unwrap()
            );
            assert!(
                commit
                    .patch()
                    .inverse()
                    .apply(changed)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == before
            );
        }
        let err = file
            .set(path, wire_entries(&["text=Changed", "LaNg=bad tag"][..]))
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("LaNg"));
        assert_eq!(err.code(), Code::InvalidValue);
    }
}

#[test]
fn vacant_body_slots_do_not_own_the_title() {
    for (file, number) in [
        ("bug61881", 17),
        ("bug61881", 24),
        ("41246-1", 35),
        ("42520", 14),
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/slideshow")
            .join(format!("{file}.ppt"));
        let original = std::fs::read(path).unwrap();
        let source = litchi_ops::open_bytes(original.clone()).unwrap();
        let slide = format!("/slide[{number}]");
        let changed = source
            .set(slide.as_str(), wire_entries(&["title=Next"][..]))
            .unwrap()
            .to_bytes()
            .unwrap();
        let bodies = |bytes: &[u8]| {
            let package = litchi_ppt::Package::from_bytes(bytes).unwrap();
            let reader = package.presentation().unwrap();
            let page = reader.slide_at(number - 1).unwrap().unwrap();
            page.outline_text_bodies().to_vec()
        };
        let after = bodies(&changed);
        assert_eq!(after[0].text().unwrap(), "Next");
        assert_eq!(&bodies(&original)[1..], &after[1..]);
    }
}

#[test]
fn a_returning_layout_recovers_the_placeholders_outline_slots() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let file = litchi_ops::open_bytes(SHAPES.to_vec()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commands = [
            ("layout", "blank"),
            ("layout", "titleOnly"),
            ("title", "Restored"),
        ]
        .map(|kv| {
            let mut item = BatchItem::new("set");
            item.path = Some(SLIDE.into());
            item.props = Some(Props::from_wire([kv]));
            item
        });
        let done = file.batch(commands, mode).unwrap();
        assert_eq!(prop(done.file(), "title"), "Restored");
        assert_eq!(prop(done.file(), "layoutType"), "titleOnly");
        assert!(
            done.patch()
                .inverse()
                .apply(done.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == SHAPES
        );
    }
}
