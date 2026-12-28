//! A document object belongs to all pages that refer to it.
use litchi_core::Position;
use litchi_core::patch::{BlobLimits, PatchLimits};
use litchi_ppt::Package;

const FIRST: Position = Position::new(0);
const EMBEDDED: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/ole2-embedding-2003.ppt");

#[test]
fn remove_one_frame_then_the_last_slide() {
    let source = Package::from_bytes(EMBEDDED).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_drawing(FIRST, 2052).unwrap();
    let removed = edit.commit().unwrap();
    let view = removed.package().presentation().unwrap();
    assert_eq!(view.ole_objects().unwrap().unwrap().objects.len(), 1);
    assert!(view.ole_storage(2).unwrap().is_none());
    assert!(view.ole_storage(3).unwrap().is_some());
    let undo = removed.package().apply(&removed.patch().inverse()).unwrap();
    assert_eq!(undo.package().to_bytes().unwrap(), EMBEDDED);

    let mut edit = source.edit().unwrap();
    edit.remove_slide(FIRST).unwrap();
    let removed = edit.commit().unwrap();
    let view = removed.package().presentation().unwrap();
    assert!(view.ole_objects().unwrap().is_none());
    for id in [2, 3] {
        assert!(view.ole_storage(id).unwrap().is_none());
    }
    let undo = removed.package().apply(&removed.patch().inverse()).unwrap();
    assert_eq!(undo.package().to_bytes().unwrap(), EMBEDDED);
    let limits = PatchLimits::new(
        BlobLimits::new(100, 1 << 24, 1 << 26),
        1 << 20,
        64,
        8,
        4096,
        8 << 20,
    );
    let patch = removed.patch().to_durable(limits).unwrap();
    let replay = source.apply_durable(&patch).unwrap();
    assert_eq!(
        replay.package().to_bytes().unwrap(),
        removed.package().to_bytes().unwrap()
    );
    let undo = replay.package().apply_durable(&patch.inverse()).unwrap();
    let view = undo.package().presentation().unwrap();
    for id in [2, 3] {
        assert!(view.ole_storage(id).unwrap().is_some());
    }
}

#[test]
fn remove_embedded_audio_and_linked_video() {
    for file in [
        &include_bytes!("../../../test-data/poi/test-data/slideshow/sound.ppt")[..],
        &include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/video.ppt")[..],
    ] {
        let source = Package::from_bytes(file).unwrap();
        let mut edit = source.edit().unwrap();
        edit.remove_slide(FIRST).unwrap();
        let commit = edit.commit().unwrap();
        assert!(
            commit
                .package()
                .presentation()
                .unwrap()
                .external_media()
                .unwrap()
                .is_none()
        );
        let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), file);
    }
}

#[test]
fn a_shared_hyperlink_survives_until_the_last_click_is_removed() {
    let mut writer = litchi_ppt::writer::Builder::new();
    let link = writer.add_hyperlink(litchi_ppt::writer::Hyperlink::url("https://example.org/"));
    for title in ["first", "second"] {
        let slide = writer.add_slide().unwrap();
        writer.add_textbox(slide, 10, 10, 200, 40, title).unwrap();
        writer.set_last_shape_hyperlink(slide, link).unwrap();
    }
    let mut bytes = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut bytes).unwrap();
    let source = Package::from_bytes(bytes.get_ref()).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(FIRST).unwrap();
    let one = edit.commit().unwrap().into_package();
    assert_eq!(
        one.presentation()
            .unwrap()
            .hyperlinks()
            .unwrap()
            .hyperlinks
            .len(),
        1
    );
    let mut edit = one.edit().unwrap();
    edit.set_shape_hyperlink(litchi_ppt::text_edit::Target::new(FIRST, FIRST), None)
        .unwrap();
    let none = edit.commit().unwrap();
    assert!(
        none.package()
            .presentation()
            .unwrap()
            .hyperlinks()
            .unwrap()
            .hyperlinks
            .is_empty()
    );
    assert_eq!(
        none.package()
            .apply(&none.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        one.to_bytes().unwrap()
    );
}

#[test]
fn removing_a_slide_releases_its_outline_and_notes_links() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/WithLinks.ppt"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(FIRST).unwrap();
    let commit = edit.commit().unwrap();
    let links = commit
        .package()
        .presentation()
        .unwrap()
        .hyperlinks()
        .unwrap();
    assert_eq!(
        links.hyperlinks.iter().map(|l| l.id).collect::<Vec<_>>(),
        [3]
    );
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert!(undo.package().to_bytes().unwrap() == source.to_bytes().unwrap());
    let mut edit = source.edit().unwrap();
    edit.remove_notes_page(FIRST).unwrap();
    let detached = edit.commit().unwrap();
    let links = detached
        .package()
        .presentation()
        .unwrap()
        .hyperlinks()
        .unwrap();
    assert_eq!(
        links.hyperlinks.iter().map(|l| l.id).collect::<Vec<_>>(),
        [1, 2, 3]
    );
}

#[test]
fn a_new_image_replaces_the_object_but_keeps_the_frame() {
    let source = Package::from_bytes(EMBEDDED).unwrap();
    let mut edit = source.edit().unwrap();
    let image = include_bytes!("../../../test-data/equations/x-squared.png");
    let target = litchi_ppt::text_edit::Target::new(FIRST, Position::new(1));
    edit.set_picture_sources(&[(target, image)]).unwrap();
    let commit = edit.commit().unwrap();
    let view = commit.package().presentation().unwrap();
    assert!(view.ole_storage(2).unwrap().is_none());
    assert!(view.ole_storage(3).unwrap().is_some());
    let slide = view.slide_at(0).unwrap().unwrap();
    let shapes = slide.shapes().unwrap();
    assert_eq!(shapes[1].as_picture().unwrap().external_object_id(), None);
    assert!(shapes[2].as_object_frame().is_some());
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(undo.package().to_bytes().unwrap(), EMBEDDED);
}

#[test]
fn changing_the_last_click_releases_its_screen_tip() {
    use litchi_ppt::hyperlink::{Click, Target};
    let target = litchi_ppt::text_edit::Target::new(FIRST, FIRST);
    let mut source = Package::from_bytes(EMBEDDED).unwrap();
    for name in ["first", "second"] {
        let mut edit = source.edit().unwrap();
        let url = format!("https://example.org/{name}");
        let click = Click {
            target: Target::Url(url.clone()),
            tooltip: Some(name.into()),
        };
        edit.set_shape_hyperlink(target, Some(&click)).unwrap();
        source = edit.commit().unwrap().into_package();
        let links = source.presentation().unwrap().hyperlinks().unwrap();
        assert_eq!(links.hyperlinks.len(), 1);
        assert_eq!(links.hyperlinks[0].target.as_ref(), Some(&url));
        assert_eq!(
            links.hyperlinks[0]
                .extension
                .as_ref()
                .unwrap()
                .screen_tip
                .as_deref(),
            Some(name)
        );
    }
}

#[test]
fn deleting_the_media_frame_removes_its_playback_timeline() {
    let file = include_bytes!("../../../test-data/poi/test-data/slideshow/sound.ppt");
    let source = Package::from_bytes(file).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_drawing(FIRST, 4098).unwrap();
    let commit = edit.commit().unwrap();
    let view = commit.package().presentation().unwrap();
    assert!(view.external_media().unwrap().is_none());
    let slide = view.slide_at(0).unwrap().unwrap();
    assert!(slide.animations().unwrap().is_empty());
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(undo.package().to_bytes().unwrap(), file);
}

#[test]
fn stored_inverse_composes_with_slide_insertions_and_deletions() {
    let limits = PatchLimits::new(
        BlobLimits::new(100, 1 << 24, 1 << 26),
        1 << 20,
        64,
        16,
        4096,
        8 << 20,
    );
    let source = Package::from_bytes(EMBEDDED).unwrap();
    let mut failures = Vec::new();
    for actions in [
        "remove",
        "insert",
        "remove insert",
        "insert remove",
        "frame insert",
        "frame remove",
        "insert insert remove",
    ] {
        let mut edit = source.edit().unwrap();
        for verb in actions.split_whitespace() {
            match verb {
                "remove" => edit.remove_slide(FIRST).unwrap(),
                "insert" => edit
                    .insert_slide(Position::new(usize::from(!actions.starts_with("remove"))))
                    .unwrap(),
                _ => edit.remove_drawing(FIRST, 2052).unwrap(),
            }
        }
        let done = edit.commit().unwrap();
        let patch = done.patch();
        let forward = patch.to_durable(limits).unwrap();
        for (index, undo) in [
            forward.inverse(),
            patch.inverse().to_durable(limits).unwrap(),
        ]
        .into_iter()
        .enumerate()
        {
            let redo = undo.inverse();
            let replay = source.apply_durable(&redo).unwrap();
            assert!(
                replay.package().to_bytes().unwrap() == done.package().to_bytes().unwrap(),
                "{actions} redo {index}"
            );
            match replay.package().apply_durable(&undo) {
                Ok(restored) => {
                    let view = restored.package().presentation().unwrap();
                    assert_eq!(view.slide_count(), 1);
                    assert_eq!(view.ole_objects().unwrap().unwrap().objects.len(), 2);
                    for id in [2, 3] {
                        assert!(view.ole_storage(id).unwrap().is_some());
                    }
                },
                Err(e) => failures.push((
                    actions,
                    index,
                    format!("{:?}", std::error::Error::source(&e)),
                )),
            }
        }
    }
    assert!(failures.is_empty(), "{failures:?}");
}

#[test]
fn opaque_slide_tags_survive_without_hiding_object_deletions() {
    let mut bytes = include_bytes!(
        "../../../test-data/microsoft-office/powerpoint/powerpoint-media-objects.ppt"
    )
    .to_vec();
    let utf16 = |s: &str| {
        s.encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let timestamp = [
        utf16("___PPT10"),
        vec![0, 0, 0x8b, 0x13, 16, 0, 0, 0, 0, 0, 0xeb, 0x2e],
    ]
    .concat();
    let offset = bytes
        .windows(timestamp.len())
        .position(|r| r == timestamp)
        .unwrap();
    bytes[offset..offset + 16].copy_from_slice(&utf16("MY_APP_1"));
    bytes[offset + 24..offset + 40].copy_from_slice(b"0123456789abcdef");
    let source = Package::from_bytes(&bytes).unwrap();
    let ole = Position::new(3);
    let media = Position::new(2);
    let view = source.presentation().unwrap();
    let page = view.slide_at(3).unwrap().unwrap();
    let shapes = page.shapes().unwrap();
    let (pos, shape) = shapes
        .iter()
        .enumerate()
        .find(|(_, s)| s.as_object_frame().is_some())
        .unwrap();
    for op in ["slide", "frame", "replace", "audio"] {
        let mut edit = source.edit().unwrap();
        match op {
            "slide" => edit.remove_slide(ole).unwrap(),
            "frame" => edit.remove_drawing(ole, shape.id()).unwrap(),
            "replace" => edit
                .set_picture_sources(&[(
                    litchi_ppt::text_edit::Target::new(ole, Position::new(pos)),
                    include_bytes!("../../../test-data/equations/x-squared.png"),
                )])
                .unwrap(),
            _ => edit.remove_drawing(media, 4098).unwrap(),
        }
        let done = edit.commit().unwrap();
        let changed = done.package().presentation().unwrap();
        assert_eq!(
            changed.ole_storage(2).unwrap().is_some(),
            op == "audio",
            "{op}"
        );
        assert_eq!(
            changed.embedded_sounds().unwrap().is_some(),
            op != "audio",
            "{op}"
        );
        assert_eq!(
            changed.slide_at(0).unwrap().unwrap().record().data,
            view.slide_at(0).unwrap().unwrap().record().data
        );
        let undo = done.package().apply(&done.patch().inverse()).unwrap();
        assert!(undo.package().to_bytes().unwrap() == bytes);
    }
}

#[path = "object_removal/sounds.rs"]
mod sounds;

#[test]
fn notes_and_object_cleanup_share_one_publication() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/45543.ppt"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(FIRST).unwrap();
    let commit = edit.commit().unwrap();
    let limits = PatchLimits::new(
        BlobLimits::new(100, 1 << 24, 1 << 26),
        1 << 20,
        64,
        16,
        4096,
        8 << 20,
    );
    let patch = commit.patch().to_durable(limits).unwrap();
    assert_eq!(patch.operations().len(), 2);
    let replay = source.apply_durable(&patch).unwrap();
    assert!(replay.package().to_bytes().unwrap() == commit.package().to_bytes().unwrap());
    let undo = replay.package().apply_durable(&patch.inverse()).unwrap();
    assert_eq!(
        undo.package()
            .presentation()
            .unwrap()
            .slide_at(0)
            .unwrap()
            .unwrap()
            .speaker_notes()
            .unwrap()
            .unwrap()
            .notes_id(),
        256
    );
}

#[test]
fn a_slide_can_be_removed_after_its_title_changed_in_the_same_edit() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/slideshow/WithLinks.ppt"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_slide_title(FIRST, "Changed").unwrap();
    edit.remove_slide(FIRST).unwrap();
    let commit = edit.commit().unwrap();
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert!(undo.package().to_bytes().unwrap() == source.to_bytes().unwrap());
    let limits = PatchLimits::new(
        BlobLimits::new(100, 1 << 24, 1 << 26),
        1 << 20,
        64,
        16,
        4096,
        8 << 20,
    );
    let patch = commit.patch().to_durable(limits).unwrap();
    let replay = source.apply_durable(&patch).unwrap();
    assert!(replay.package().to_bytes().unwrap() == commit.package().to_bytes().unwrap());
    let undo = replay.package().apply_durable(&patch.inverse()).unwrap();
    let text = |package: &Package| {
        let view = package.presentation().unwrap();
        let slide = view.slide_at(0).unwrap().unwrap();
        slide.text().unwrap().to_owned()
    };
    assert_eq!(text(undo.package()), text(&source));
}
