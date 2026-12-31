//! PowerPoint's main and interactive sequences can address the same video.
use super::{File, MOVIE, Props, read};
use litchi_ppt::animation::{ExtendedTimeNode, LegacyAnimationAtom};

const MOVIES: &[u8] = include_bytes!("../../../../test-data/ole/ppt/media/movie-timing.ppt");

fn effects(
    file: &File,
    slide: usize,
) -> (
    Vec<ExtendedTimeNode>,
    Option<LegacyAnimationAtom>,
    Option<u32>,
) {
    let view = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .presentation()
        .unwrap();
    let page = view.slide_at(slide - 1).unwrap().unwrap();
    let id = page.shapes().unwrap()[1].id();
    let old = page
        .animations()
        .unwrap()
        .iter()
        .find(|a| a.shape_id == id)
        .and_then(|a| a.animation.legacy_atom.clone());
    let ext = page.animation_extension().unwrap().unwrap();
    let mut children = ext.time_node.as_ref().unwrap().children.clone();
    children.retain(|c| c.visual_target.is_none());
    (children, old, ext.animation_hash)
}

#[test]
fn automatic_movies_keep_pause_and_manual_starts_keep_their_trigger() {
    let file = litchi_ops::open_bytes(MOVIES.to_vec()).unwrap();
    for (slide, auto) in [(1, true), (2, false), (3, true), (4, false), (5, true)] {
        let path = format!("/slide[{slide}]/video[1]");
        let path = path.as_str();
        let initial = effects(&file, slide);
        assert_eq!(read(&file, path, "autoPlay"), auto.to_string(), "{path}");
        let equal = file
            .set(
                path,
                Props::from_wire([("autoPlay", if auto { "true" } else { "false" })]),
            )
            .unwrap();
        assert!(
            equal.to_bytes().unwrap() == MOVIES,
            "{path} changed on equal start"
        );
        for props in [
            Props::from_wire([("volume", "50")]),
            Props::from_wire([("loop", if slide == 3 { "false" } else { "true" })]),
        ] {
            let changed = file.set(path, props).unwrap();
            assert_eq!(effects(&changed, slide), initial, "{path}");
        }
    }
    let manual = "/slide[2]/video[1]";
    let started = file
        .set(manual, Props::from_wire([("autoPlay", "true")]))
        .unwrap();
    assert_eq!(read(&started, manual, "autoPlay"), "true");
    let dump = file.dump().unwrap();
    let replay = litchi_ops::create(litchi_core::FileFormat::Ppt)
        .unwrap()
        .batch(dump.items(), super::BatchMode::Atomic)
        .unwrap();
    assert_eq!(read(replay.file(), MOVIE, "autoPlay"), "true");
    let click = file
        .set(MOVIE, Props::from_wire([("autoPlay", "false")]))
        .unwrap();
    assert_eq!(read(&click, MOVIE, "autoPlay"), "false");
    assert_eq!(
        read(
            &click
                .set(MOVIE, Props::from_wire([("autoPlay", "true")]))
                .unwrap(),
            MOVIE,
            "autoPlay"
        ),
        "true"
    );
}

#[test]
fn changing_volume_alone_preserves_the_click_sequence_atom() {
    let file = litchi_ops::open_bytes(MOVIES.to_vec()).unwrap();
    let before = effects(&file, 2);
    assert!(before.1.as_ref().is_some_and(|a| a.play && !a.automatic));
    let edited = file
        .set("/slide[2]/video[1]", Props::from_wire([("volume", "50")]))
        .unwrap();
    assert_eq!(effects(&edited, 2).1, before.1);
}

#[test]
fn removing_an_empty_poster_preserves_the_other_shapes_timing() {
    let file = litchi_ops::open_bytes(MOVIES.to_vec()).unwrap();
    let before = effects(&file, 6);
    let removed = file.remove("/slide[6]/media[1]").unwrap();
    let view = litchi_ppt::Package::from_bytes(&removed.to_bytes().unwrap())
        .unwrap()
        .presentation()
        .unwrap();
    let page = view.slide_at(5).unwrap().unwrap();
    assert_eq!(page.shapes().unwrap().len(), 1);
    let ext = page.animation_extension().unwrap().unwrap();
    assert_eq!(ext.animation_hash, before.2);
    assert_eq!(ext.time_node.as_ref().unwrap().children, before.0);
}

#[test]
fn shared_sequence_removal_names_the_drawing_instead_of_a_source_assignment() {
    let file = litchi_ops::open_bytes(MOVIES.to_vec()).unwrap();
    let error = file.remove("/slide[5]/video[1]").unwrap_err();
    assert_eq!(error.property_wire(), None);
    assert!(error.to_string().contains("sequence"), "{error}");
    let mut item = super::BatchItem::new("set");
    item.path = Some("/slide[5]/video[1]".into());
    item.props = Some(Props::from_wire([
        ("AuToStart", "false"),
        ("volume", "51"),
        ("PaTh", "next.mp4"),
        ("name", "Kept"),
    ]));
    let warning = super::Options::new().unsupported(super::Unsupported::Warn);
    let result = file.batch_with([&item], &warning).unwrap();
    let path = item.path.as_deref().unwrap();
    assert_eq!(read(result.file(), path, "name"), "Kept");
    assert_eq!(read(result.file(), path, "target"), "next.mp4");
    assert_eq!(read(result.file(), path, "volume"), "51");
    assert!(
        matches!(result.value(),[super::ItemResult::Applied(c)] if c.warnings.len()==1 && c.warnings[0].property_wire()==Some("AuToStart"))
    );
}
