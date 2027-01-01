//! Media definitions, posters and play settings in binary PowerPoint.
#![cfg(feature = "ppt")]
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, NewNode, Props,
    batch::{Options, Unsupported},
};

const REAL: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-media-objects.ppt");
const SOUND: &[u8] = include_bytes!("../../../test-data/poi/test-data/slideshow/sound.ppt");
const WAV: &[u8] =
    include_bytes!("../../../test-data/iwork/keynote/media-replacement-assets/tone.wav");
const CLIP: &str = "/slide[1]/audio[1]";
const MOVIE: &str = "/slide[1]/video[1]";
const POSTER: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

fn blank() -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}
fn read(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {path} {key}"))
        .value()
        .to_string()
}
fn source() -> String {
    use base64::Engine as _;
    format!(
        "data:audio/wav;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(WAV)
    )
}
fn add<'a>(kind: &'a str, source: &'a str) -> BatchItem<'a> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/slide[1]".into());
    item.kind = Some(kind.into());
    item.props = Some(Props::from_wire([
        ("path", source),
        ("poster", POSTER),
        ("name", kind),
        ("autoStart", "true"),
        ("loop", "true"),
        ("volume", "0.35"),
        ("playAcrossSlides", "true"),
    ]));
    item
}
fn check(file: &File) {
    for path in [CLIP, MOVIE] {
        for (key, value) in [
            ("autoPlay", "true"),
            ("loop", "true"),
            ("volume", "35"),
            ("stopAfterSlides", "999"),
        ] {
            assert_eq!(read(file, path, key), value, "{path} {key}");
        }
    }
    assert_eq!(read(file, MOVIE, "target"), r"C:\Movies\file.avi");
    let p = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap())
        .unwrap()
        .presentation()
        .unwrap();
    assert!(
        p.sound_inventory()
            .unwrap()
            .unwrap()
            .sounds
            .iter()
            .any(|s| s.data == WAV)
    );
}

#[test]
fn add_play_replay_and_undo() {
    let src = source();
    let audio = add("audio", &src);
    let video = add("video", r"C:\Movies\file.avi");
    for file in [blank(), litchi_ops::open_bytes(REAL.to_vec()).unwrap()] {
        let original = file.to_bytes().unwrap();
        for mode in MODES {
            let mut same = BatchItem::new("set");
            same.path = Some(MOVIE.into());
            same.props = Some(Props::from_wire([
                ("volume", "35"),
                ("autoStart", "true"),
                ("src", r"C:\Movies\file.avi"),
            ]));
            let b = file.batch([&audio, &video, &same], mode).unwrap();
            assert!(
                matches!(b.value(),[ItemResult::Applied(a),ItemResult::Applied(v),ItemResult::Applied(s)] if a.changed && v.changed && !s.changed)
            );
            check(b.file());
            assert_eq!(
                b.patch()
                    .inverse()
                    .apply(b.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original
            );
            let dump = b.file().dump().unwrap();
            let replay = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert!(
                replay
                    .value()
                    .iter()
                    .all(|v| matches!(v, ItemResult::Applied(_)))
            );
            check(replay.file());
            let removed = b.file().remove(CLIP).unwrap();
            assert_eq!(read(&removed, MOVIE, "volume"), "35");
            assert!(removed.get(CLIP).is_err());
        }
    }
}

#[test]
fn office_settings_and_replacement() {
    let file = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let path = "/slide[3]/audio[1]";
    let current = [
        ("loop", "true"),
        ("volume", "80"),
        ("autoPlay", "true"),
        ("hide", "true"),
        ("rewind", "true"),
        ("stopAfterSlides", "999"),
    ];
    for (key, value) in current {
        assert_eq!(read(&file, path, key), value);
        let unchanged = file.set(path, Props::from_wire([(key, value)])).unwrap();
        assert_eq!(unchanged.to_bytes().unwrap(), REAL);
    }
    let src = source();
    let mut change = [
        ("volume", "19.125"),
        ("autoPlay", "false"),
        ("loop", "false"),
        ("stopAfterSlides", "3"),
        ("src", &src),
        ("poster", POSTER),
    ];
    for _ in 0..2 {
        let props = Props::from_wire(change);
        let result = file.set(path, &props).unwrap();
        assert_eq!(read(&result, path, "volume"), "19.125");
        assert_eq!(read(&result, path, "stopAfterSlides"), "3");
        assert_eq!(read(&result, path, "autoPlay"), "false");
        assert_eq!(
            result.to_bytes().unwrap(),
            result.set(path, &props).unwrap().to_bytes().unwrap()
        );
        change.reverse();
    }
}

#[test]
fn conflicts_and_warning_keys() {
    let file = litchi_ops::open_bytes(SOUND.to_vec()).unwrap();
    for mut keys in [
        [("src", "file.mp3"), ("PaTH", "other.wav")],
        [("autoStart", "false"), ("autoPlay", "true")],
        [("playAcrossSlides", "true"), ("stopAfterSlides", "2")],
    ] {
        for _ in 0..2 {
            assert!(file.set(CLIP, Props::from_wire(keys)).is_err());
            keys.reverse();
        }
    }
    for (key, value) in [
        ("PaTh", "video.mp4"),
        ("SrC", "data:audio/mpeg;base64,AA=="),
        ("PoSTer", "https://example.org/icon.png"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(CLIP.into());
        item.props = Some(Props::from_wire([(key, value), ("name", "Kept")]));
        let e = file.apply(&item).unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedProperty);
        assert_eq!(e.property_wire(), Some(key));
        for mode in MODES {
            let b = file
                .batch_with(
                    [&item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            assert!(
                matches!(b.value(),[ItemResult::Applied(c)] if c.warnings[0].property_wire()==Some(key))
            );
            assert_eq!(read(b.file(), CLIP, "name"), "Kept");
        }
    }
    for (key, value) in [
        ("volume", "110"),
        ("src", "data:audio/wav;base64,AAAA"),
        ("loop", "what"),
    ] {
        assert_eq!(
            file.set(CLIP, Props::from_wire([(key, value)]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        )
    }
}

#[test]
fn change_back_in_one_batch_and_keep_finite_playback() {
    let source = blank();
    let deck = source.apply(add("media", "song.mp3")).unwrap();
    let file = deck.file();
    for (key, b, a) in [
        ("autoStart", "false", "true"),
        ("volume", "72", "35"),
        ("loop", "false", "true"),
        ("stopAfterSlides", "4", "999"),
        ("rewind", "false", "true"),
        ("hide", "true", "false"),
        ("playAcrossSlides", "false", "true"),
        ("path", "song.mid", "song.mp3"),
    ] {
        let item = |v| {
            let mut i = BatchItem::new("set");
            i.path = Some(CLIP.into());
            i.props = Some(Props::from_wire([(key, v)]));
            i
        };
        for mode in MODES {
            let b = file.batch([&item(b), &item(a)], mode).unwrap();
            assert!(
                matches!(b.value(),[ItemResult::Applied(x),ItemResult::Applied(y)] if x.changed && y.changed),
                "{key}"
            );
            let field = match key {
                "autoStart" => "autoPlay",
                "path" => "target",
                _ => key,
            };
            assert_eq!(read(b.file(), CLIP, field), a, "{key}");
            assert_eq!(
                b.patch()
                    .inverse()
                    .apply(b.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
    let finite = file
        .set(CLIP, Props::from_wire([("stopAfterSlides", "3")]))
        .unwrap();
    for props in [
        [("playAcrossSlides", "true"), ("volume", "29")],
        [("volume", "29"), ("playAcrossSlides", "true")],
    ] {
        let next = finite.set(CLIP, Props::from_wire(props)).unwrap();
        assert_eq!(read(&next, CLIP, "stopAfterSlides"), "3");
        assert_eq!(read(&next, CLIP, "volume"), "29");
    }
}

#[test]
fn reconnect_an_office_poster_without_a_movie() {
    let file = litchi_ops::open_bytes(REAL.to_vec()).unwrap();
    let path = "/slide[2]/media[1]";
    let edited = file
        .set(
            path,
            Props::from_wire([("src", r"C:\Movies\new.mp4"), ("volume", "45")]),
        )
        .unwrap();
    assert_eq!(read(&edited, path, "mediaType"), "video");
    assert_eq!(read(&edited, "/slide[2]/video[1]", "volume"), "45");
    assert_eq!(read(&edited, "/slide[3]/audio[1]", "volume"), "80");
    assert!(edited.remove(path).unwrap().get(path).is_err());
}

#[test]
fn equal_wave_keeps_the_producers_duration() {
    use base64::Engine as _;
    let file = litchi_ops::open_bytes(SOUND.to_vec()).unwrap();
    let original = include_bytes!("../../../test-data/poi/test-data/slideshow/ringin.wav");
    let src = format!(
        "data:audio/wav;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(original)
    );
    let unchanged = file
        .set(CLIP, Props::from_wire([("src", src.as_str())]))
        .unwrap();
    assert_eq!(unchanged.to_bytes().unwrap(), SOUND);
}

#[path = "ppt_media/timing.rs"]
mod timing;

#[test]
fn add_on_writer_transition_slides() {
    for bytes in [
        &include_bytes!("../../../test-data/poi/test-data/slideshow/WithLinks.ppt")[..],
        &include_bytes!("../../../test-data/poi/test-data/slideshow/44770.ppt")[..],
    ] {
        let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let result = file.apply(add("video", "movie.avi")).unwrap();
        assert_eq!(read(result.file(), MOVIE, "volume"), "35");
        let click = result
            .file()
            .set(MOVIE, Props::from_wire([("autoPlay", "false")]))
            .unwrap();
        assert_eq!(read(&click, MOVIE, "autoPlay"), "false");
    }
}

#[test]
fn volume_on_legacy_animation_slides_is_named_and_skippable() {
    use litchi_ppt::{
        Builder,
        animation::{AnimationInfo, LegacyAnimationAtom, LegacyAnimationBuild},
    };
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 10, 10, 240, 40, "First")
        .unwrap();
    let mut info = AnimationInfo::new();
    info.legacy_atom = Some(LegacyAnimationAtom {
        build_type: LegacyAnimationBuild::OneBuild,
        order_id: 1,
        ..Default::default()
    });
    builder.set_shape_animation(slide, 0, info).unwrap();
    let package = builder.build().unwrap();
    let original = package.to_bytes().unwrap();
    let file = litchi_ops::open_bytes(original.clone()).unwrap();
    let mut create = add("video", "show.mp4");
    create.props = Some(Props::from_wire([
        ("src", "show.mp4"),
        ("VOLume", "35"),
        ("name", "Clip"),
    ]));
    let mut change = BatchItem::new("set");
    change.path = Some(MOVIE.into());
    change.props = Some(Props::from_wire([("name", "Changed"), ("Volume", "20")]));
    let error = file.apply(&create).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("VOLume"));
    for mode in MODES {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result = file.batch_with([&create, &change], &options).unwrap();
        assert!(
            matches!(result.value(),[ItemResult::Applied(a),ItemResult::Applied(b)] if a.warnings[0].property_wire()==Some("VOLume") && b.warnings[0].property_wire()==Some("Volume"))
        );
        assert_eq!(read(result.file(), MOVIE, "name"), "Changed");
        let edited = litchi_ppt::Package::from_bytes(&result.file().to_bytes().unwrap())
            .unwrap()
            .presentation()
            .unwrap();
        let page = edited.slide_at(0).unwrap().unwrap();
        assert_eq!(
            page.animations().unwrap()[0].animation.legacy_atom,
            package
                .presentation()
                .unwrap()
                .slide_at(0)
                .unwrap()
                .unwrap()
                .animations()
                .unwrap()[0]
                .animation
                .legacy_atom
        );
        assert!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
    }
}

#[test]
fn wave_samples_do_not_use_the_review_metadata_budget() {
    let size = 10 * 1024 * 1024;
    let mut wave = WAV[..44].to_vec();
    assert_eq!(&wave[36..40], b"data");
    wave[4..8].copy_from_slice(&(size + 36u32).to_le_bytes());
    wave[40..44].copy_from_slice(&size.to_le_bytes());
    wave.resize(44 + size as usize, 0);
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("long.wav");
    std::fs::write(&path, &wave).unwrap();
    let deck = blank();
    let clip = deck.apply(add("audio", path.to_str().unwrap())).unwrap();
    let renamed = clip
        .file()
        .set(CLIP, Props::from_wire([("name", "long")]))
        .unwrap();
    let view = litchi_ppt::Package::from_bytes(&renamed.to_bytes().unwrap())
        .unwrap()
        .presentation()
        .unwrap();
    assert_eq!(
        view.sound_inventory().unwrap().unwrap().sounds[0]
            .data
            .len(),
        wave.len()
    );
    assert!(renamed.remove(CLIP).unwrap().get(CLIP).is_err());
}
#[path = "ppt_media/released.rs"]
mod released;

#[test]
fn wrong_media_kind_names_the_source_and_expected_type() {
    let deck = blank();
    let wave = source();
    for (kind, path, expected) in [
        ("video", wave.as_str(), "movie"),
        ("audio", "show.mp4", "sound"),
    ] {
        let error = deck.apply(add(kind, path)).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("path"));
        assert!(error.to_string().contains(expected));
        assert!(!error.to_string().contains("replace"));
    }
}

#[test]
fn new_media_use_pptx_names_and_bounds() {
    let mut file = blank();
    for (kind, src, name, path) in [
        ("audio", "v.mid", "Audio 1", CLIP),
        ("video", "show.avi", "Video 1", MOVIE),
        ("media", "show.mp4", "Video 3", "/slide[1]/video[2]"),
    ] {
        file = file
            .add(
                "/slide[1]",
                NewNode::wire(kind).prop(litchi_ops::Key::wire("src"), src),
            )
            .unwrap()
            .file;
        for (key, value) in [
            ("x", "2.54cm"),
            ("y", "2.54cm"),
            ("width", "10.16cm"),
            ("height", "7.62cm"),
            ("name", name),
        ] {
            assert_eq!(read(&file, path, key), value);
        }
    }
}

#[path = "ppt_media/samples.rs"]
mod samples;

#[test]
fn explicit_empty_names_survive_replay_without_changing_the_default() {
    let mut deck = blank();
    for (kind, src) in [("audio", "song.mp3"), ("video", "movie.mp4")] {
        let item = NewNode::wire(kind)
            .prop(litchi_ops::Key::wire("name"), "")
            .prop(litchi_ops::Key::wire("src"), src);
        deck = deck.add("/slide[1]", item).unwrap().file;
    }
    let unnamed = |file: &File, path: &str| {
        assert!(
            file.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .all(|p| p.key() != "name")
        );
    };
    for (file, paths) in [
        (deck, &[CLIP, MOVIE][..]),
        (litchi_ops::open_bytes(SOUND.to_vec()).unwrap(), &[CLIP][..]),
    ] {
        let dump = file.dump().unwrap();
        for mode in MODES {
            let empty = litchi_ops::create(FileFormat::Ppt).unwrap();
            let result = empty.batch(dump.items(), mode).unwrap();
            for path in paths {
                unnamed(&file, path);
                unnamed(result.file(), path);
            }
            assert!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == empty.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn sound_history_limit_suggests_smaller_batches() {
    let limits = litchi_ops::transaction::SemanticLimits::builder()
        .max_snapshot_bytes(1024)
        .unwrap()
        .build()
        .unwrap();
    let source_wave = source();
    let source = blank();
    let err = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| {
                edit.add(
                    "/slide[1]",
                    NewNode::wire("audio").prop(litchi_ops::Key::wire("src"), source_wave.as_str()),
                )
            },
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::LimitExceeded);
    assert!(err.suggestion().unwrap().contains("smaller batches"));
}
