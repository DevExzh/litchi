//! Playback of PPTX audio and video pictures: volume, automatic start,
//! repetition and trim, next to the other animations of the slide.
#![cfg(feature = "pptx")]

use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props, create, open_bytes,
};

/// Not playable files: media payloads are stored as they are.
const MP4: &str = "data:video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAG1wNDJpc29t";
const MP3: &str = "data:audio/mpeg;base64,SUQzAwAAAAAAAA==";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const VIDEO: &str = "/slide[1]/video[1]";
const KEYS: [&str; 5] = ["volume", "autoPlay", "loop", "trimStart", "trimEnd"];

fn data(path: &str) -> File {
    let root = concat!(env!("CARGO_MANIFEST_DIR"), "/../../test-data/");
    open_bytes(std::fs::read(format!("{root}{path}")).unwrap()).unwrap()
}

fn presentation() -> File {
    let file = create(litchi_core::FileFormat::Pptx).unwrap();
    if file.query("slide").unwrap().count() > 0 {
        return file;
    }
    file.add("/", NewNode::wire("slide")).unwrap().file
}

fn media(
    kind: &'static str,
    src: &'static str,
    props: &[(&'static str, &'static str)],
) -> NewNode<'static> {
    let mut node = NewNode::wire(kind)
        .prop(Key::wire("src"), src)
        .prop(Key::wire("poster"), PNG);
    for (key, value) in props {
        node = node.prop(Key::wire(*key), *value);
    }
    node
}

fn with_video(props: &[(&'static str, &'static str)]) -> File {
    presentation()
        .add("/slide[1]", media("video", MP4, props))
        .unwrap()
        .file
}

fn with_shape(file: &File) -> File {
    let node = NewNode::wire("shape")
        .prop(Key::wire("text"), "Box")
        .prop(Key::wire("width"), "3cm")
        .prop(Key::wire("height"), "2cm");
    file.add("/slide[1]", node).unwrap().file
}

fn animate(file: &File, trigger: &'static str) -> File {
    let node = NewNode::wire("animation")
        .prop(Key::wire("effect"), "fade")
        .prop(Key::wire("trigger"), trigger);
    file.add("/slide[1]/shape[1]", node).unwrap().file
}

fn set(
    file: &File,
    path: &str,
    props: &[(&'static str, &'static str)],
) -> litchi_ops::Result<File> {
    file.set(path, Props::from_wire(props.iter().copied()))
}

fn value(file: &File, path: &str, key: &'static str) -> Option<String> {
    prop(&file.get(path).unwrap(), key)
}

fn prop(node: &litchi_ops::node::Node<'_>, key: &str) -> Option<String> {
    let mut format = node.view().format().unwrap();
    format.find(|p| p.key() == key).map(|p| p.to_string())
}

fn values(file: &File, path: &str) -> [Option<String>; 5] {
    KEYS.map(|key| value(file, path, key))
}

fn some<const N: usize>(values: [&str; N]) -> [Option<String>; N] {
    values.map(|value| (!value.is_empty()).then(|| value.to_owned()))
}

fn slide(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    String::from_utf8(package.get_part(&name).unwrap().blob().to_vec()).unwrap()
}

fn timing(file: &File) -> String {
    let xml = slide(file);
    match xml.find("<p:timing") {
        Some(start) => xml[start..xml.find("</p:timing>").unwrap()].to_owned(),
        None => String::new(),
    }
}

/// Setting what the reader reports leaves the file as it is.
fn assert_settled(file: &File, path: &str) {
    let bytes = file.to_bytes().unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    for key in KEYS {
        if let Some(text) = value(&file, path, key) {
            let same = file
                .set(path, Props::from_wire([(key, text.as_str())]))
                .unwrap();
            assert!(same.to_bytes().unwrap() == bytes, "{key}={text}");
        }
    }
}

#[test]
fn a_new_clip_takes_its_playback() {
    let plain = with_video(&[]);
    assert_eq!(values(&plain, VIDEO), some(["", "", "", "", ""]));
    assert_eq!(timing(&plain), "");
    let file = with_video(&[
        ("volume", "35"),
        ("AutoStart", "true"),
        ("loop", "true"),
        ("trimStart", "1.5s"),
        ("trimEnd", "00:00:02.250"),
    ]);
    let expected = some(["35", "true", "true", "1500", "2250"]);
    assert_eq!(values(&file, VIDEO), expected);
    let xml = slide(&file);
    assert!(xml.contains(r#"<p14:trim st="1500" end="2250"/>"#));
    assert!(xml.contains(
        r#"<p:video><p:cMediaNode vol="35000"><p:cTn id="7" repeatCount="indefinite" fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn>"#
    ));
    assert!(xml.contains(
        r#"presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="afterEffect""#
    ));
    let reopened = open_bytes(file.to_bytes().unwrap()).unwrap();
    assert_eq!(values(&reopened, VIDEO), expected);
    assert_settled(&file, VIDEO);
    let audio = presentation()
        .add("/slide[1]", media("audio", MP3, &[("volume", "100")]))
        .unwrap()
        .file;
    assert_eq!(
        value(&audio, "/slide[1]/audio[1]", "volume").as_deref(),
        Some("100")
    );
    assert!(slide(&audio).contains("<p:audio><p:cMediaNode vol=\"100000\">"));
    assert!(slide(&audio).contains(r#"evt="onStopAudio""#));
}

#[test]
fn each_setting_is_changed_and_removed_again() {
    let file = open_bytes(with_video(&[("volume", "80")]).to_bytes().unwrap()).unwrap();
    for (key, on, off) in [
        ("volume", "12.5", "80"),
        ("autoPlay", "true", "false"),
        ("loop", "true", "false"),
        ("trimStart", "700", "0"),
        ("trimEnd", "700", "none"),
    ] {
        let changed = set(&file, VIDEO, &[(key, on)]).unwrap();
        assert_eq!(value(&changed, VIDEO, key).as_deref(), Some(on));
        assert_settled(&changed, VIDEO);
        let back = set(&changed, VIDEO, &[(key, off)]).unwrap();
        assert_eq!(slide(&back), slide(&file), "{key}");
        // An assignment of the value it has already changes nothing.
        let same = set(&file, VIDEO, &[(key, off)]).unwrap();
        assert!(
            same.to_bytes().unwrap() == file.to_bytes().unwrap(),
            "{key}"
        );
    }
    // With the frame in one edit, and for the other names of the clip.
    let both = set(
        &file,
        "/slide[1]/media[1]",
        &[("x", "1cm"), ("alt", "Clip"), ("loop", "true")],
    )
    .unwrap();
    assert_eq!(value(&both, VIDEO, "alt").as_deref(), Some("Clip"));
    assert_eq!(value(&both, VIDEO, "loop").as_deref(), Some("true"));
}

#[test]
fn an_automatic_start_leaves_the_other_effects_alone() {
    let boxed = with_shape(&with_video(&[]));
    for triggers in [
        &["click"][..],
        &["afterPrevious", "click"],
        &["withPrevious"],
        &["click", "afterPrevious"],
    ] {
        let file = triggers
            .iter()
            .fold(boxed.clone(), |file, trigger| animate(&file, trigger));
        let started = set(&file, VIDEO, &[("autoPlay", "true"), ("volume", "50")]).unwrap();
        assert_eq!(value(&started, VIDEO, "autoPlay").as_deref(), Some("true"));
        let shape = |file: &File| -> Vec<Option<String>> {
            file.query("animation")
                .unwrap()
                .map(|node| node.unwrap())
                .filter(|node| prop(node, "class").is_none_or(|class| class != "mediacall"))
                .map(|node| prop(&node, "trigger"))
                .collect()
        };
        assert_eq!(shape(&started).len(), triggers.len());
        assert_eq!(shape(&started), shape(&file));
        // The effects of the slide start as before when the clip waits again.
        let waits = set(&started, VIDEO, &[("autoPlay", "false")]).unwrap();
        assert_eq!(value(&waits, VIDEO, "autoPlay"), None);
        assert_eq!(shape(&waits), shape(&file));
        // Removing the clip takes its player along and nothing else.
        let gone = started.remove(VIDEO).unwrap();
        assert!(!timing(&gone).contains("cMediaNode") && !timing(&gone).contains("playFrom"));
        assert_eq!(shape(&gone), shape(&file));
        open_bytes(gone.to_bytes().unwrap()).unwrap();
    }
}

#[test]
fn picture_kind_survives_damaged_playback_trim() {
    for (kind, src, key, side) in [
        ("video", MP4, "trimStart", "st"),
        ("audio", MP3, "trimEnd", "end"),
    ] {
        let file = presentation()
            .add("/slide[1]", media(kind, src, &[(key, "100")]))
            .unwrap()
            .file;
        let bytes = file.to_bytes().unwrap();
        let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let name = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
        let part = package.get_part_mut(&name).unwrap();
        let xml = std::str::from_utf8(part.blob()).unwrap();
        let damaged = xml.replace(&format!(r#"{side}="100""#), &format!(r#"{side}="abc""#));
        assert_ne!(xml, damaged);
        part.set_blob(damaged.into_bytes());
        let file = open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap();
        let path = "/slide[1]/picture[1]";
        assert_eq!(value(&file, path, "mediaType").as_deref(), Some(kind));
        assert_eq!(value(&file, path, "fileSize").as_deref(), Some("70"));
        let selector = format!("picture[mediaType={kind}]");
        let mut matches = file.query(selector.as_str()).unwrap();
        assert!(matches.next().unwrap().is_ok());
        assert!(file.get(&format!("/slide[1]/{kind}[1]")).is_err());
    }
}

#[test]
fn a_powerpoint_clip_keeps_its_click_sequence() {
    let file = data("poi/test-data/slideshow/EmbeddedVideo.pptx");
    assert_eq!(values(&file, VIDEO)[..3], some(["80", "", ""]));
    assert_settled(&file, VIDEO);
    let started = set(&file, VIDEO, &[("autoPlay", "true"), ("loop", "true")]).unwrap();
    assert_eq!(values(&started, VIDEO)[..3], some(["80", "true", "true"]));
    let xml = timing(&started);
    // The command moved with its length; the click on the clip still pauses it.
    assert_eq!(xml.matches("playFrom(0.0)").count(), 1);
    assert!(xml.contains(r#"dur="3166""#) && xml.contains("togglePause"));
    assert!(xml.contains(r#"evt="onBegin""#));
    let gone = file.remove(VIDEO).unwrap();
    assert_eq!(timing(&gone), "");
    assert_eq!(timing(&started.remove(VIDEO).unwrap()), "");
    let audio = data("poi/test-data/slideshow/EmbeddedAudio.pptx");
    let path = "/slide[1]/audio[1]";
    if audio.get(path).is_ok() {
        let quiet = set(&audio, path, &[("volume", "5")]).unwrap();
        assert_eq!(value(&quiet, path, "volume").as_deref(), Some("5"));
    }
}

#[test]
fn a_playback_edit_is_undone_exactly() {
    let file = data("poi/test-data/slideshow/EmbeddedVideo.pptx");
    let mut item = BatchItem::new("set");
    item.path = Some(VIDEO.into());
    item.props = Some(Props::from_wire([
        ("autoPlay", "true"),
        ("trimStart", "100"),
        ("volume", "10"),
    ]));
    let commit = file.batch([&item], BatchMode::Atomic).unwrap();
    assert_eq!(
        value(commit.file(), VIDEO, "trimStart").as_deref(),
        Some("100")
    );
    let back = commit.patch().inverse().apply(commit.file()).unwrap();
    assert!(back.to_bytes().unwrap() == file.to_bytes().unwrap());
}

#[test]
fn refused_settings_are_skipped_by_their_spelling() {
    let file = with_video(&[]);
    for (key, text) in [
        ("volume", "101"),
        ("trimStart", "soon"),
        ("trimEnd", "0:61"),
        ("loop", "twice"),
    ] {
        let error = set(&file, VIDEO, &[(key, text)]).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}");
        assert_eq!(error.property_wire(), Some(key));
    }
    // A clip without the PowerPoint 2010 element has no place for a trim.
    let bytes = file.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let part = package.get_part_mut(&name).unwrap();
    let xml = String::from_utf8(part.blob().to_vec()).unwrap();
    let start = xml
        .find("<p:nvPr>")
        .and_then(|at| xml[at..].find("<p:extLst>").map(|n| at + n))
        .unwrap();
    let end = xml.find("</p:extLst>").unwrap() + "</p:extLst>".len();
    part.set_blob([&xml[..start], &xml[end..]].concat().into_bytes());
    let mut out = Vec::new();
    package.write_to(std::io::Cursor::new(&mut out)).unwrap();
    let old = open_bytes(out).unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some(VIDEO.into());
    item.props = Some(Props::from_wire([("TRIMSTART", "5"), ("volume", "20")]));
    let warn = Options::new().unsupported(Unsupported::Warn);
    let saved = old.apply_with(&item, &warn).unwrap();
    assert_eq!(saved.value().warnings[0].property_wire(), Some("TRIMSTART"));
    assert_eq!(value(saved.file(), VIDEO, "volume").as_deref(), Some("20"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let saved = old.batch_with([&item], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &saved.value()[0] else {
            panic!("the volume is supported");
        };
        assert_eq!(applied.warnings.len(), 1);
    }
}

#[test]
fn a_volume_up_to_one_is_a_fraction_only_when_a_clip_is_added() {
    for (text, added, assigned) in [
        ("0.8", "80", "0.8"),
        ("1", "100", "1"),
        ("0", "0", "0"),
        ("1.5", "1.5", "1.5"),
        ("80", "80", "80"),
    ] {
        let file = with_video(&[("volume", text)]);
        let found = value(&file, VIDEO, "volume");
        assert_eq!(found.as_deref(), Some(added), "add {text}");
        let file = set(&with_video(&[]), VIDEO, &[("volume", text)]).unwrap();
        let found = value(&file, VIDEO, "volume");
        assert_eq!(found.as_deref(), Some(assigned), "set {text}");
    }
}

#[test]
fn each_of_many_clips_reads_its_own_playback() {
    let mut file = presentation();
    for i in 0..6 {
        let volume = ["10", "20", "30"][i % 3];
        let on = ["true", "false"][i % 2];
        let props = [("volume", volume), ("autoPlay", on), ("loop", on)];
        let node = media("video", MP4, &props);
        file = file.add("/slide[1]", node).unwrap().file;
    }
    let nodes: Vec<_> = file.query("video").unwrap().map(Result::unwrap).collect();
    assert_eq!(nodes.len(), 6);
    for (i, node) in nodes.iter().enumerate() {
        let volume = ["10", "20", "30"][i % 3];
        assert_eq!(prop(node, "volume").as_deref(), Some(volume));
        for key in ["autoPlay", "loop"] {
            assert_eq!(prop(node, key).as_deref() == Some("true"), i % 2 == 0);
        }
    }
}

#[test]
fn a_picture_describes_the_poster_and_media_describes_the_clip() {
    let deck = with_video(&[])
        .add("/slide[1]", media("audio", MP3, &[]))
        .unwrap()
        .file;
    for file in [deck.clone(), open_bytes(deck.to_bytes().unwrap()).unwrap()] {
        for (path, kind, content, size) in [
            ("/slide[1]/picture[1]", "video", "image/png", "70"),
            ("/slide[1]/image[2]", "audio", "image/png", "70"),
            (VIDEO, "video", "video/mp4", "24"),
            ("/slide[1]/audio[1]", "audio", "audio/mpeg", "10"),
            ("/slide[1]/media[2]", "audio", "audio/mpeg", "10"),
        ] {
            assert_eq!(
                ["mediaType", "contentType", "fileSize", "relId"]
                    .map(|key| value(&file, path, key)),
                some([kind, content, size, ""]),
                "{path}"
            );
        }
        for query in [
            "picture[mediaType=video]",
            "video[fileSize=24]",
            "audio[contentType='audio/mpeg']",
        ] {
            assert_eq!(
                file.query(query)
                    .unwrap()
                    .collect::<litchi_ops::Result<Vec<_>>>()
                    .unwrap()
                    .len(),
                1,
                "{query}"
            );
        }
    }
}

#[test]
fn powerpoint_video_size_is_the_uncompressed_part_length() {
    let file = data("poi/test-data/slideshow/EmbeddedVideo.pptx");
    assert_eq!(value(&file, VIDEO, "fileSize").as_deref(), Some("101799"));
    assert_eq!(
        value(&file, "/slide[1]/picture[1]", "fileSize").as_deref(),
        Some("65215")
    );
}

#[test]
fn master_pictures_use_the_masters_relationships() {
    let file = data("microsoft-office/powerpoint/powerpoint-master-motion.pptx");
    let picture = "/slidemaster[1]/picture[1]";
    assert_eq!(value(&file, picture, "fileSize").as_deref(), Some("56393"));
}

#[test]
fn a_powerpoint_svg_can_be_the_only_embedded_image() {
    let file = data("microsoft-office/powerpoint/powerpoint-modern-media.pptx");
    let picture = "/slide[5]/picture[1]";
    assert_eq!(
        value(&file, picture, "contentType").as_deref(),
        Some("image/svg+xml")
    );
    assert_eq!(value(&file, picture, "fileSize").as_deref(), Some("418"));
}

#[test]
fn external_media_does_not_borrow_the_posters_type_or_size() {
    let file = data("poi/test-data/slideshow/EmbeddedVideo.pptx");
    let bytes = file.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let slide = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    let links = package.get_part_mut(&slide).unwrap().rels_mut();
    for id in ["rId1", "rId2"] {
        let original = links.remove(id).unwrap();
        links.add_relationship(
            original.reltype().into(),
            "https://example.test/clip.mp4".into(),
            id.into(),
            true,
        );
    }
    let mut out = Vec::new();
    package.write_to(std::io::Cursor::new(&mut out)).unwrap();
    let file = open_bytes(out).unwrap();
    assert_eq!(value(&file, VIDEO, "mediaType").as_deref(), Some("video"));
    assert_eq!(value(&file, VIDEO, "contentType"), None);
    assert_eq!(value(&file, VIDEO, "fileSize"), None);
}

#[test]
fn a_read_only_picture_detail_warns_under_its_original_spelling() {
    let file = with_video(&[]);
    let path = "/slide[1]/picture[1]";
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire([("FiLeSize", "100"), ("alt", "Poster")]));
    let options = Options::new().unsupported(Unsupported::Warn);
    let saved = file.apply_with(&item, &options).unwrap();
    assert_eq!(saved.value().warnings[0].property_wire(), Some("FiLeSize"));
    assert_eq!(value(saved.file(), path, "alt").as_deref(), Some("Poster"));
}

#[test]
fn clip_details_are_read_only_on_all_media_paths() {
    let file = with_video(&[])
        .add("/slide[1]", media("audio", MP3, &[]))
        .unwrap()
        .file;
    for path in [VIDEO, "/slide[1]/audio[1]", "/slide[1]/media[1]"] {
        for key in ["FiLeSize", "contentType", "mediaType"] {
            let error = set(&file, path, &[(key, "1")]).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
            assert_eq!(
                error.message(),
                "the property is not writable by this operation"
            );
        }
    }
}
