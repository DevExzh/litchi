//! Picture fills of shapes and the image parts they share.
use super::three_d::content;
use super::*;
use litchi_ops::PropValue::Null;
use litchi_ops::{
    BatchItem, Props,
    batch::{Options, Unsupported},
};

pub(super) const FIRST: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
pub(super) const SECOND: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
const OTHER: &str = "/slide[1]/shape[2]";

pub(super) fn media(file: &File) -> Vec<String> {
    let bytes = file.to_bytes().unwrap();
    let archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    archive
        .file_names()
        .map(|name| name.unwrap().into_owned())
        .filter(|name| name.starts_with("ppt/media/"))
        .collect()
}

pub(super) fn set(file: &File, path: &str, props: &[(&str, &str)]) -> litchi_ops::Result<File> {
    let mut assigned = Props::new();
    for (key, text) in props {
        assigned.push(Key::wire(*key), *text);
    }
    file.set(path, assigned)
}

#[test]
fn a_picture_fill_is_shared_and_removed_with_its_last_user() {
    for file in owners(&fixture(SHAPES)) {
        // The picture replaces the fills the shapes have.
        let file = file
            .set(SHAPE, props! { Key::wire("fill") => Null })
            .unwrap()
            .set(OTHER, props! { Key::wire("fill") => Null })
            .unwrap();
        let before = media(&file).len();
        let one = set(&file, SHAPE, &[("image", FIRST)]).unwrap();
        assert_eq!(value(&one, SHAPE, "image").as_deref(), Some("true"));
        assert_eq!(value(&one, SHAPE, "fillRect"), None);
        assert_eq!(media(&one).len(), before + 1);
        assert!(slide_xml(&one).contains("/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"));
        assert_reapply(&one.to_bytes().unwrap(), SHAPE, "image");
        let same = set(&one, SHAPE, &[("image", FIRST)]).unwrap();
        assert!(same.to_bytes().unwrap() == one.to_bytes().unwrap());

        let two = set(&one, OTHER, &[("imageFill", FIRST)]).unwrap();
        assert_eq!(media(&two).len(), before + 1);
        let left = set(&two, SHAPE, &[("image", "none")]).unwrap();
        assert_eq!(media(&left).len(), before + 1);
        let gone = set(&left, OTHER, &[("image", "clear")]).unwrap();
        assert_eq!(media(&gone).len(), before);
        assert_eq!(content(&gone), content(&file));

        let replaced = set(&one, SHAPE, &[("image", SECOND)]).unwrap();
        assert_eq!(media(&replaced).len(), before + 1);
        let removed = one
            .set(SHAPE, props! { Key::wire("image") => Null })
            .unwrap();
        assert_eq!(media(&removed).len(), before);
    }
}

#[test]
fn a_picture_fill_has_a_placement_and_a_source_rectangle() {
    for file in owners(&fixture(SHAPES)) {
        let placed = set(
            &file,
            SHAPE,
            &[
                ("image", FIRST),
                ("fillRect", "10000,0,-5000,0"),
                ("srcRect", "0,25000,0,25000"),
            ],
        )
        .unwrap();
        let xml = slide_xml(&placed);
        assert!(xml.contains(
            r#"<a:srcRect t="25000" b="25000"/><a:stretch><a:fillRect l="10000" r="-5000"/></a:stretch>"#
        ));
        for key in ["fillRect", "srcRect"] {
            assert_reapply(&placed.to_bytes().unwrap(), SHAPE, key);
        }
        assert_eq!(
            value(&placed, SHAPE, "fillRect").as_deref(),
            Some("10000,0,-5000,0")
        );
        let plain = set(&placed, SHAPE, &[("fillRect", "none"), ("srcRect", "none")]).unwrap();
        let direct = set(&file, SHAPE, &[("image", FIRST)]).unwrap();
        assert_eq!(content(&plain), content(&direct));
        let parts = set(&direct, SHAPE, &[("srcRect", "0,25000,0,25000")]).unwrap();
        let parts = set(&parts, SHAPE, &[("fillRect", "10000,0,-5000,0")]).unwrap();
        assert_eq!(content(&parts), content(&placed));
        // Another picture starts without the rectangles of the old one,
        // unless the same edit assigns them.
        let next = set(&placed, SHAPE, &[("image", SECOND)]).unwrap();
        assert_eq!(value(&next, SHAPE, "fillRect"), None);
        for order in [[0, 1], [1, 0]] {
            let props = [("image", SECOND), ("fillRect", "10000,0,-5000,0")];
            let next = set(&placed, SHAPE, &order.map(|i| props[i])).unwrap();
            assert_eq!(
                value(&next, SHAPE, "fillRect").as_deref(),
                Some("10000,0,-5000,0")
            );
        }
        for key in ["fillRect", "srcRect"] {
            let error = set(&file, SHAPE, &[(key, "1,2,3,4")]).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(key));
            let error = set(&placed, SHAPE, &[(key, "1,2,3")]).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
        }
    }
}

#[test]
fn a_fill_replaces_a_picture_and_its_image() {
    for file in owners(&fixture(SHAPES)) {
        let before = media(&file).len();
        let picture = set(&file, SHAPE, &[("image", FIRST)]).unwrap();
        // Reopened files are edited from their source.
        for picture in [
            picture.clone(),
            open_bytes(picture.to_bytes().unwrap()).unwrap(),
        ] {
            for (key, text) in [
                ("fill", "#FF0000"),
                ("fill", "none"),
                ("gradient", "linear;FF0000;0000FF;45"),
                ("pattern", "pct20:FF0000:0000FF"),
            ] {
                let painted = set(&picture, SHAPE, &[(key, text)]).unwrap();
                assert_eq!(value(&painted, SHAPE, "image"), None, "{key}={text}");
                assert_eq!(media(&painted).len(), before);
                let back = set(&painted, SHAPE, &[("image", FIRST)]).unwrap();
                assert_eq!(content(&back), content(&picture));
            }
        }
        for paint in [
            ("fill", "red"),
            ("gradient", "FF0000-0000FF"),
            ("pattern", "pct20"),
        ] {
            for props in [[("image", FIRST), paint], [paint, ("image", FIRST)]] {
                let error = set(&file, SHAPE, &props).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some("image"));
            }
        }
    }
}

#[test]
fn a_picture_fill_with_extensions_is_replaced_whole() {
    let blip = r#"<a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId1"><a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"/></a:extLst></a:blip><a:srcRect/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>"#;
    let file = open_bytes(fixture(SHAPES)).unwrap();
    let painted = set(&file, SHAPE, &[("fill", "#123456")]).unwrap();
    let bytes = edit_part(&painted.to_bytes().unwrap(), SLIDE, |xml| {
        replace(
            xml,
            r#"<a:solidFill><a:srgbClr val="123456"/></a:solidFill>"#,
            blip,
        )
    });
    let tiled = open_bytes(bytes).unwrap();
    let error = set(&tiled, SHAPE, &[("fillRect", "1,2,3,4")]).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("fillRect"));
    let next = set(&tiled, SHAPE, &[("image", FIRST)]).unwrap();
    assert!(!slide_xml(&next).contains("<a:tile"));
    let error = set(&file, SHAPE, &[("image", "true")]).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    let error = set(&file, SHAPE, &[("image", "data:image/png;base64,AAAA")]).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn picture_fills_in_a_batch_keep_one_image_and_undo_exactly() {
    for file in owners(&fixture(SHAPES)) {
        let before = media(&file).len();
        let items: Vec<BatchItem<'_>> = [(SHAPE, FIRST), (OTHER, SECOND), (SHAPE, SECOND)]
            .into_iter()
            .map(|(path, image)| {
                let mut item = BatchItem::new("set");
                item.path = Some(path.into());
                item.props = Some(Props::from_wire([("image", image)]));
                item
            })
            .collect();
        let saved = file.batch(&items, litchi_ops::BatchMode::Atomic).unwrap();
        assert_eq!(media(saved.file()).len(), before + 1);
        let commit = file
            .edit(|edit| {
                edit.set(SHAPE, props! { Key::wire("image") => FIRST })?;
                edit.set(OTHER, props! { Key::wire("image") => SECOND })
            })
            .unwrap();
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    }
}

#[test]
fn a_new_shape_takes_a_picture_fill() {
    for file in owners(&fixture(SHAPES)) {
        let node = NewNode::wire("shape")
            .prop(Key::wire("width"), "2in")
            .prop(Key::wire("height"), "1in")
            .prop(Key::wire("image"), FIRST)
            .prop(Key::wire("srcRect"), "0,25000,0,25000");
        let added = file.add("/slide[1]", node).unwrap();
        let path = added.path.to_string();
        assert_eq!(value(&added.file, &path, "image").as_deref(), Some("true"));
        assert_eq!(media(&added.file).len(), media(&file).len() + 1);
    }
}

#[test]
fn refused_picture_keys_are_skipped_by_their_spelling() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    let file = open_bytes(fixture(SHAPES)).unwrap();
    for (key, text) in [
        ("FillRect", "1,2,3,4"),
        ("srcrect", "1,2,3,4"),
        ("IMAGE", "true"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(SHAPE.into());
        item.props = Some(Props::from_wire([(key, text), ("shadow", "true")]));
        let saved = file.apply_with(&item, &warn).unwrap();
        assert_eq!(saved.value().warnings.len(), 1);
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
        assert!(value(saved.file(), SHAPE, "shadow").is_some());
    }
}

#[test]
fn a_dump_warns_about_the_picture_it_leaves_out() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    let warnings = |file: &File| {
        let dump = file.dump().unwrap();
        let items = format!("{:?}", dump.items());
        assert!(!items.contains("srcRect") && !items.contains("fillRect"));
        let paint = |w: &&litchi_ops::Error| w.message().contains("shape paint");
        dump.warnings().iter().filter(paint).count()
    };
    let plain = set(&file, SHAPE, &[("fill", "none")]).unwrap();
    let picture = [("image", FIRST), ("srcRect", "0,25000,0,25000")];
    let filled = set(&file, SHAPE, &picture).unwrap();
    assert_eq!(warnings(&filled), warnings(&plain) + 1);
}

#[test]
fn a_removed_picture_is_not_placed_as_well() {
    for file in owners(&fixture(SHAPES)) {
        let file = set(&file, SHAPE, &[("image", FIRST)]).unwrap();
        for part in ["fillRect", "srcRect"] {
            for (props, named) in [
                ([("image", "none"), (part, "9,0,0,0")], part),
                ([(part, "9,0,0,0"), ("image", "none")], "image"),
            ] {
                let error = set(&file, SHAPE, &props).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some(named));
            }
            set(&file, SHAPE, &[("image", "none"), (part, "none")]).unwrap();
        }
    }
}
