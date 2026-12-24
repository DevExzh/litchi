//! Opacity, bevel and picture fill of table cells.
use super::picture_fill::{FIRST, SECOND, media, set};
use super::three_d::content;
use super::*;
use litchi_ops::PropValue::Null;
use litchi_ops::{
    BatchItem, Props,
    batch::{Options, Unsupported},
};

const NEXT: &str = "/slide[1]/table[1]/tr[1]/tc[2]";

/// The fixture without a fill in its first two cells.
fn plain(file: &File) -> File {
    [CELL, NEXT].iter().fold(file.clone(), |file, path| {
        file.set(*path, props! { Key::wire("fill") => Null })
            .unwrap()
    })
}

#[test]
fn a_cell_fill_has_an_opacity() {
    for file in owners(&fixture(SHAPES)) {
        let file = plain(&file);
        for (fill, reported) in [
            ("#FF0000", Some("#FF000080")),
            ("accent1", Some("accent1")),
            ("linear;FF0000;0000FF;45", Some("linear;FF0000;0000FF;45")),
        ] {
            let solid = set(&file, CELL, &[("fill", fill)]).unwrap();
            for (key, text) in [("opacity", "0.5"), ("alpha", "50"), ("fill.opacity", "50")] {
                let clear = set(&solid, CELL, &[(key, text)]).unwrap();
                assert_eq!(value(&clear, CELL, "opacity").as_deref(), Some("0.5"));
                assert_eq!(value(&clear, CELL, "fill").as_deref(), reported);
                assert_reapply(&clear.to_bytes().unwrap(), CELL, "opacity");
                assert_reapply(&clear.to_bytes().unwrap(), CELL, "fill");
                let back = clear
                    .set(CELL, props! { Key::wire("opacity") => Null })
                    .unwrap();
                assert_eq!(content(&back), content(&solid));
            }
            let both = set(&file, CELL, &[("opacity", "0.5"), ("fill", fill)]).unwrap();
            assert_eq!(value(&both, CELL, "opacity").as_deref(), Some("0.5"));
        }
        for text in ["1.5", "101", "-1"] {
            let error = set(&file, CELL, &[("opacity", text)]).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue, "{text}");
        }
        let error = set(&file, CELL, &[("opacity", "0.5")]).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("opacity"));
        let error = set(&file, CELL, &[("fill", "80FF0000"), ("opacity", "0.9")]).unwrap_err();
        assert_eq!(error.property_wire(), Some("opacity"));
    }
}

#[test]
fn a_cell_has_a_bevel() {
    for file in owners(&fixture(SHAPES)) {
        for (key, text, reported) in [
            ("bevel", "circle", "circle"),
            ("cell3d", "angle-3-2", "angle-3-2"),
            ("bevel", "softRound-5-5", "softRound-5"),
        ] {
            let set = set(&file, CELL, &[(key, text)]).unwrap();
            assert_eq!(value(&set, CELL, "bevel").as_deref(), Some(reported));
            assert_reapply(&set.to_bytes().unwrap(), CELL, "bevel");
            let back = set
                .set(CELL, props! { Key::wire("bevel") => "none" })
                .unwrap();
            assert_eq!(content(&back), content(&file));
        }
        let both = set(
            &file,
            CELL,
            &[
                ("bevel", "circle"),
                ("fill", "red"),
                ("border.all", "1pt solid 00FF00"),
            ],
        )
        .unwrap();
        let xml = slide_xml(&both);
        assert!(xml.contains(
            r#"</a:lnB><a:cell3D><a:bevel/></a:cell3D><a:solidFill><a:srgbClr val="FF0000"/>"#
        ));
        let error = set(&file, CELL, &[("bevel", "round")]).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
    }
}

#[test]
fn a_cell_picture_shares_its_image_and_leaves_with_it() {
    for file in owners(&fixture(SHAPES)) {
        let file = plain(&file);
        let before = media(&file).len();
        let one = set(&file, CELL, &[("image", FIRST)]).unwrap();
        assert_eq!(value(&one, CELL, "image").as_deref(), Some("true"));
        assert_eq!(value(&one, CELL, "fill"), None);
        assert_reapply(&one.to_bytes().unwrap(), CELL, "image");
        let two = set(&one, NEXT, &[("imagefill", FIRST)]).unwrap();
        assert_eq!(media(&two).len(), before + 1);
        let one = set(&two, NEXT, &[("image", "none")]).unwrap();
        assert_eq!(media(&one).len(), before + 1);
        let other = set(&one, CELL, &[("image", SECOND)]).unwrap();
        assert_eq!(media(&other).len(), before + 1);
        let none = set(&one, CELL, &[("image", "none")]).unwrap();
        assert_eq!(media(&none).len(), before);
        assert_eq!(content(&none), content(&file));
        let reopened = open_bytes(one.to_bytes().unwrap()).unwrap();
        for file in [one, reopened] {
            let filled = set(&file, CELL, &[("fill", "#FF0000")]).unwrap();
            assert_eq!(value(&filled, CELL, "image"), None);
            assert_eq!(media(&filled).len(), before);
            let error = set(&file, CELL, &[("opacity", "0.5")]).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedProperty);
        }
    }
}

#[test]
fn cell_fills_in_a_batch_drop_the_pictures_they_replace() {
    let file = open_bytes(fixture(SHAPES)).unwrap();
    let pictures = set(&file, CELL, &[("image", FIRST)]).unwrap();
    let pictures = open_bytes(pictures.to_bytes().unwrap()).unwrap();
    let items: Vec<BatchItem<'_>> = [(CELL, "red"), (NEXT, "blue")]
        .into_iter()
        .map(|(path, fill)| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([("fill", fill)]));
            item
        })
        .collect();
    let saved = pictures
        .batch(&items, litchi_ops::BatchMode::Atomic)
        .unwrap();
    assert_eq!(media(saved.file()).len(), media(&file).len());
    assert_eq!(
        value(saved.file(), CELL, "fill").as_deref(),
        Some("#FF0000")
    );
}

#[test]
fn refused_cell_keys_are_skipped_by_their_spelling() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    let file = plain(&open_bytes(fixture(SHAPES)).unwrap());
    for (key, text) in [("ALPHA", "0.5"), ("ImageFill", "true")] {
        let mut item = BatchItem::new("set");
        item.path = Some(CELL.into());
        item.props = Some(Props::from_wire([(key, text), ("valign", "bottom")]));
        let saved = file.apply_with(&item, &warn);
        let saved = saved.unwrap_or_else(|e| panic!("{key}: {e}"));
        assert_eq!(saved.value().warnings.len(), 1);
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
        assert_eq!(
            value(saved.file(), CELL, "valign").as_deref(),
            Some("bottom")
        );
        // The same between other edits of the run.
        let mut other = BatchItem::new("set");
        other.path = Some(NEXT.into());
        other.props = Some(Props::from_wire([("fill", "red")]));
        let items = [other.clone(), item, other];
        for mode in [
            litchi_ops::BatchMode::Atomic,
            litchi_ops::BatchMode::BestEffort,
        ] {
            let saved = file.batch_with(&items, &warn.clone().mode(mode)).unwrap();
            assert!(
                saved
                    .value()
                    .iter()
                    .all(|r| matches!(r, litchi_ops::ItemResult::Applied(_)))
            );
            assert_eq!(
                value(saved.file(), CELL, "valign").as_deref(),
                Some("bottom")
            );
        }
    }
}
