//! Two-color linear fills on PowerPoint drawings.
#![cfg(feature = "ppt")]

use litchi_ops::{File, props::wire_entries};

const RECT: &str = "/slide[1]/shape[3]";
const ELLIPSE: &str = "/slide[1]/shape[4]";
const SHADE: &str = "gradient=F01852-041BD3-45";

fn source() -> File {
    litchi_ops::open_bytes(include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt").to_vec())
        .unwrap()
}

fn gradient(file: &File, path: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "gradient")
        .map(|p| p.value().to_string())
}

#[test]
fn a_gradient_keeps_the_other_shape_and_undo_is_exact() {
    let before = source();
    for props in [[SHADE, "opacity=100%"], ["opacity=100%", SHADE]] {
        let commit = before
            .edit(|edit| edit.set(RECT, wire_entries(&props[..])))
            .unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        let after = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            gradient(&after, RECT).as_deref(),
            Some("linear;F01852;041BD3;45")
        );
        assert_eq!(gradient(&after, ELLIPSE), None);
        let same = ["gradient=linear;F01852;041BD3;45"];
        assert!(
            after
                .set(RECT, wire_entries(&same[..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        assert!(
            commit
                .patch()
                .inverse()
                .apply(&after)
                .unwrap()
                .to_bytes()
                .unwrap()
                == before.to_bytes().unwrap()
        );
    }
}

#[test]
fn gradient_batch_preserves_equal_fills_and_refuses_conflicting_paint() {
    let before = source();
    for props in [
        [SHADE, "fill=#BBE0E3"],
        ["fill=#BBE0E3", SHADE],
        [SHADE, SHADE],
    ] {
        assert!(before.set(RECT, wire_entries(&props[..])).is_err());
    }
    let input = before.set(RECT, wire_entries(&[SHADE][..])).unwrap();
    let commit = input
        .edit(|edit| {
            edit.set(RECT, wire_entries(&[SHADE][..]))?;
            edit.set(
                ELLIPSE,
                wire_entries(&["gradient=112233@0%,123456@100%,angle=270deg"][..]),
            )
        })
        .unwrap();
    assert_eq!(
        gradient(commit.file(), RECT).as_deref(),
        Some("linear;F01852;041BD3;45")
    );
    assert_eq!(
        gradient(commit.file(), ELLIPSE).as_deref(),
        Some("linear;112233;123456;270")
    );
}

#[path = "ppt_gradient/transitions.rs"]
mod transitions;

#[path = "ppt_gradient/stops.rs"]
mod stops;
