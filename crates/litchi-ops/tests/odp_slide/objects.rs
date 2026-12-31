//! Resource identities and member paths on reconstructed slides.
use super::{FIRST, FLAT, check, pictures::PNG, presentations, xml};
use litchi_ops::{BatchMode, ItemResult, Key, NewNode, props};

#[test]
fn shared_pictures_replay_one_payload_in_both_presentations() {
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for deck in presentations(FLAT) {
        let picture = NewNode::wire("picture")
            .prop(Key::wire("src"), PNG)
            .prop(Key::wire("x"), "2cm")
            .prop(Key::wire("width"), "3cm")
            .prop(Key::wire("height"), "4cm")
            .prop(Key::wire("alt"), "Diagram");
        let edit = deck
            .edit(|tx| {
                tx.add(FIRST, picture.clone())?;
                tx.set(
                    "/slide[1]/picture[1]",
                    props! { Key::wire("title") => "First" },
                )?;
                tx.add("/slide[2]", picture)?;
                Ok(())
            })
            .unwrap();
        let dump = edit.file().dump().unwrap();
        let json = serde_json::to_string(dump.items()).unwrap();
        assert_eq!(json.matches(PNG).count(), 1);
        assert_eq!(json.matches("odf:Pictures/image1.png").count(), 1);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = blank.batch(dump.items(), mode).unwrap();
            assert!(
                !result
                    .value()
                    .iter()
                    .any(|v| matches!(v, ItemResult::Failed(_)))
            );
            let deck = result.file();
            check(deck, "/slide[1]/picture[1]", "title", "First");
            for page in 1..=2 {
                let path = format!("/slide[{page}]/picture[1]");
                for (key, value) in [
                    ("x", "2cm"),
                    ("width", "3cm"),
                    ("height", "4cm"),
                    ("alt", "Diagram"),
                ] {
                    check(deck, &path, key, value);
                }
            }
            assert_eq!(xml(deck).matches("Pictures/image1.png").count(), 2);
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(deck)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                blank.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn unreadable_picture_and_link_do_not_hide_the_next_inline_image() {
    let data = PNG.split_once(',').unwrap().1;
    let images = format!(
        r#"<d:frame svg:width="4cm" svg:height="1cm"><d:image xlink:href="https://example.org/link.png" xlink:type="simple"/></d:frame>
        <d:frame svg:width="2cm" svg:height="1cm"><d:image><office:binary-data>AA==</office:binary-data></d:image></d:frame>
        <d:frame svg:width="3cm" svg:height="1cm"><d:image><office:binary-data>{data}</office:binary-data></d:image></d:frame>"#
    );
    let source = FLAT.replace("<p:notes>", &format!("{images}<p:notes>"));
    let dump = litchi_ops::open_bytes(source.into_bytes())
        .unwrap()
        .dump()
        .unwrap();
    let json = serde_json::to_string(dump.items()).unwrap();
    assert!(!json.contains("example.org"));
    assert!(json.contains(PNG));
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.message().contains("pictures"))
            .count(),
        1
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = blank.batch(dump.items(), mode).unwrap();
        check(result.file(), "/slide[1]/picture[1]", "width", "3cm");
    }
}
