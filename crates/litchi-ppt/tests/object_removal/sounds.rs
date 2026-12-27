use super::{FIRST, Package};
use litchi_ppt::{
    Interaction, InteractionAction, InteractionLinkTarget, InteractionTrigger,
    writer::{Builder, Hyperlink},
};
use std::io::Cursor;

fn sound() -> Vec<u8> {
    let file = include_bytes!("../../../../test-data/poi/test-data/slideshow/sound.ppt");
    let src = Package::from_bytes(file).unwrap();
    src.presentation()
        .unwrap()
        .embedded_sounds()
        .unwrap()
        .unwrap()
        .sounds[0]
        .data
        .to_vec()
}

fn deck(shared: bool, linked: bool) -> Package {
    let mut builder = Builder::new();
    let id = builder.add_embedded_sound("Chirp", sound()).unwrap();
    for i in 0..3 {
        let slide = builder.add_slide().unwrap();
        builder
            .add_textbox(slide, 10, 10, 100, 80, "Click me")
            .unwrap();
        if i == 0 || (i == 1 && shared) {
            let action = if linked {
                let link = builder.add_hyperlink(Hyperlink::url("https://example.org/"));
                builder.hyperlink_interaction(link).unwrap()
            } else {
                Interaction::new(
                    InteractionTrigger::Click,
                    InteractionAction::NoAction,
                    InteractionLinkTarget::Nil,
                )
            };
            builder
                .set_last_shape_interaction(slide, action.with_sound_reference(id))
                .unwrap();
        }
    }
    let mut output = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut builder, &mut output).unwrap();
    Package::from_bytes(output.get_ref()).unwrap()
}

#[test]
fn last_action_releases_sound_with_or_without_a_hyperlink() {
    for (shared, linked) in [(false, false), (false, true), (true, false), (true, true)] {
        let src = deck(shared, linked);
        let original = src.presentation().unwrap();
        let sounds = original.embedded_sounds().unwrap().unwrap();
        let mut edit = src.edit().unwrap();
        edit.remove_slide(FIRST).unwrap();
        let removed = edit.commit().unwrap().into_package();
        let view = removed.presentation().unwrap();
        if shared {
            assert_eq!(view.embedded_sounds().unwrap().as_ref(), Some(&sounds));
            view.validate_interaction_sound_references().unwrap();
            let mut edit = removed.edit().unwrap();
            let shape = view.slide_at(0).unwrap().unwrap().shapes().unwrap()[0].id();
            edit.remove_drawing(FIRST, shape).unwrap();
            let last = edit.commit().unwrap();
            assert!(
                last.package()
                    .presentation()
                    .unwrap()
                    .embedded_sounds()
                    .unwrap()
                    .is_none()
            );
            assert!(
                last.package()
                    .apply(&last.patch().inverse())
                    .unwrap()
                    .package()
                    .to_bytes()
                    .unwrap()
                    == removed.to_bytes().unwrap()
            );
        } else {
            assert!(view.embedded_sounds().unwrap().is_none());
        }
    }
}
