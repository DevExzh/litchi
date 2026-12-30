//! Animation effects attached to deleted and relocated text.
use super::{BatchItem, FLAT, exercise, presentations, xml};

fn animated(extra: &str) -> String {
    let first = r#"<a:par><a:par><a:set m:targetElement="one" m:attributeName="visibility" m:to="visible"/></a:par></a:par>"#;
    let second = first.replace("one", "two");
    FLAT.replace("<text:p>Title</text:p>",r#"<text:p xml:id="one">A</text:p><text:p xml:id="two">B</text:p>"#)
        .replace("<p:notes>",&format!(r#"<a:par xmlns:a="urn:oasis:names:tc:opendocument:xmlns:animation:1.0"><a:seq><a:par>{first}{extra}</a:par>{second}</a:seq></a:par><p:notes>"#))
}

const FIRST: &str = "/slide[1]/shape[1]/paragraph[1]";

#[test]
fn deleting_effects_prunes_only_their_empty_ancestors() {
    let mut remove = BatchItem::new("remove");
    remove.path = Some(FIRST.into());
    for file in presentations(&animated("")) {
        let after = exercise(&file, std::slice::from_ref(&remove));
        let raw = xml(&after);
        assert_eq!(raw.matches("<a:par").count(), 3);
        assert!(raw.contains("targetElement=\"two\""));
        let after = exercise(&after, std::slice::from_ref(&remove));
        assert!(!xml(&after).contains("<a:"));
    }
}

#[test]
fn the_sound_of_a_deleted_effect_cannot_hold_its_timing_group_open() {
    let sound = r#"<a:audio xlink:href="Media/effect.wav"/>"#;
    for source in [
        animated(sound),
        animated("").replacen("<a:set", &format!("{sound}<a:set"), 1),
    ] {
        for file in presentations(&source) {
            let mut remove = BatchItem::new("remove");
            remove.path = Some(FIRST.into());
            let after = file.apply(&remove).unwrap();
            assert!(!xml(after.file()).contains("effect.wav"));
            assert!(
                after
                    .value()
                    .warnings
                    .iter()
                    .any(|w| w.message().contains("sound"))
            );
        }
    }
}
