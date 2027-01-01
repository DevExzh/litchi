//! Slide settings on shared and private drawing-page styles.
#![cfg(feature = "odp")]

#[path = "odp_slide/comment_limits.rs"]
mod comment_limits;
#[path = "odp_slide/comments.rs"]
mod comments;
#[path = "odp_slide/connectors.rs"]
mod connectors;
#[path = "odp_slide/content.rs"]
mod content;
#[path = "odp_slide/fills.rs"]
mod fills;
#[path = "odp_slide/layouts.rs"]
mod layouts;
#[path = "odp_slide/links.rs"]
mod links;
#[path = "odp_slide/losses.rs"]
mod losses;
#[path = "odp_slide/note_groups.rs"]
mod note_groups;
#[path = "odp_slide/objects.rs"]
mod objects;
#[path = "odp_slide/outline.rs"]
mod outline;
#[path = "odp_slide/paint.rs"]
mod paint;
#[path = "odp_slide/pictures.rs"]
mod pictures;
#[path = "odp_slide/placement.rs"]
mod placement;
#[path = "odp_slide/powerpoint.rs"]
mod powerpoint;
#[path = "odp_slide/removal.rs"]
mod removal;
#[path = "odp_slide/reporting.rs"]
mod reporting;
#[path = "odp_slide/sequence.rs"]
mod sequence;
#[path = "odp_slide/structure.rs"]
mod structure;
#[path = "odp_slide/warnings.rs"]
mod warnings;

use litchi_odf_common::flat::{Limits, Parts};
use litchi_ops::{File, Key, NewNode, props};

const FIRST: &str = "/slide[1]";
const SECOND: &str = "/slide[2]";
const FLAT: &str = r##"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
 xmlns:xlink="http://www.w3.org/1999/xlink"
 xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0"
 xmlns:m="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0"
 xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"
 office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">
 <office:automatic-styles>
 <style:style style:name="dp" style:family="drawing-page"><style:drawing-page-properties d:fill="solid" d:fill-color="#abcdef" p:visibility="visible"/></style:style>
 </office:automatic-styles>
 <office:body><office:presentation>
 <d:page d:name="One" d:style-name="dp" d:master-page-name="Default" p:presentation-page-layout-name="Layout">
 <d:frame p:class="title"><d:text-box><text:p>Title</text:p></d:text-box></d:frame>
 <d:g><d:rect><text:p>Body</text:p></d:rect></d:g>
 <p:notes><d:frame p:class="notes"><d:text-box><text:p>Speak</text:p></d:text-box></d:frame></p:notes>
 </d:page>
 <d:page d:name="Two" d:style-name="dp" d:master-page-name="Default"/>
 </office:presentation></office:body></office:document>"##;

fn presentations(xml: &str) -> [File; 2] {
    let limits = Limits::default();
    let zip = Parts::split(xml.as_bytes(), &limits)
        .unwrap()
        .to_bytes(&limits)
        .unwrap();
    [zip, xml.as_bytes().to_vec()].map(|bytes| litchi_ops::open_bytes(bytes).unwrap())
}

fn check(file: &File, path: &str, key: &str, expected: &str) {
    let value = file
        .get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string());
    assert_eq!(value.as_deref(), Some(expected), "{path} {key}");
}

fn xml(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    if bytes.starts_with(b"PK") {
        litchi_odp::Package::from_bytes(&bytes)
            .unwrap()
            .presentation()
            .unwrap()
            .content_xml()
            .to_owned()
    } else {
        String::from_utf8(bytes).unwrap()
    }
}

#[test]
fn slide_edits_preserve_the_other_owner_and_reuse_the_copy() {
    for file in presentations(FLAT) {
        for (key, want) in [
            ("title", "Title"),
            ("text", "Title\nBody"),
            ("layout", "Layout"),
            ("notes", "Speak"),
        ] {
            check(&file, FIRST, key, want);
        }
        let edit = file.edit(|tx| {
            tx.set(FIRST, props!{ Key::wire("hidden") => true, Key::wire("advanceTime") => 3250, Key::wire("advanceClick") => false, Key::wire("transition") => "fade", Key::wire("background") => "ff7733" })?;
            Ok(())
        }).unwrap();
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
        let edited = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        check(&edited, SECOND, "hidden", "false");
        check(&edited, SECOND, "background", "#ABCDEF");
        for (key, want) in [
            ("hidden", "true"),
            ("advanceClick", "false"),
            ("advanceTime", "3250"),
            ("transition", "fade"),
            ("background", "#FF7733"),
        ] {
            check(&edited, FIRST, key, want);
            let same = edited.set(FIRST, props! {Key::wire(key) => want}).unwrap();
            assert!(
                same.to_bytes().unwrap() == edited.to_bytes().unwrap(),
                "{key}"
            );
        }
        assert!(xml(&edited).contains(r#"m:type="fade""#));
        let cleared = edited.set(FIRST, props!{Key::wire("background")=>"none",Key::wire("transition")=>"none",Key::wire("advanceClick")=>true}).unwrap();
        check(&cleared, FIRST, "advanceTime", "0");
        check(&cleared, FIRST, "background", "none");
        check(&cleared, FIRST, "transition", "none");
        assert_eq!(
            xml(&cleared)
                .matches("style:drawing-page-properties")
                .count(),
            2
        );
        let added = cleared
            .add("/", NewNode::wire("slide").prop(Key::wire("hidden"), false))
            .unwrap();
        assert_eq!(added.file.query("slide").unwrap().count(), 3);
    }
}

#[test]
fn slide_timing_uses_both_keys_and_independent_slides_commit_together() {
    for file in presentations(FLAT) {
        for props in [
            props! {Key::wire("advanceClick")=>true, Key::wire("advanceTime")=>300},
            props! {Key::wire("advanceTime")=>300, Key::wire("advanceClick")=>true},
            props! {Key::wire("hidden")=>true, Key::wire("HIDDEN")=>false},
        ] {
            assert!(file.set(FIRST, props).is_err());
        }
        let batch = file
            .edit(|tx| {
                tx.set(
                    FIRST,
                    props! {Key::wire("advanceClick")=>false,Key::wire("advanceTime")=>1234},
                )?;
                tx.set(
                    SECOND,
                    props! {Key::wire("advanceTime")=>4321,Key::wire("advanceClick")=>false},
                )?;
                Ok(())
            })
            .unwrap();
        assert_eq!(batch.diagnostics().commits(), 1);
        check(batch.file(), FIRST, "advanceTime", "1234");
        check(batch.file(), SECOND, "advanceTime", "4321");
        let changed = batch
            .file()
            .edit(|tx| {
                tx.set(SECOND, props! {Key::wire("advanceClick")=>true})?;
                tx.set(SECOND, props! {Key::wire("advanceTime")=>4321})?;
                Ok(())
            })
            .unwrap();
        check(changed.file(), SECOND, "advanceTime", "4321");
    }
}

#[test]
fn picture_metadata_and_clicks_are_independent_of_the_image_source() {
    let picture = r#"<d:frame d:name="Image" svg:width="2cm" svg:height="2cm"><d:image xlink:href="Pictures/one.png"/><svg:desc>Old</svg:desc></d:frame>"#;
    let data = FLAT.replace("<p:notes>", &format!("{picture}<p:notes>"));
    let path = "/slide[1]/picture[1]";
    for file in presentations(&data) {
        let edit = file.edit(|tx| {
            tx.set(path, props!{Key::wire("alt")=>"A & B", Key::wire("name")=>"Logo", Key::wire("opacity")=>0.65, Key::wire("link")=>"slide[2]"})?;
            tx.set("/slide[1]/shape[1]",props!{Key::wire("link")=>"https://example.org/"})?;
            Ok(())
        }).unwrap();
        assert_eq!(edit.diagnostics().commits(), 1);
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
        let edited = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        for (key, want) in [
            ("name", "Logo"),
            ("alt", "A & B"),
            ("opacity", "0.65"),
            ("link", "slide[2]"),
        ] {
            check(&edited, path, key, want);
            let same = edited.set(path, props! {Key::wire(key)=>want}).unwrap();
            assert!(
                same.to_bytes().unwrap() == edited.to_bytes().unwrap(),
                "{key}"
            );
        }
        check(&edited, path, "source", "Pictures/one.png");
        check(
            &edited,
            "/slide[1]/shape[1]",
            "link",
            "https://example.org/",
        );
        let source = xml(&edited);
        assert!(source.contains("<svg:desc>A &amp; B</svg:desc>"));
        assert!(source.contains(r#"d:image-opacity="65%""#));
        assert!(
            edited
                .set(
                    path,
                    props! {Key::wire("name")=>"Invalid", Key::wire("link")=>"file:bad"}
                )
                .is_err()
        );
        let cleared = edited
            .set(path, props! {Key::wire("link")=>"none"})
            .unwrap();
        assert!(!xml(&cleared).contains("#Two"));
        check(&cleared, path, "source", "Pictures/one.png");
    }
}

#[test]
fn blank_slide_names_and_agreeing_font_keys_are_accepted() {
    let source = FLAT.replace(r#"p:class="title""#, "");
    let target = "/slide[1]/shape[1]";
    for file in presentations(&source) {
        let added = file
            .add("/", NewNode::wire("slide").prop(Key::wire("name"), ""))
            .unwrap()
            .file;
        check(&added, "/slide[3]", "name", "");
        check(&added, "/slide[3]", "background", "#ABCDEF");
        for reverse in [false, true] {
            let fonts = |other: &'static str| {
                if reverse {
                    props! {Key::wire("font.latin")=>other,Key::wire("font")=>"Courier"}
                } else {
                    props! {Key::wire("font")=>"Courier",Key::wire("font.latin")=>other}
                }
            };
            let edited = file.set(target, fonts("Courier")).unwrap();
            for key in ["font", "font.ea", "font.cs"] {
                check(&edited, target, key, "Courier");
            }
            let same = edited.set(target, fonts("Courier")).unwrap();
            assert_eq!(same.to_bytes().unwrap(), edited.to_bytes().unwrap());
            assert!(edited.set(target, fonts("Arial")).is_err());
        }
    }
}

#[test]
fn background_replaces_transparency_and_visibility_and_clears_lone_colours() {
    let original = r##"d:fill="solid" d:fill-color="#abcdef""##;
    for attrs in [
        format!(r#"{original} d:opacity="30%""#),
        format!(r#"{original} d:opacity-name="faded""#),
        format!(r#"{original} p:background-visible="true""#),
        r##"d:fill-color="#00ff00""##.into(),
    ] {
        for file in presentations(&FLAT.replace(original, &attrs)) {
            for (input, expected) in [("ABCDEF", "#ABCDEF"), ("none", "none")] {
                let edited = file
                    .set(FIRST, props! {Key::wire("background")=>input})
                    .unwrap();
                let data = xml(&edited);
                let copy = data
                    .rsplit_once("<style:drawing-page-properties ")
                    .unwrap()
                    .1
                    .split_once("/>")
                    .unwrap()
                    .0;
                assert!(!copy.contains("d:opacity"));
                assert_eq!(
                    copy.contains(r#"p:background-visible="false""#),
                    input != "none"
                );
                assert_eq!(copy.contains("d:fill-color"), input != "none");
                assert!(data.contains(&attrs));
                check(&edited, FIRST, "background", expected);
                let same = edited
                    .set(FIRST, props! {Key::wire("background")=>expected})
                    .unwrap();
                assert_eq!(edited.to_bytes().unwrap(), same.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn directional_transitions_report_the_preset_and_keep_the_direction() {
    for file in presentations(FLAT) {
        for (name, subtype, reverse) in [
            ("push-right", "fromRight", false),
            ("push-up", "fromBottom", false),
            ("cover-up", "fromBottom", false),
            ("cover-ld", "fromTopRight", false),
            ("wipe-up", "topToBottom", true),
            ("split", "horizontal", false),
            ("split-v-in", "vertical", true),
        ] {
            let edited = file
                .set(FIRST, props! {Key::wire("transition")=>name})
                .unwrap();
            let source = xml(&edited);
            assert!(source.contains(&format!(r#"m:subtype="{subtype}""#)));
            assert_eq!(source.contains(r#"m:direction="reverse""#), reverse);
            let preset = name.split('-').next().unwrap();
            check(&edited, FIRST, "transition", preset);
            let same = edited
                .set(FIRST, props! {Key::wire("transition")=>preset})
                .unwrap();
            assert_eq!(edited.to_bytes().unwrap(), same.to_bytes().unwrap());
        }
        for wrong in ["unknown", "push-in", "split-in-out"] {
            let error = file
                .set(FIRST, props! {Key::wire("transition")=>wrong})
                .unwrap_err();
            assert_eq!(error.property_wire(), Some("transition"));
            assert!(error.to_string().contains("push-right"));
        }
    }
}

#[test]
fn transition_type_alone_does_not_establish_equality() {
    for (stored, reported, replacement) in [
        (
            r#"m:type="slideWipe" m:subtype="fromRight" m:direction="reverse""#,
            Some("pull"),
            "cover",
        ),
        (
            r#"m:type="pushWipe" m:subtype="combHorizontal""#,
            Some("comb"),
            "push",
        ),
        (
            r#"m:type="pushWipe" m:subtype="combVertical""#,
            Some("comb"),
            "push",
        ),
        (r#"m:type="fade" m:subtype="fadeOverColor""#, None, "fade"),
    ] {
        for file in presentations(&FLAT.replace(r#"p:visibility="visible""#, stored)) {
            if let Some(name) = reported {
                check(&file, FIRST, "transition", name);
                let same = file
                    .set(FIRST, props! {Key::wire("transition")=>name})
                    .unwrap();
                assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
            } else {
                assert!(
                    !file
                        .get(FIRST)
                        .unwrap()
                        .view()
                        .format()
                        .unwrap()
                        .any(|p| p.key() == "transition")
                );
            }
            let edited = file
                .set(FIRST, props! {Key::wire("transition")=>replacement})
                .unwrap();
            check(&edited, FIRST, "transition", replacement);
            assert_ne!(xml(&edited), xml(&file));
            if let Some(name) = reported {
                check(&edited, SECOND, "transition", name);
            }
        }
    }
}

#[test]
fn drawing_and_slide_refusals_identify_the_responsible_batch_item() {
    let source = FLAT.replace(
        "<d:g>",
        r#"<d:rect/><d:frame><d:image xlink:type="simple" xlink:href="logo.png"/></d:frame><d:g>"#,
    );
    for file in presentations(&source) {
        for (target, key, value) in [
            ("/slide[1]/picture[1]", "alt", " x "),
            ("/slide[1]/shape[2]", "link", "https://example.org/"),
            (SECOND, "name", "One"),
            (SECOND, "name", "Pending"),
        ] {
            let error = file
                .edit(|tx| {
                    tx.set(FIRST, props! {Key::wire("hidden")=>true})?;
                    tx.set(SECOND, props! {Key::wire("background")=>"112233"})?;
                    if value == "Pending" {
                        tx.set(FIRST, props! {Key::wire("name")=>"Pending"})?;
                    }
                    tx.set(target, props! {Key::wire(key)=>value})
                })
                .unwrap_err();
            assert_eq!(
                error.item(),
                Some(if value == "Pending" { 3 } else { 2 }),
                "{error}"
            );
            check(&file, FIRST, "hidden", "false");
        }
        let slide = file
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("name"), "First")
                    .prop(Key::wire("name"), "Last"),
            )
            .unwrap();
        check(&slide.file, "/slide[3]", "name", "Last");
    }
}

#[test]
fn picture_alt_can_supply_its_own_svg_namespace() {
    let xml = FLAT
        .replace(
            r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
            "",
        )
        .replace(
            "<p:notes>",
            r#"<d:frame><d:image xlink:href="Pictures/test.png"/></d:frame><p:notes>"#,
        );
    let path = "/slide[1]/picture[1]";
    for file in presentations(&xml) {
        let changed = file.set(path, props! {Key::wire("alt")=>"Logo"}).unwrap();
        let saved = litchi_ops::open_bytes(changed.to_bytes().unwrap()).unwrap();
        check(&saved, path, "alt", "Logo");
        let again = saved.set(path, props! {Key::wire("alt")=>"Logo"}).unwrap();
        assert!(again.to_bytes().unwrap() == saved.to_bytes().unwrap());
    }
}

#[test]
fn setting_the_projected_fill_keeps_the_original_colour_spelling() {
    let path = "/slide[1]/shape[1]";
    for mode in [r#"d:fill="solid""#, ""] {
        let xml = FLAT.replace(r#"p:class="title""#,r#"d:style-name="G""#)
            .replace("</office:automatic-styles>",&format!(r##"<style:style style:name="G" style:family="graphic"><style:graphic-properties {mode} d:fill-color="#ffffff"/></style:style></office:automatic-styles>"##));
        for file in presentations(&xml) {
            check(&file, path, "fill", "#FFFFFF");
            let same = file
                .set(path, props! {Key::wire("fill")=>"#FFFFFF"})
                .unwrap();
            assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
            let result = file
                .edit(|tx| {
                    tx.set(path, props! {Key::wire("fill")=>"0000FF"})?;
                    tx.set(path, props! {Key::wire("fill")=>"#FFFFFF"})
                })
                .unwrap();
            check(result.file(), path, "fill", "#FFFFFF");
        }
    }
}

#[test]
fn comment_attribute_fallbacks_resolve_the_office_namespace() {
    let alias = r#"<c:annotation xmlns:c="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:office="urn:private" office:author="private" c:author="Jane" c:create-date="2026-03-12T01:00:00Z" office:create-date="other"><text:p>Body</text:p></c:annotation>"#;
    for file in presentations(&FLAT.replace("</d:page>", &format!("{alias}</d:page>"))) {
        check(&file, "/slide[1]/comment[1]", "author", "Jane");
        check(
            &file,
            "/slide[1]/comment[1]",
            "date",
            "2026-03-12T01:00:00Z",
        );
    }
}

#[test]
fn speaker_notes_creation_replacement_and_undo() {
    use litchi_ops::{Key, NewNode, props};
    let path = "/slide[2]/notes";
    for file in presentations(FLAT) {
        let edit = file
            .edit(|tx| {
                tx.add(
                    SECOND,
                    NewNode::wire("notes")
                        .prop(Key::wire("text"), "First\nSecond")
                        .prop(Key::wire("direction"), "rtl")
                        .prop(Key::wire("lang"), "ar-EG"),
                )?;
                tx.set(path, props! {Key::wire("lang")=>"ar-EG"})?;
                Ok(())
            })
            .unwrap();
        let saved = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        check(&saved, path, "direction", "rtl");
        check(&saved, path, "lang", "ar-EG");
        check(&saved, path, "text", "First\nSecond");
        check(&saved, "/slide[1]/notes", "text", "Speak");
        let changed=saved.set(path,props!{Key::wire("text")=>"Third",Key::wire("lang")=>"fr-FR",Key::wire("direction")=>"ltr"}).unwrap();
        check(&changed, path, "direction", "ltr");
        check(&changed, path, "lang", "fr-FR");
        check(&changed, path, "text", "Third");
        let same = changed
            .set(
                path,
                props! {Key::wire("lang")=>"fr-FR",Key::wire("direction")=>"ltr"},
            )
            .unwrap();
        assert!(same.to_bytes().unwrap() == changed.to_bytes().unwrap());
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
    }
}

#[test]
fn comment_updates_keep_the_other_comment_and_restore_the_source() {
    for file in presentations(FLAT) {
        let first = "/slide[1]/comment[1]";
        let edit = file
            .edit(|tx| {
                for text in ["One", "Two"] {
                    tx.add(
                        FIRST,
                        NewNode::wire("comment")
                            .prop(Key::wire("text"), text)
                            .prop(Key::wire("author"), "Lee Chen"),
                    )?;
                }
                tx.set(
                    first,
                    props! {
                        Key::wire("author") => "Dana", Key::wire("text") => "Edited",
                        Key::wire("initials") => "D", Key::wire("date") => "2026-12-25T12:00:00Z",
                        Key::wire("x") => "1cm", Key::wire("y") => "2cm"
                    },
                )?;
                Ok(())
            })
            .unwrap();
        let saved = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
        for (key, want) in [
            ("text", "Edited"),
            ("author", "Dana"),
            ("initials", "D"),
            ("date", "2026-12-25T12:00:00Z"),
            ("x", "1cm"),
            ("y", "2cm"),
        ] {
            check(&saved, first, key, want);
            assert!(
                saved
                    .set(first, props! {Key::wire(key)=>want})
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == saved.to_bytes().unwrap()
            );
        }
        assert_eq!(
            saved
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .filter(|e| e.to_string().contains("comments on /slide[1]"))
                .count(),
            0
        );
        check(&saved, "/slide[1]/comment[2]", "text", "Two");
        check(&saved, "/slide[1]/comment[2]", "initials", "LC");
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
    }
}

#[test]
fn new_slide_accepts_layout_content_and_notes() {
    for file in presentations(FLAT) {
        let added = file
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("title"), "New title")
                    .prop(Key::wire("layout"), "Layout")
                    .prop(Key::wire("text"), "A & B")
                    .prop(Key::wire("notes"), "Read aloud")
                    .prop(Key::wire("background"), "123456"),
            )
            .unwrap();
        let saved = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
        for (key, value) in [
            ("layout", "Layout"),
            ("title", "New title"),
            ("text", "New title\nA & B"),
            ("notes", "Read aloud"),
            ("background", "#123456"),
        ] {
            check(&saved, "/slide[3]", key, value);
        }
        check(&saved, FIRST, "title", "Title");
    }
}

#[test]
fn notes_never_target_other_placeholders() {
    for class in ["footer", "header", "date-time", "page-number", "title"] {
        for file in presentations(&FLAT.replace("class=\"notes\"", &format!("class=\"{class}\""))) {
            assert!(file.get("/slide[1]/notes").is_err());
            let added = file
                .add(
                    FIRST,
                    NewNode::wire("notes").prop(Key::wire("text"), "New notes"),
                )
                .unwrap();
            check(&added.file, "/slide[1]/notes", "text", "New notes");
            assert!(xml(&added.file).contains("<text:p>Speak</text:p>"));
        }
    }
}

#[test]
fn formatting_empty_notes_materializes_a_paragraph() {
    for empty in ["<d:text-box/>", "<d:text-box></d:text-box>"] {
        for file in
            presentations(&FLAT.replace("<d:text-box><text:p>Speak</text:p></d:text-box>", empty))
        {
            let path = "/slide[1]/notes";
            for result in [
                file.set(
                    path,
                    props! {Key::wire("lang")=>"de-DE",Key::wire("direction")=>"rtl"},
                )
                .unwrap(),
                file.add(
                    FIRST,
                    NewNode::wire("notes")
                        .prop(Key::wire("direction"), "rtl")
                        .prop(Key::wire("lang"), "de-DE"),
                )
                .unwrap()
                .file,
            ] {
                check(&result, path, "lang", "de-DE");
                check(&result, path, "direction", "rtl");
                assert!(
                    result
                        .set(path, props! {Key::wire("lang")=>"de-DE"})
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == result.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn impress_comments_keep_namespace_and_position_on_edit_and_append() {
    let comment = r#"<o:annotation xmlns:o="http://openoffice.org/2009/office" svg:x="1cm" svg:y="2cm"><dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">Ann</dc:creator><text:p>First</text:p></o:annotation>"#;
    for file in presentations(&FLAT.replace("</d:page>", &format!("{comment}</d:page>"))) {
        let path = "/slide[1]/comment[1]";
        check(&file, path, "text", "First");
        let edited = file
            .set(path, props! {Key::wire("text")=>"Edited"})
            .unwrap();
        check(&edited, path, "author", "Ann");
        check(&edited, path, "x", "1cm");
        let added = edited
            .add(
                FIRST,
                NewNode::wire("comment")
                    .prop(Key::wire("text"), "Next")
                    .prop(Key::wire("author"), "Joe"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/slide[1]/comment[2]");
        check(&added.file, path, "text", "Edited");
        assert!(xml(&added.file).contains("http://openoffice.org/2009/office"));
        assert!(!xml(&added.file).contains("<office:annotation"));
    }
}

#[test]
fn slide_layout_and_titles_work_without_a_root_binding() {
    let source=FLAT.replace(" xmlns:p=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\"","")
        .replace("<d:page d:name=\"One\"",r#"<d:page xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" d:name="One""#);
    for file in presentations(&source) {
        let added = file
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("layout"), "Layout")
                    .prop(Key::wire("name"), "Doc"),
            )
            .unwrap();
        check(&added.file, "/slide[3]", "layout", "Layout");
        let added = file
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("TiTle"), "New")
                    .prop(Key::wire("notes"), "Speaker"),
            )
            .unwrap();
        check(&added.file, "/slide[3]", "title", "New");
        check(&added.file, "/slide[3]", "notes", "Speaker");
    }
}

#[test]
fn new_frames_reference_presentation_styles() {
    for file in presentations(FLAT) {
        let added = file
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("title"), "Header")
                    .prop(Key::wire("text"), "Body")
                    .prop(Key::wire("notes"), "Note"),
            )
            .unwrap();
        let saved = xml(&added.file);
        let page = saved.rsplit_once("<d:page ").unwrap().1;
        assert_eq!(page.matches("p:style-name=").count(), 3, "{page}");
        assert!(saved.contains("style:family=\"presentation\""));
    }
}

#[test]
fn slide_insertion_uses_the_selected_master_styles() {
    let source=FLAT.replace("<office:automatic-styles>",r#"<office:styles>
    <style:style style:name="Special" style:family="presentation"/>
    <style:style style:name="Default-outline1" style:family="presentation"/>
    <style:style style:name="Default-notes" style:family="presentation"/>
    </office:styles><office:automatic-styles>"#).replace("<office:body>",r#"<office:master-styles><style:master-page style:name="Default"><d:frame p:class="title" p:style-name="Special"/></style:master-page></office:master-styles><office:body>"#);
    for file in presentations(&source) {
        let added = file
            .add(
                "/",
                NewNode::wire("slide")
                    .prop(Key::wire("title"), "New")
                    .prop(Key::wire("text"), "Text")
                    .prop(Key::wire("notes"), "Note"),
            )
            .unwrap();
        let saved = xml(&added.file);
        let page = saved.rsplit_once("<d:page ").unwrap().1;
        for style in ["Special", "Default-outline1", "Default-notes"] {
            assert!(
                page.contains(&format!("p:style-name=\"{style}\"")),
                "{page}"
            );
        }
    }
}

#[test]
fn writing_to_an_older_notes_frame_activates_its_role() {
    let raw = FLAT.replace(
        r#"p:class="notes""#,
        r#"p:class="notes" p:placeholder="true""#,
    );
    for file in presentations(&raw) {
        let added = file
            .add(
                FIRST,
                NewNode::wire("notes").prop(Key::wire("text"), "Now visible"),
            )
            .unwrap();
        let saved = xml(&added.file);
        let notes = saved
            .split_once("<p:notes>")
            .unwrap()
            .1
            .split_once("</p:notes>")
            .unwrap()
            .0;
        assert!(
            notes.contains("p:style-name=") && notes.contains(r#"p:placeholder="false""#),
            "{notes}"
        );
    }
}

#[test]
fn older_graphic_notes_style_does_not_hide_the_notes_role() {
    let raw=FLAT.replace(r#"p:class="notes""#,r#"d:style-name="gr1" p:class="notes""#)
      .replace("</office:automatic-styles>",r#"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties d:fill="none"/></style:style></office:automatic-styles>"#);
    for file in presentations(&raw) {
        let edited = file
            .set("/slide[1]/notes", props! {Key::wire("text")=>"Talk"})
            .unwrap();
        let saved = xml(&edited);
        let notes = saved
            .split_once("<p:notes>")
            .unwrap()
            .1
            .split_once("</p:notes>")
            .unwrap()
            .0;
        assert!(notes.contains("p:style-name="), "{notes}");
        assert!(saved.contains("style:family=\"graphic\""));
    }
}

#[test]
fn comment_edits_preserve_extension_children_and_the_annotation_prefix() {
    let extension = r#"<x:creator>private</x:creator><x:date>hidden</x:date><x:creator-initials>X</x:creator-initials><x:p>not body</x:p>"#;
    let thread = r#"<officeooo:thread x:id='123' ><x:message>keep &amp; retain</x:message></officeooo:thread>"#;
    for uri in [
        "http://openoffice.org/2009/office",
        "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    ] {
        let body = format!(
            r#"<a:annotation xmlns:a="{uri}" xmlns:x="urn:other" xmlns:officeooo="urn:private" xmlns:m2="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:c="http://purl.org/dc/elements/1.1/">{extension}<c:creator>Jane</c:creator><c:date>2026-01-03T00:00:00Z</c:date><m2:creator-initials>J</m2:creator-initials><text:p>Body</text:p>{thread}<text:p>End</text:p></a:annotation>"#
        );
        let source = FLAT.replace("</d:page>", &format!("{body}</d:page>"));
        for mut file in presentations(&source) {
            let path = "/slide[1]/comment[1]";
            for (key, old, new) in [
                ("author", "Jane", "Jo"),
                ("date", "2026-01-03T00:00:00Z", "2026-01-04T00:00:00Z"),
                ("initials", "J", "AB"),
                ("text", "Body\nEnd", "Next\nLast"),
                ("x", "", "1cm"),
            ] {
                if !old.is_empty() {
                    check(&file, path, key, old);
                }
                let before = file.to_bytes().unwrap();
                let saved = file
                    .edit(|tx| {
                        tx.set(path, props! {Key::wire(key)=>new})?;
                        Ok(())
                    })
                    .unwrap();
                assert_eq!(
                    saved
                        .patch()
                        .inverse()
                        .apply(saved.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    before
                );
                file = saved.file().clone();
                let updated = xml(&file);
                assert!(
                    updated.contains("<a:annotation ")
                        && updated.contains(extension)
                        && updated.contains(thread),
                    "{key}"
                );
                assert!(updated.find(extension).unwrap() < updated.find(thread).unwrap());
                if key == "text" {
                    assert!(
                        updated.find(">Next<").unwrap() < updated.find(thread).unwrap()
                            && updated.find(thread).unwrap() < updated.find(">Last<").unwrap()
                    );
                }
                check(&file, path, key, new);
                assert_eq!(
                    file.set(path, props! {Key::wire(key)=>new})
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn list_comment_replacement_leaves_no_stale_list_item() {
    let comment = r#"<office:annotation><text:list><text:list-item><text:p>Item</text:p></text:list-item></text:list><x:list xmlns:x="urn:private">keep</x:list></office:annotation>"#;
    let path = "/slide[1]/comment[1]";
    for file in presentations(&FLAT.replace("</d:page>", &format!("{comment}</d:page>"))) {
        check(&file, path, "text", "Item");
        let changed = file.set(path, props! {Key::wire("text")=>"New"}).unwrap();
        assert!(!xml(&changed).contains("Item"));
        assert!(xml(&changed).contains(">keep</x:list>"));
        check(&changed, path, "text", "New");
    }
}

#[path = "odp_slide/group_history.rs"]
mod group_history;
