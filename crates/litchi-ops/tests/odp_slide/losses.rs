//! Notes and review details that cannot be inferred from plain text.
use super::{FIRST, FLAT, check, presentations};
use litchi_ops::{BatchMode, File};

fn replay(file: &File) -> File {
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let dump = file.dump().unwrap();
    let batch = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    batch.into_parts().0
}

#[test]
fn notes_keep_frame_inheritance_and_name_structural_losses_once() {
    let data=FLAT.replace("<office:automatic-styles>",r##"<office:styles>
    <style:style style:name="Default-notes" style:family="presentation"><style:paragraph-properties fo:text-align="end"/><style:text-properties fo:font-weight="bold" fo:color="#114477" fo:font-size="20pt"/></style:style>
    </office:styles><office:automatic-styles>
    <style:style style:name="pn" style:family="presentation" style:parent-style-name="Default-notes"><style:text-properties fo:font-style="italic"/></style:style>
    <style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>"##)
    .replace(r#"p:class="notes""#,r#"p:class="notes" p:style-name="pn""#)
    .replace("<text:p>Speak</text:p>",r#"<text:p text:style-name="P">Styled</text:p><text:p>Plain</text:p><text:list><text:list-item><text:p>List</text:p></text:list-item></text:list><text:p><text:page-number>1</text:page-number> <text:a xlink:href="file:///unavailable">link</text:a></text:p>"#);
    for file in presentations(&data) {
        let deck = replay(&file);
        for (key, value) in [
            ("bold", "true"),
            ("color", "#114477"),
            ("size", "20pt"),
            ("italic", "true"),
            ("align", "end"),
        ] {
            check(&deck, "/slide[1]/notes/paragraph[2]", key, value);
        }
        check(&deck, "/slide[1]/notes/paragraph[1]", "align", "center");
        let dump = file.dump().unwrap();
        for loss in [
            "speaker note links",
            "speaker note lists",
            "speaker note fields",
        ] {
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.message().contains(loss) && w.message().contains(FIRST))
                    .count(),
                1,
                "{loss}"
            );
        }
    }
}

#[test]
fn comments_name_metadata_and_rich_text_losses_but_not_plain_content() {
    let plain = r#"<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Bee</dc:creator><text:p>Ok</text:p></office:annotation>"#;
    let rich=plain.replace("<office:annotation ",r#"<office:annotation xmlns:x="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" x:resolved="true" x:parent-name="original" "#).replace("Ok",r#"<text:span text:style-name="Bold">Ok</text:span>"#);
    for (body, lost) in [(plain.to_owned(), 0), (rich.repeat(2), 1)] {
        for file in presentations(&FLAT.replace("</d:page>", &format!("{body}</d:page>"))) {
            let dump = file.dump().unwrap();
            for loss in [
                "comment resolved state",
                "comment reply links",
                "comment text formatting",
            ] {
                assert_eq!(
                    dump.warnings()
                        .iter()
                        .filter(|w| w.message().contains(loss) && w.message().contains(FIRST))
                        .count(),
                    lost,
                    "{loss}"
                );
            }
            check(&replay(&file), "/slide[1]/comment[1]", "text", "Ok");
        }
    }
}

#[test]
fn simple_note_links_replay_without_a_loss_warning() {
    let data = FLAT.replace(
        "Speak",
        r#"See <text:a xlink:href="https://example.com/">site</text:a>"#,
    );
    for file in presentations(&data) {
        let deck = replay(&file);
        check(&deck, FIRST, "notes", "See site");
        check(
            &deck,
            "/slide[1]/notes/paragraph[1]/run[2]",
            "link",
            "https://example.com/",
        );
        assert!(
            !file
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("speaker note"))
        );
    }
}

#[test]
fn shared_latin_font_does_not_spread_to_other_scripts() {
    let data=FLAT.replace("</office:automatic-styles>",r#"<style:style style:name="L" style:family="text"><style:text-properties fo:font-family="Georgia"/></style:style></office:automatic-styles>"#)
    .replace(">Speak<",r#"><text:span text:style-name="L">文</text:span><text:span text:style-name="L">Word</text:span><"#);
    for file in presentations(&data) {
        let deck = replay(&file);
        let path = "/slide[1]/notes/paragraph[1]/run[1]";
        check(&deck, path, "font.latin", "Georgia");
        assert!(
            !deck
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| matches!(p.key(), "font.ea" | "font.cs"))
        );
    }
}

#[test]
fn notes_name_fields_without_cached_text_even_inside_spans() {
    for text in [
        "<text:page-number/>",
        "Slide <text:span>no. <text:page-number/></text:span>",
    ] {
        for file in presentations(&FLAT.replace("Speak", text)) {
            let dump = file.dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.message().contains("speaker note fields")
                        && w.message().contains(FIRST))
                    .count(),
                1,
                "{text}"
            );
        }
    }
}

#[test]
fn plain_notes_keep_the_document_default_font_size() {
    for family in ["graphic", "paragraph"] {
        let source = FLAT.replace("<office:automatic-styles>", &format!(r#"<office:styles><style:default-style style:family="{family}"><style:text-properties fo:font-size="37pt"/></style:default-style></office:styles><office:automatic-styles>"#));
        for file in presentations(&source) {
            let path = "/slide[1]/notes/paragraph[1]";
            check(&file, path, "size", "37pt");
            check(&replay(&file), path, "size", "37pt");
        }
    }
}
