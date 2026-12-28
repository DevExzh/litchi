//! Native metadata on annotation elements.
use super::{
    File,
    marks::{apply, check, set},
    regressions::document,
};
use litchi_ops::Props;

const C: &str = "/body/p[1]/comment[1]";
const EXT: &str = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";

fn comment(attributes: &str, header: &str) -> File {
    document(
        "",
        &format!(
            r#"<text:p xmlns:loext="{EXT}" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><office:annotation office:name="1" {attributes}>{header}<text:p>note</text:p></office:annotation>kept</text:p>"#
        ),
    )
}

#[test]
fn state_updates_the_bound_attribute() {
    for attr in [
        format!(r#"xmlns:l="{EXT}" l:resolved="false""#),
        r#"office:resolved="false""#.to_string(),
        format!(r#"xmlns:loext="{EXT}" loext:resolved="1""#),
    ] {
        let file = comment(&attr, "");
        let file = if attr.contains("xmlns:l=") {
            let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
            super::open_bytes(
                xml.replace("xmlns:loext=", "xmlns:l=")
                    .replace(
                        "<office:document ",
                        &format!(r#"<office:document xmlns:l="{EXT}" "#),
                    )
                    .into_bytes(),
            )
            .unwrap()
        } else {
            file
        };
        let edited = apply(&file, &[set(C, &[("resolved", "true")])]);
        let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
        if attr.contains("xmlns:l=") {
            assert!(xml.contains(r#"l:resolved="true""#));
            assert_eq!(xml.matches(":resolved=").count(), 1);
        } else {
            assert!(xml.contains(r#"loext:resolved="true""#));
        }
        check(&edited, C, &[("done", "true")]);
        let same = apply(&edited, &[set(C, &[("resolved", "true")])]);
        assert_eq!(same.to_bytes().unwrap(), edited.to_bytes().unwrap());
        let off = apply(&edited, &[set(C, &[("done", "false")])]);
        check(&off, C, &[("done", "false")]);
    }
}

#[test]
fn whitespace_in_modified_tags_is_valid() {
    let file = comment(
        r#"office:display = "true" "#,
        r#"<dc:creator xml:lang = "en" >Old</dc:creator>"#,
    );
    let changed = apply(
        &file,
        &[set(
            C,
            &[("author", "New"), ("resolved", "true"), ("text", "Edited")],
        )],
    );
    check(
        &changed,
        C,
        &[("author", "New"), ("done", "true"), ("text", "Edited")],
    );
    check(
        &apply(&file, &[set(C, &[("done", "true")])]),
        C,
        &[("done", "true")],
    );
}

#[test]
fn cdata_and_empty_initials_are_lossless() {
    for initials in ["AB", ""] {
        let element = if initials.is_empty() {
            "<meta:creator-initials/>"
        } else {
            "<meta:creator-initials><![CDATA[AB]]></meta:creator-initials>"
        };
        let file = comment(
            r#"office:display="true""#,
            &format!("<dc:creator><![CDATA[Alice & Bob]]></dc:creator>{element}"),
        );
        let props = [("author", "Alice & Bob"), ("initials", initials)];
        check(&file, C, &props);
        assert_eq!(
            file.set(C, Props::from_wire(props))
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn state_ignores_rebound_foreign_attributes() {
    let file = comment(r#"xmlns:loext="urn:foreign" loext:resolved="true""#, "");
    assert!(super::prop(&file, C, "done").is_none());
    let error = file
        .set(C, Props::from_wire([("done", "true")]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("done"));
    assert!(
        error
            .message()
            .contains("namespace prefixes a second meaning")
    );
}

#[test]
fn oversized_comment_publication_names_its_own_item() {
    let file = document(
        "",
        r#"<text:p><office:annotation><text:p>one</text:p></office:annotation><office:annotation><text:p>two</text:p></office:annotation></text:p>"#,
    );
    let large = "&".repeat(1_000_000);
    for field in ["text", "author"] {
        let change = [(field, large.as_str())];
        let items = [
            set(C, &[("author", "Ann")]),
            set("/body/p[1]/comment[2]", &change),
        ];
        let error = file
            .batch(&items, litchi_ops::BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(error.item(), Some(1), "{error}");
    }
}
