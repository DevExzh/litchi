//! Native metadata on annotation elements.
use super::{File, marks::check, regressions::document};
const EXT: &str = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
use litchi_ops::Props;

const C: &str = "/body/p[1]/comment[1]";

fn comment(attributes: &str, header: &str) -> File {
    document(
        "",
        &format!(
            r#"<text:p xmlns:loext="{EXT}" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><office:annotation office:name="1" {attributes}>{header}<text:p>note</text:p></office:annotation>kept</text:p>"#
        ),
    )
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
