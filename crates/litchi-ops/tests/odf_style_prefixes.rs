//! Style writers must never insert two spellings of one expanded XML name.
#![cfg(all(feature = "odp", feature = "ods", feature = "odt"))]

use litchi_odf_common::flat::{Limits, Parts};
use litchi_ops::{Code, Key, props};

fn document(kind: &str, ns: &str, local: bool, scope: &str, named: bool) -> String {
    let draw = r#"<draw:rect draw:style-name="S" svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="2cm"><text:p>Hello</text:p></draw:rect>"#;
    let (family, body) = match kind {
        "presentation" => (
            "graphic",
            format!(
                r#"<draw:page draw:name="One" draw:style-name="P" draw:master-page-name="Default">{draw}<draw:frame draw:style-name="S"><draw:image xlink:type="simple" xlink:href="logo.png"/></draw:frame></draw:page>"#
            ),
        ),
        "spreadsheet" => (
            "paragraph",
            format!(
                r#"<table:table table:name="Sheet1"><table:shapes>{draw}</table:shapes><table:table-row><table:table-cell/></table:table-row></table:table>"#
            ),
        ),
        _ => (
            "paragraph",
            r#"<text:p text:style-name="S">Hello</text:p>"#.to_owned(),
        ),
    };
    let mut xml = format!(
        r##"<office:document office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.{kind}"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
        xmlns:xlink="http://www.w3.org/1999/xlink"
        xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"
        xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ROOT>
        <office:automatic-styles>
        <style:style style:name="P" style:family="drawing-page"><style:drawing-page-properties presentation:visibility="hidden"/></style:style>
        <style:style style:name="S" style:family="{family}">
        <style:graphic-properties draw:fill="solid" draw:fill-color="#00ff00" draw:image-opacity="50%"/>
        <style:text-properties fo:font-weight="normal" style:font-weight-asian="normal" style:font-weight-complex="normal"/></style:style>
        </office:automatic-styles><office:body><office:{kind}>{body}</office:{kind}></office:body></office:document>"##
    );
    if kind == "spreadsheet" {
        xml = xml.replace("draw:style-name=", "draw:text-style-name=");
    }
    if named {
        xml = xml
            .replace("office:automatic-styles", "office:styles")
            .replace("<office:body>", "<office:automatic-styles/><office:body>");
    }
    let uri = xml
        .split_once(&format!("xmlns:{ns}=\""))
        .unwrap()
        .1
        .split('"')
        .next()
        .unwrap();
    let declaration = format!(r#"xmlns:alias="{uri}""#);
    let (before, styles) = xml.split_once("ROOT").unwrap();
    let (styles, body) = styles.split_once("<office:body>").unwrap();
    let alternate = |src: &str| src.replace(&format!(" {ns}:"), " alias:");
    let styles = match scope {
        "used"=>alternate(styles),
        "other"=> styles.replacen("<style:style ", &format!(r#"{}<style:style "#,alternate(r#"<style:style style:name="Other" style:family="paragraph"><style:text-properties fo:font-weight="normal" presentation:visibility="hidden" draw:opacity="50%"/></style:style>"#)),1),
        _=> styles.to_owned(),
    };
    let styles = format!("{styles}<office:body>{body}");
    if local {
        format!(
            "{before}{}",
            styles.replace("<style:style ", &format!("<style:style {declaration} "))
        )
    } else {
        format!("{before}{declaration}{styles}")
    }
}

#[test]
fn aliases_are_local_to_the_edited_style() {
    for (kind, path, key, old, value) in [
        ("presentation", "/slide[1]", "hidden", "true", "false"),
        (
            "presentation",
            "/slide[1]/shape[1]",
            "fill",
            "#00FF00",
            "0000ff",
        ),
        (
            "presentation",
            "/slide[1]/picture[1]",
            "opacity",
            "0.5",
            "0.25",
        ),
        ("spreadsheet", "/Sheet1/shape[1]", "bold", "false", "true"),
        ("text", "/body/p[1]", "bold", "false", "true"),
        ("text", "/styles/S", "bold", "false", "true"),
    ] {
        for ns in ["presentation", "draw", "style", "fo"] {
            for local in [false, true] {
                for scope in ["unused", "other", "used"] {
                    let xml = document(kind, ns, local, scope, path == "/styles/S");
                    let limits = Limits::default();
                    let zip = Parts::split(xml.as_bytes(), &limits)
                        .unwrap()
                        .to_bytes(&limits)
                        .unwrap();
                    for bytes in [xml.into_bytes(), zip] {
                        let case = format!(
                            "{kind} {ns} {local} {scope} {path} {key} flat={}",
                            !bytes.starts_with(b"PK")
                        );
                        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
                        let read = |file: &litchi_ops::File| {
                            file.get(path)
                                .unwrap()
                                .view()
                                .format()
                                .unwrap()
                                .find(|p| p.key() == key)
                                .map(|p| p.to_string())
                        };
                        assert_eq!(read(&file).as_deref(), Some(old), "{case}");
                        let result = file.set(path, props! {Key::wire(key)=>value});
                        let affected = if key == "hidden" {
                            matches!(ns, "style" | "presentation")
                        } else {
                            ns != "presentation"
                        };
                        if scope == "used" && affected {
                            let err = result.unwrap_err();
                            assert!(
                                matches!(
                                    err.code(),
                                    Code::UnsupportedCapability | Code::UnsupportedProperty
                                ),
                                "{case}: {err}"
                            );
                            assert!(file.to_bytes().unwrap() == bytes);
                        } else {
                            let edited = result.unwrap_or_else(|e| panic!("{case}: {e}"));
                            assert_ne!(read(&edited).as_deref(), Some(old), "{case}");
                        }
                    }
                }
            }
        }
    }
}
