//! Picture placement and aggregate crop regressions.

use super::{Key, PICTURE, document, open, props, put, reopened, values};

#[test]
fn picture_structural_refusals_distinguish_valid_offsets_from_bad_values() {
    let picture = PICTURE.replace("<wp:anchor ", r#"<wp:anchor simplePos="1" "#);
    let file = open(&format!("<w:p>{picture}</w:p>"), false);
    for (offset, code) in [
        ("1cm", crate::Code::UnsupportedCapability),
        ("2147483648", crate::Code::InvalidValue),
    ] {
        let error = file
            .set(
                "/body/p[1]/picture[1]",
                props! {Key::wire("hPosition") => offset},
            )
            .unwrap_err();
        assert_eq!(error.code(), code, "{error:?}");
    }
}

#[test]
fn picture_aggregate_crop_replays_signed_source_edges() {
    let picture = PICTURE.replace("12500", "-5000").replace("6000", "120000");
    let file = open(&format!("<w:p>{picture}</w:p>"), false);
    let path = "/body/p[1]/picture[1]";
    let crop = &values(&file, path)["crop"];
    assert_eq!(crop, "-5,120,18,9");
    let edited = put(&document(false), path, "crop", crop);
    assert_eq!(&values(&reopened(&edited), path)["crop"], crop);
    for single in ["120", "-5"] {
        let error = file
            .set(path, props! {Key::wire("crop") => single})
            .unwrap_err();
        assert_eq!(error.code(), crate::Code::InvalidValue);
    }
}

#[test]
fn picture_alignment_rejects_same_axis_offsets_in_either_order() {
    let png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";
    let picture = || crate::NewNode::wire("picture").prop(Key::wire("src"), png);
    for eager in [false, true] {
        let file = open("<w:p/><w:sectPr/>", eager);
        for (align, offset) in [("hAlign", "hPosition"), ("vAlign", "vPosition")] {
            let pair = [(align, "center"), (offset, "0pt")];
            for [first, second] in [pair, [pair[1], pair[0]]] {
                let node = picture()
                    .prop(Key::wire("anchor"), true)
                    .prop(Key::wire(first.0), first.1)
                    .prop(Key::wire(second.0), second.1);
                let error = file.add("/body/p[1]", node).unwrap_err();
                assert_eq!(error.code(), crate::Code::InvalidValue);
                assert_eq!(error.property_wire(), Some(offset));
            }
        }
        let mixed = picture()
            .prop(Key::wire("anchor"), true)
            .prop(Key::wire("hAlign"), "center")
            .prop(Key::wire("vPosition"), "2pt");
        let edited = file.add("/body/p[1]", mixed).unwrap().into_file();
        let result = values(&reopened(&edited), "/body/p[1]/picture[1]");
        assert_eq!(result["vPosition"], "2pt");
        assert_eq!(result["hAlign"], "center");
    }
}

#[test]
fn dump_warns_once_about_body_pictures_without_loading_media() {
    let count = |body: &str| {
        open(body, false)
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("pictures"))
            .count()
    };
    assert_eq!(count(&format!("<w:p>{PICTURE}{PICTURE}</w:p>")), 1);
    assert_eq!(count("<w:p><w:r><w:t>blip imagedata</w:t></w:r></w:p>"), 0);
}
