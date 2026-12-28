//! More than one unsupported attribute on the same drawing resource.
use litchi_odf_common::XmlStreamLimits;
use litchi_odf_common::drawing::resources::{
    fill_image, gradient, hatch, marker, opacity, stroke_dash,
};

#[test]
fn unsupported_attributes_use_the_smallest_name() {
    let limits = XmlStreamLimits::default();
    for element in [
        r#"stroke-dash draw:style="rect""#,
        r#"marker svg:viewBox="0 0 1 1" svg:d="M0 0L1 1""#,
        r#"fill-image xlink:href="Pictures/a.png""#,
        r#"opacity draw:style="linear""#,
        r#"gradient draw:style="linear""#,
        r#"hatch draw:style="single""#,
    ] {
        let xml = format!(
            r#"<office:styles
            xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
            xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
            xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
            xmlns:xlink="http://www.w3.org/1999/xlink">
            <draw:{element} draw:name="sample" draw:zzz="1" draw:aaa="2"/>
            </office:styles>"#
        );
        for _ in 0..24 {
            let error = match element.split_ascii_whitespace().next().unwrap() {
                "stroke-dash" => {
                    stroke_dash::parse_drawing_stroke_dashes(&xml, limits).unwrap_err()
                },
                "marker" => marker::parse_drawing_markers(&xml, limits).unwrap_err(),
                "fill-image" => fill_image::parse_drawing_fill_images(&xml, limits).unwrap_err(),
                "opacity" => opacity::parse_drawing_opacities(&xml, limits).unwrap_err(),
                "gradient" => gradient::parse_drawing_gradients(&xml, limits).unwrap_err(),
                "hatch" => hatch::parse_drawing_hatches(&xml, limits).unwrap_err(),
                _ => unreachable!(),
            };
            assert!(error.to_string().contains("Draw:aaa"), "{element} {error}");
        }
    }
}
