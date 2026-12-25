//! The outlines of the preset shapes, as LibreOffice writes them.
//!
//! LibreOffice knows these shapes by their name. Excel draws a custom shape
//! only from its path.

use litchi_core::xml::escape_xml;

/// The type of a preset, the attributes of its outline, its equations
/// (separated by `;`) and its handle.
static PRESETS: [(&str, &str, &str, &str); 12] = [
    (
        "rectangle",
        r#"draw:enhanced-path="M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N""#,
        "",
        "",
    ),
    (
        "round-rectangle",
        r#"draw:path-stretchpoint-x="10800" draw:path-stretchpoint-y="10800" draw:text-areas="?f3 ?f4 ?f5 ?f6" draw:modifiers="3600" draw:enhanced-path="M ?f7 0 X 0 ?f8 L 0 ?f9 Y ?f7 21600 L ?f10 21600 X 21600 ?f9 L 21600 ?f8 Y ?f10 0 Z N""#,
        "45;$0*sin(?f0*(pi/180));?f1*3163/7636;left+?f2;top+?f2;right-?f2;bottom-?f2;left+$0;top+$0;bottom-$0;right-$0",
        r#"draw:handle-position="$0 top" draw:handle-switched="true" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="10800""#,
    ),
    (
        "ellipse",
        r#"draw:glue-points="10800 0 3163 3163 0 10800 3163 18437 10800 21600 18437 18437 21600 10800 18437 3163" draw:text-areas="3163 3163 18437 18437" draw:enhanced-path="U 10800 10800 10800 10800 0 360 Z N""#,
        "",
        "",
    ),
    (
        "diamond",
        r#"draw:glue-points="10800 0 0 10800 10800 21600 21600 10800" draw:text-areas="5400 5400 16200 16200" draw:enhanced-path="M 10800 0 L 21600 10800 10800 21600 0 10800 10800 0 Z N""#,
        "",
        "",
    ),
    (
        "isosceles-triangle",
        r#"draw:glue-points="?f0 0 ?f1 10800 0 21600 10800 21600 21600 21600 ?f7 10800" draw:text-areas="?f1 10800 ?f2 18000 ?f3 7200 ?f4 21600" draw:modifiers="10800" draw:enhanced-path="M ?f0 0 L 21600 21600 0 21600 Z N""#,
        "$0;$0/2;?f1+10800;$0*2/3;?f3+7200;21600-?f0;?f5/2;21600-?f6",
        r#"draw:handle-position="$0 top" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="21600""#,
    ),
    (
        "right-triangle",
        r#"draw:glue-points="0 0 0 10800 0 21600 10800 21600 21600 21600 10800 10800" draw:text-areas="1900 12700 12700 19700" draw:enhanced-path="M 0 0 L 21600 21600 0 21600 0 0 Z N""#,
        "",
        "",
    ),
    (
        "parallelogram",
        r#"draw:glue-points="?f6 0 10800 ?f8 ?f11 10800 ?f9 21600 10800 ?f10 ?f5 10800" draw:text-areas="?f3 ?f3 ?f4 ?f4" draw:modifiers="5400" draw:enhanced-path="M ?f0 0 L 21600 0 ?f1 21600 0 21600 Z N""#,
        "$0;21600-$0;$0*10/24;?f2+1750;21600-?f3;?f0/2;10800+?f5;?f0-10800;if(?f7,?f13,0);10800-?f5;if(?f7,?f12,21600);21600-?f5;21600*10800/?f0;21600-?f12",
        r#"draw:handle-position="$0 top" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="21600""#,
    ),
    (
        "trapezoid",
        r#"draw:glue-points="?f6 10800 10800 21600 ?f5 10800 10800 0" draw:text-areas="?f3 ?f3 ?f4 ?f4" draw:modifiers="5400" draw:enhanced-path="M 0 0 L 21600 0 ?f0 21600 ?f1 21600 Z N""#,
        "21600-$0;$0;$0*10/18;?f2+1750;21600-?f3;$0/2;21600-?f5",
        r#"draw:handle-position="$0 bottom" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="10800""#,
    ),
    (
        "hexagon",
        r#"draw:glue-points="10800 0 0 10800 10800 21600 21600 10800" draw:text-areas="?f3 ?f3 ?f4 ?f4" draw:modifiers="5400" draw:enhanced-path="M ?f0 0 L ?f1 0 21600 10800 ?f1 21600 ?f0 21600 0 10800 Z N""#,
        "$0;21600-$0;$0*100/234;?f2+1700;21600-?f3",
        r#"draw:handle-position="$0 top" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="10800""#,
    ),
    (
        "octagon",
        r#"draw:glue-points="10800 0 0 10800 10800 21600 21600 10800" draw:path-stretchpoint-x="10800" draw:path-stretchpoint-y="10800" draw:text-areas="?f5 ?f6 ?f7 ?f8" draw:modifiers="6326" draw:enhanced-path="M ?f0 0 L ?f2 0 21600 ?f1 21600 ?f3 ?f2 21600 ?f0 21600 0 ?f3 0 ?f1 Z N""#,
        "left+$0;top+$0;right-$0;bottom-$0;$0/2;left+?f4;top+?f4;right-?f4;bottom-?f4",
        r#"draw:handle-position="$0 top" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="10800""#,
    ),
    (
        "star5",
        r#"draw:glue-points="10800 0 0 8259 4200 21600 17400 21600 21600 8259" draw:text-areas="6722 8256 14878 15460" draw:enhanced-path="M 10797 0 L 8278 8256 0 8256 6722 13405 4198 21600 10797 16580 17401 21600 14878 13405 21600 8256 13321 8256 10797 0 Z N""#,
        "",
        "",
    ),
    (
        "right-arrow",
        r#"draw:text-areas="0 ?f0 ?f5 ?f2" draw:modifiers="16200 5400" draw:enhanced-path="M 0 ?f0 L ?f1 ?f0 ?f1 0 21600 10800 ?f1 21600 ?f1 ?f2 0 ?f2 Z N""#,
        "$1;$0;21600-$1;21600-?f1;?f3*?f0/10800;?f1+?f4;?f1*?f0/10800;?f1-?f6",
        r#"draw:handle-position="$0 $1" draw:handle-range-x-minimum="0" draw:handle-range-x-maximum="21600" draw:handle-range-y-minimum="0" draw:handle-range-y-maximum="10800""#,
    ),
];

/// The `draw:enhanced-geometry` element of a shape type.
pub(super) fn markup(geometry: &str) -> String {
    let mut out = format!(
        r#"<draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="{}""#,
        escape_xml(geometry)
    );
    let Some((_, attributes, equations, handle)) =
        PRESETS.iter().find(|(name, ..)| *name == geometry)
    else {
        out.push_str("/>");
        return out;
    };
    out.push(' ');
    out.push_str(attributes);
    out.push('>');
    for (index, formula) in equations.split(';').filter(|f| !f.is_empty()).enumerate() {
        out.push_str(&format!(
            r#"<draw:equation draw:name="f{index}" draw:formula="{formula}"/>"#
        ));
    }
    if !handle.is_empty() {
        out.push_str(&format!("<draw:handle {handle}/>"));
    }
    out.push_str("</draw:enhanced-geometry>");
    out
}
