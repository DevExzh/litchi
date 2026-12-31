use super::super::{Package, SeriesFormat as F};

#[test]
fn an_outline_keeps_the_alternate_fill_of_a_negative_column() {
    use crate::chart::authoring::{Kind, Series, Spec, Variant};
    use crate::color::Argb;
    let spec = Spec::new(Variant::new(Kind::Column)).with_series(
        Series::new("Sales", vec![5., -2., -4.]).with_color(Argb::parse("00AA00").unwrap()),
    );
    let ext = r#"<c:extLst><c:ext uri="{6F2FDCE9-05EB-4055-B030-7B663AFD2681}" xmlns:alt="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"><alt:invertSolidFillFmt><alt:spPr><a:solidFill><a:srgbClr val="FF8800"/></a:solidFill></alt:spPr></alt:invertSolidFillFmt></c:ext></c:extLst>"#;
    for invert in [true, false] {
        let body = String::from_utf8(
            spec.clone()
                .with_series_formats(vec![F::Invert(invert)])
                .to_xml(None)
                .unwrap(),
        )
        .unwrap();
        let xml = body.replace("</c:ser>", &format!("{ext}</c:ser>"));
        for index in [0, 1] {
            let mut edit = Package::from_xml(xml.as_bytes()).unwrap().edit();
            edit.format_series(Some(0), F::PointLine(index, Argb::parse("112233").unwrap()))
                .unwrap();
            let commit = edit.commit().unwrap();
            let output = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
            assert!(output.contains(ext));
            let point = output
                .split_once("<c:dPt>")
                .unwrap()
                .1
                .split_once("</c:dPt>")
                .unwrap()
                .0;
            let alternate = invert && index == 1;
            assert!(
                point.contains(if alternate { "FF8800" } else { "00AA00" }),
                "{point}"
            );
            assert!(point.contains("112233"));
            assert_eq!(
                point.contains(r#"invertIfNegative val="0""#),
                alternate || !invert
            );
        }
    }
}
