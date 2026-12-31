//! Focused source-preserving chart transaction tests.

mod negative_fill;

use super::{DataLabelFlag, Package};
use crate::Error;
use crate::chart::data::TitleText;
use crate::chart::types::{AxisPosition, DisplayBlanks};

const CHART: &[u8] = br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:example:future">
  <c:lang val="en-US"/><c:style val="2"/>
  <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>
    <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Old</c:v></c:tx>
      <c:cat><c:strRef><c:f>Sheet1!$A$1:$A$2</c:f></c:strRef></c:cat>
      <c:val><c:numRef><c:f>Sheet1!$B$1:$B$2</c:f></c:numRef></c:val>
      <c:dLbls><c:showVal val="0"/><c:extLst><c:ext uri="opaque"><x:future/></c:ext></c:extLst></c:dLbls>
    </c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>
    <c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>
    <c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>
  </c:plotArea><c:dispBlanksAs val="gap"/></c:chart>
  <c:extLst><c:ext uri="future"><x:payload keep="1"/></c:ext></c:extLst>
</c:chartSpace>"#;

#[test]
fn no_op_replays_source_and_changed_edits_keep_opaque_xml() {
    let snapshot = Package::from_xml(CHART).expect("chart fixture must parse");
    let unchanged = snapshot.edit().commit().expect("no-op must commit");
    assert_eq!(unchanged.package().xml_bytes(), CHART);
    assert_eq!(unchanged.patch().before_xml(), CHART);
    assert_eq!(unchanged.patch().after_xml(), CHART);

    let mut edit = snapshot.edit();
    edit.set_language(Some("zh-Hant"))
        .unwrap()
        .set_style(Some(8))
        .unwrap()
        .set_display_blanks(DisplayBlanks::Span)
        .unwrap()
        .set_series_title(0, Some(TitleText::from_string("New")))
        .unwrap()
        .set_series_data_label_flag(0, DataLabelFlag::ShowValue, true)
        .unwrap()
        .set_series_data_label_separator(0, Some(" | ".into()))
        .unwrap()
        .set_axis_range(2, Some(0.0), Some(100.0))
        .unwrap()
        .set_axis_position(1, AxisPosition::Top)
        .unwrap();
    let commit = edit.commit().expect("typed chart edit must commit");
    let output = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert!(output.contains(r#"val="zh-Hant""#));
    assert!(output.contains(r#"val="8""#));
    assert!(output.contains("New"));
    assert!(output.contains(" | "));
    assert!(output.contains(r#"uri="opaque""#));
    assert!(output.contains("keep=\"1\""));
    assert_eq!(
        commit.package().value().language.as_deref(),
        Some("zh-Hant")
    );
    assert_eq!(commit.package().value().style, Some(8));
    assert_eq!(
        commit.package().value().display_blanks_as,
        DisplayBlanks::Span
    );
    let replayed = snapshot
        .apply(commit.patch())
        .expect("package replay must publish a commit");
    assert!(replayed.diagnostics().changed());
    assert_eq!(replayed.package().xml_bytes(), commit.package().xml_bytes());

    let inverse = commit.patch().clone().inverse();
    let restored = commit
        .package()
        .apply(&inverse)
        .expect("inverse patch must restore source");
    assert_eq!(restored.package().xml_bytes(), CHART);
}

#[test]
fn stale_and_invalid_edits_are_rejected_atomically() {
    let snapshot = Package::from_xml(CHART).expect("chart fixture must parse");
    let mut changed_edit = snapshot.edit();
    changed_edit.set_style(Some(9)).unwrap();
    let changed = changed_edit.commit().unwrap();
    assert!(snapshot.apply(changed.patch()).is_ok());

    let other = Package::from_xml(
        std::str::from_utf8(CHART)
            .unwrap()
            .replace("en-US", "fr-FR")
            .into_bytes(),
    )
    .unwrap();
    assert!(matches!(
        other.apply(changed.patch()),
        Err(Error::PatchConflict)
    ));

    let mut edit = snapshot.edit();
    assert!(edit.set_style(Some(49)).is_err());
    assert_eq!(edit.value().language.as_deref(), Some("en-US"));
    assert!(edit.set_axis_range(2, Some(10.0), Some(1.0)).is_err());
    assert!(
        edit.set_series_title(99, Some(TitleText::from_string("bad")))
            .is_err()
    );
    assert!(!edit.commit().unwrap().diagnostics().changed());
}

#[test]
fn the_name_a_reference_shows_keeps_the_reference() {
    let chart = std::str::from_utf8(CHART).unwrap();
    let start = chart.find("<c:tx>").unwrap();
    let end = chart[start..].find("</c:tx>").unwrap() + start + "</c:tx>".len();
    let point = |raw: &str| format!(r#"<c:pt idx="0"><c:v>{raw}</c:v></c:pt>"#);
    for (cache, shown) in [
        (point(r#"Q "1" it's"#), r#"Q "1" it's"#),
        (point("a > b"), "a > b"),
        (point("a &gt; &#34;b&#34; &amp; c"), r#"a > "b" & c"#),
        (point("a&#10;b"), "a\nb"),
        (point("<![CDATA[A & B]]>"), "A & B"),
        (point("One") + &point("Two"), "Two"),
        (String::new(), "'A & B'!$B$1"),
    ] {
        let xml = format!(
            "{}<c:tx><c:strRef><c:f>'A &amp; B'!$B$1</c:f><c:strCache>{cache}</c:strCache>\
             </c:strRef></c:tx>{}",
            &chart[..start],
            &chart[end..]
        );
        let snapshot = Package::from_xml(xml.as_bytes()).unwrap();
        let mut edit = snapshot.edit();
        edit.set_series_title(0, Some(TitleText::from_string(shown)))
            .unwrap();
        let same = edit.commit().unwrap().into_package();
        assert_eq!(same.xml_bytes(), xml.as_bytes(), "{shown}");
        let mut edit = snapshot.edit();
        edit.set_series_title(0, Some(TitleText::from_string("Other")))
            .unwrap();
        let renamed = edit.commit().unwrap().into_package();
        assert!(!String::from_utf8_lossy(renamed.xml_bytes()).contains("strRef><c:f>'A"));
    }
}

#[test]
fn series_colors_replace_insert_and_clear_fills() {
    use crate::chart::authoring::{Kind, Series, Spec, Variant};
    let color = |xml: &[u8]| {
        crate::chart::authoring::read(xml, &crate::chart::Limits::DEFAULT)
            .unwrap()
            .spec
            .series()[0]
            .color
    };
    // Inserted into a series without shape properties, then replaced, then
    // cleared; the opaque extension of the fixture survives.
    let snapshot = Package::from_xml(CHART).unwrap();
    let mut edit = snapshot.edit();
    edit.set_series_color(0, Some("c00000".parse().unwrap()))
        .unwrap();
    let inserted = edit.commit().unwrap().into_package();
    assert!(String::from_utf8_lossy(inserted.xml_bytes()).contains("<x:payload keep=\"1\"/>"));
    let mut edit = inserted.edit();
    edit.set_series_color(0, Some("8000FF00".parse().unwrap()))
        .unwrap();
    let replaced = edit.commit().unwrap().into_package();
    let text = String::from_utf8_lossy(replaced.xml_bytes()).into_owned();
    assert!(text.contains(r#"<a:srgbClr val="00FF00"><a:alpha val="50196"/></a:srgbClr>"#));
    assert_eq!(text.matches("solidFill>").count(), 2, "{text}");
    // The same color keeps a transparency that the 256 steps cannot hold.
    let exact = text.replace("50196", "50000");
    for (color, value) in [("8000FF00", "50000"), ("8100FF00", "50588")] {
        let mut edit = Package::from_xml(exact.as_bytes()).unwrap().edit();
        edit.set_series_color(0, Some(color.parse().unwrap()))
            .unwrap();
        assert_eq!(
            edit.commit().unwrap().package().xml_bytes(),
            exact.replace("50000", value).as_bytes()
        );
    }
    let mut edit = replaced.edit();
    edit.set_series_color(0, None).unwrap();
    assert!(
        !String::from_utf8_lossy(edit.commit().unwrap().package().xml_bytes()).contains("srgbClr")
    );
    assert!("red".parse::<crate::color::Argb>().is_err());
    assert!(
        snapshot
            .edit()
            .set_series_color(9, Some("FF0000".parse().unwrap()))
            .is_err()
    );

    // A line series takes the color on its line.
    for kind in [Kind::Line, Kind::Column] {
        let spec = Spec::new(Variant::new(kind)).with_series(
            Series::new("S", vec![1.0, 2.0])
                .with_color("112233".parse::<crate::color::Argb>().unwrap()),
        );
        let snapshot = Package::from_xml(spec.to_xml(None).unwrap()).unwrap();
        let mut edit = snapshot.edit();
        edit.set_series_color(0, Some("445566".parse().unwrap()))
            .unwrap();
        let xml = edit.commit().unwrap().into_package().xml_bytes().to_vec();
        assert_eq!(
            color(&xml).map(|color| color.to_string()).as_deref(),
            Some("445566"),
            "{kind:?}"
        );
        // The edited part reads as the authored chart of the new color.
        let parsed = crate::chart::authoring::read(&xml, &crate::chart::Limits::DEFAULT).unwrap();
        assert!(
            parsed.is_authored(&xml, &crate::chart::Limits::DEFAULT),
            "{kind:?}"
        );
    }
}

/// A source-preserving edit finds an axis whose producer ID is spelled as a
/// negative signed integer.
#[test]
fn edits_find_axes_with_negative_producer_ids() {
    let source = std::str::from_utf8(CHART)
        .unwrap()
        .replace(r#"<c:axId val="1"/>"#, r#"<c:axId val="-1884094432"/>"#)
        .replace(
            r#"<c:crossAx val="1"/>"#,
            r#"<c:crossAx val="-1884094432"/>"#,
        );
    let snapshot = Package::from_xml(source.as_bytes()).expect("chart fixture must parse");
    let axis = (-1_884_094_432_i32).cast_unsigned();
    let mut edit = snapshot.edit();
    edit.set_axis_position(axis, AxisPosition::Top)
        .expect("the negative axis ID must resolve");
    let commit = edit.commit().expect("edit must commit");
    let after = std::str::from_utf8(commit.patch().after_xml()).unwrap();
    assert!(after.contains(r#"<c:axId val="-1884094432"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="t"/>"#), "{after}");
}

#[test]
fn axis_edits_keep_extensions_and_schema_order() {
    use super::AxisChange as C;
    use crate::chart::axis::BuiltInUnit;
    let ext = r#"<c:extLst><c:ext uri="opaque"><x:future keep='yes' /></c:ext></c:extLst>"#;
    let xml=std::str::from_utf8(CHART).unwrap()
        .replace("</c:scaling>",&format!("{ext}</c:scaling>"))
        .replace("</c:valAx>",&format!("{ext}</c:valAx>"))
        .replace(r#"<c:crossAx val="1"/>"#,r#"<c:txPr><a:bodyPr wrap="none"/><a:p><a:pPr><a:defRPr b="1"><a:latin typeface="Old"/><x:keep /></a:defRPr></a:pPr></a:p></c:txPr><c:crossAx val="1"/>"#);
    let mut edit = Package::from_xml(xml.into_bytes()).unwrap().edit();
    for change in [
        C::DisplayUnits(Some(BuiltInUnit::Millions)),
        C::MinorUnit(5.),
        C::MajorUnit(20.),
        C::CrossesAt(10.),
        C::Rotation(-2700000),
        C::Font(
            Some(1100),
            Some("FF0000".parse().unwrap()),
            Some("A & B".into()),
        ),
        C::Format("#,##0".into()),
        C::MinorGridlines(true),
        C::MajorGridlines(true),
        C::LogBase(Some(10.)),
    ] {
        edit.set_axis_property(2, &change).unwrap();
    }
    edit.set_axis_range(2, Some(1.), Some(100.)).unwrap();
    assert!(edit.set_axis_property(1, &C::MajorUnit(5.)).is_err());
    let commit = edit.commit().unwrap();
    let xml = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert_eq!(xml.matches(ext).count(), 3);
    assert!(xml.contains(r#"<a:defRPr b="1" sz="1100">"#));
    assert!(xml.contains(r#"<a:latin typeface="A &amp; B"/><x:keep />"#));
    let mut rest = xml.split_once("<c:valAx>").unwrap().1;
    assert!(!rest.contains("<c:crosses "));
    for tag in [
        "logBase",
        "orientation",
        "max",
        "min",
        "extLst",
        "delete",
        "axPos",
        "majorGridlines",
        "minorGridlines",
        "numFmt",
        "txPr",
        "crossAx",
        "crossesAt",
        "crossBetween",
        "majorUnit",
        "minorUnit",
        "dispUnits",
        "extLst",
    ] {
        rest = rest
            .split_once(&format!("<c:{tag}"))
            .unwrap_or_else(|| panic!("missing or misplaced {tag}"))
            .1;
    }
}

#[test]
fn axis_rotation_decodes_integer_spellings_and_skips_automatic_rotation() {
    for (rot, expected) in [(" -00&#50;700000 ", Some(-2_700_000)), ("-60000000", None)] {
        let xml = std::str::from_utf8(CHART).unwrap().replace(
            r#"<c:crossAx val="1"/>"#,
            &format!(r#"<c:txPr><a:bodyPr rot="{rot}"/><a:p/></c:txPr><c:crossAx val="1"/>"#),
        );
        let chart = Package::from_xml(xml.into_bytes()).unwrap();
        assert_eq!(
            chart.value().plot_area.axes[1].common().label_rotation(),
            expected
        );
    }
}

#[test]
fn series_insertions_follow_schema_order_and_keep_extensions() {
    use super::SeriesFormat as F;
    use crate::chart::series::{ErrorBarValueType, TrendlineType};
    let opaque = r#"<c:extLst><c:ext uri="abc"><c15:payload xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart" x:data='kept'/></c:ext></c:extLst>"#;
    let xml = String::from_utf8(CHART.to_vec())
        .unwrap()
        .replace("</c:ser>", &format!("{opaque}</c:ser>"));
    let mut edit = Package::from_xml(xml.into_bytes()).unwrap().edit();
    for change in [
        F::ErrorBars(Some((ErrorBarValueType::StdDev, 1.0))),
        F::Trend(Some((TrendlineType::Linear, 2, 0., 0.))),
        F::Invert(true),
        F::Dash(crate::line::PresetDash::SystemDot),
        F::Width(12700),
    ] {
        edit.format_series(Some(0), change).unwrap();
    }
    let result = edit.commit().unwrap();
    let out = std::str::from_utf8(result.package().xml_bytes()).unwrap();
    assert!(out.contains(opaque));
    assert!(out.contains(r#"<c:dispRSqr val="0"/><c:dispEq val="0"/>"#));
    let tags = [
        "<c:spPr",
        "<c:invertIfNegative",
        "<c:trendline>",
        "<c:errBars>",
        "<c:cat>",
    ];
    for pair in tags.windows(2) {
        assert!(out.find(pair[0]).unwrap() < out.find(pair[1]).unwrap());
    }
    assert!(out.contains(r#"<a:ln w="12700"><a:prstDash val="sysDot"/></a:ln>"#));
}

#[test]
fn alpha_supplies_a_color_without_replacing_existing_theme_choices() {
    use super::SeriesFormat;
    let mut edit = Package::from_xml(CHART).unwrap().edit();
    edit.format_series(None, SeriesFormat::AlphaWithoutTheme(80_000))
        .unwrap();
    let commit = edit.commit().unwrap();
    let xml = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert!(xml.contains(r#"<a:srgbClr val="4472C4"><a:alpha val="80000"/>"#));
    let xml = xml
        .replace("srgbClr", "schemeClr")
        .replace("4472C4", "accent4");
    let mut edit = Package::from_xml(xml.as_bytes()).unwrap().edit();
    edit.format_series(None, SeriesFormat::Alpha(60_000))
        .unwrap();
    assert_eq!(
        edit.commit().unwrap().package().xml_bytes(),
        xml.replace("80000", "60000").as_bytes()
    );
}

#[test]
fn trend_and_error_bar_edits_keep_unassigned_children() {
    use super::SeriesFormat as F;
    use crate::chart::series::{ErrorBarValueType, TrendlineType};
    let style = r#"<c:spPr><a:ln><a:prstDash val='sysDot'/></a:ln></c:spPr>"#;
    let ext = r#"<c:extLst><c:ext uri="kept"><x:future/></c:ext></c:extLst>"#;
    let labels = r#"<c:forward val="3"/><c:intercept val="2"/><c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl><c:numFmt formatCode="0%" sourceLinked="0"/></c:trendlineLbl>"#;
    let xml=String::from_utf8(CHART.to_vec()).unwrap().replace("<c:cat>",&format!(r#"<c:trendline><c:name>Forecast</c:name>{style}<c:trendlineType val="poly"/><c:order val="3"/>{labels}{ext}</c:trendline><c:errBars><c:errDir val="y"/><c:errBarType val="minus"/><c:errValType val="fixedVal"/><c:noEndCap val="1"/><c:val val="7"/>{style}{ext}</c:errBars><c:cat>"#));
    let mut edit = Package::from_xml(xml.as_bytes()).unwrap().edit();
    edit.format_series(None, F::Trend(Some((TrendlineType::Linear, 2, 0., 0.))))
        .unwrap();
    edit.format_series(
        None,
        F::ErrorBars(Some((ErrorBarValueType::Percentage, 5.))),
    )
    .unwrap();
    let expected = xml
        .replace(r#""poly"/><c:order val="3""#, r#""linear""#)
        .replace("fixedVal", "percentage")
        .replace(r#"<c:val val="7"/>"#, r#"<c:val val="5"/>"#);
    assert_eq!(
        edit.commit().unwrap().package().xml_bytes(),
        expected.as_bytes()
    );
}

#[test]
fn series_and_axes_share_prefixes_and_worksheet_spelling() {
    use super::{AxisChange, SeriesFormat};
    let raw = std::str::from_utf8(CHART)
        .unwrap()
        .replace(
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"",
            "xmlns:a=\"urn:other\"",
        )
        .replace("c:", "plot:")
        .replace("xmlns:c=", "xmlns:plot=");
    let mut edit = Package::from_xml(raw.into_bytes()).unwrap().edit();
    edit.use_worksheet_spelling();
    let color = "123456".parse().unwrap();
    edit.format_series(Some(0), SeriesFormat::Outline(Some(color)))
        .unwrap();
    edit.format_series(None, SeriesFormat::Dash(crate::line::PresetDash::SystemDot))
        .unwrap();
    edit.set_axis_property(
        2,
        &AxisChange::Font(Some(1100), Some(color), Some("Test".into())),
    )
    .unwrap();
    edit.set_axis_property(2, &AxisChange::MinorUnit(2.0))
        .unwrap();
    edit.set_axis_property(1, &AxisChange::Visible(false))
        .unwrap();
    let commit = edit.commit().unwrap();
    let xml = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert!(xml.contains(r#"xmlns:a="urn:other""#));
    assert_eq!(xml.matches("xmlns:dml=").count(), 1);
    assert!(xml.contains(r#"<dml:prstDash val="sysDot"/>"#));
    assert_eq!(
        xml.matches(r#"<dml:srgbClr val="123456"></dml:srgbClr>"#)
            .count(),
        2
    );
    assert!(xml.contains(r#"<plot:minorUnit val="2"></plot:minorUnit>"#));
    assert!(xml.contains(r#"<plot:delete val="1"></plot:delete>"#));
    assert!(xml.contains(r#"<x:payload keep="1"/>"#));
}

#[test]
fn range_edits_use_one_scaling_element_and_preserve_opaque_content() {
    let xml = std::str::from_utf8(CHART).unwrap().replace(
        r#"<c:scaling><c:orientation val="minMax"/></c:scaling>"#,
        "<c:scaling/>",
    );
    let mut edit = Package::from_xml(xml.into_bytes()).unwrap().edit();
    edit.set_axis_range(2, Some(1.), Some(30.)).unwrap();
    let first = edit.commit().unwrap().into_package();
    let xml = std::str::from_utf8(first.xml_bytes()).unwrap();
    assert!(xml.contains(r#"<c:scaling><c:max val="30"/><c:min val="1"/></c:scaling>"#));
    let mut edit = first.edit();
    edit.set_axis_range(2, Some(5.), None).unwrap();
    edit.set_axis_range(2, None, Some(40.)).unwrap();
    let final_chart = edit.commit().unwrap().into_package();
    let xml = std::str::from_utf8(final_chart.xml_bytes()).unwrap();
    assert!(xml.contains(r#"<c:scaling><c:max val="40"/></c:scaling>"#));
    assert!(xml.contains(r#"<x:payload keep="1"/>"#));
    let reopened = Package::from_xml(xml.as_bytes()).unwrap();
    for source in [&final_chart, &reopened] {
        let crate::chart::Axis::Value(value) = &source.value().plot_area.axes[1] else {
            panic!("expected a value axis");
        };
        assert_eq!((value.min, value.max), (None, Some(40.)));
    }
}

#[test]
fn worksheet_axis_fields_preserve_source_offsets_and_schema_order() {
    use super::{AxisChange as C, apply_worksheet_axis_changes};
    let input = std::str::from_utf8(CHART).unwrap().replace(
        r#"<c:crossAx val="1"/>"#,
        r#"<c:numFmt sourceLinked="1" x:keep="a" formatCode="General"/><c:crossAx val="1"/>"#,
    );
    let changes = [
        (2, C::MinorUnit(1.)),
        (2, C::MajorUnit(5.)),
        (2, C::Format("0 & 1".into())),
        (2, C::MinorGridlines(true)),
        (2, C::MajorGridlines(true)),
        (2, C::Visible(false)),
    ];
    let output = apply_worksheet_axis_changes(input.into_bytes(), &changes).unwrap();
    let text = std::str::from_utf8(&output).unwrap();
    assert!(text.contains(r#"<c:majorGridlines></c:majorGridlines><c:minorGridlines></c:minorGridlines><c:numFmt sourceLinked="0" x:keep="a" formatCode="0 &amp; 1"></c:numFmt>"#));
    assert!(
        text.contains(r#"<c:majorUnit val="5"></c:majorUnit><c:minorUnit val="1"></c:minorUnit>"#)
    );
    assert_eq!(
        output,
        apply_worksheet_axis_changes(output.clone(), &changes).unwrap()
    );
}

#[test]
fn formatting_preserves_source_and_updates_both_style_choices() {
    use super::formatting::{Area, Color, Fill, Font, Formatting};
    use crate::color::Rgb;
    let original = std::str::from_utf8(CHART).unwrap();
    let source = original.replace(
        r#"<c:style val="2"/>"#,
        r#"<compat:AlternateContent xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006"><compat:Choice xmlns:old="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" Requires="old"><old:style val="102"/></compat:Choice><compat:Fallback><c:style val="2"/></compat:Fallback></compat:AlternateContent>"#
    );
    let snapshot = Package::from_xml(source.into_bytes()).unwrap();
    let mut edit = snapshot.edit();
    let fill = Fill::Solid(Color::Rgb(Rgb::new(1, 2, 3)));
    let changes = Formatting {
        rounded: Some(true),
        style: Some(Some(12)),
        series: vec![fill.clone()],
        labels: Font {
            bold: Some(true),
            ..Font::default()
        },
        chart: Area {
            fill: Some(fill),
            ..Area::default()
        },
        ..Formatting::default()
    };
    edit.format(&changes).unwrap();
    let commit = edit.commit().unwrap();
    let xml = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert!(xml.contains(r#"<c:roundedCorners val="1"/><compat:AlternateContent"#));
    assert!(xml.contains(r#"<old:style val="112"/>"#));
    assert!(xml.contains(r#"<c:style val="12"/>"#));
    assert!(xml.contains(r#"<c:extLst><c:ext uri="opaque"><x:future/></c:ext></c:extLst>"#));
    assert!(xml.contains(r#"<c:ext uri="future"><x:payload keep="1"/></c:ext>"#));
    assert!(xml.contains("</c:spPr><c:cat>"));
    assert!(xml.contains("</c:txPr><c:showVal"));
    let mut cleared = commit.package().edit();
    cleared.set_style(None).unwrap();
    let cleared = cleared.commit().unwrap();
    assert!(
        !std::str::from_utf8(cleared.package().xml_bytes())
            .unwrap()
            .contains("AlternateContent")
    );
    let mut again = commit.package().edit();
    again.format(&changes).unwrap();
    assert!(!again.commit().unwrap().diagnostics().changed());
}

#[test]
fn rich_title_uses_the_bound_drawing_prefix_and_keeps_one_text_body() {
    use super::formatting::{Font, Formatting};
    let xml=std::str::from_utf8(CHART).unwrap()
        .replace("xmlns:a=",r#"xmlns:a="urn:other" xmlns:dd="#)
        .replace("<c:chart>",r#"<c:chart><c:title><c:tx><c:rich><dd:bodyPr/><dd:p><dd:r><dd:t>Sales</dd:t></dd:r></dd:p></c:rich></c:tx></c:title>"#);
    let snapshot = Package::from_xml(xml.into_bytes()).unwrap();
    let mut edit = snapshot.edit();
    edit.format(&Formatting {
        title: Font {
            name: Some("Arial".into()),
            ..Default::default()
        },
        rounded: Some(false),
        ..Default::default()
    })
    .unwrap();
    let commit = edit.commit().unwrap();
    let xml = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert!(xml.contains(r#"<dd:latin typeface="Arial"/><dd:ea typeface="Arial"/>"#));
    assert!(!xml.contains("<c:txPr"));
    assert!(xml.contains(r#"xmlns:a="urn:other""#));
    let (font, rounding) = Font::chart_header(xml.as_bytes());
    let (_, header) =
        crate::chart::reader::read_with_header(xml.as_bytes(), &crate::chart::Limits::DEFAULT)
            .unwrap();
    assert_eq!(header.title_font.as_deref(), font.as_ref());
    assert_eq!(header.rounded_corners, Some(false));
    assert!(rounding);
    assert_eq!(font.unwrap().name.as_deref(), Some("Arial"));
}

#[test]
fn title_run_inherits_the_paragraph_font_without_reading_extensions() {
    use super::formatting::{Color, Font};
    use crate::color::Rgb;
    let xml = br#"<chartSpace xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart"
        xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:other">
        <chart><title><tx><rich><d:bodyPr/><d:p>
        <d:pPr><d:defRPr b="1" sz="1100"><d:latin typeface="A&amp;B"/></d:defRPr></d:pPr>
        <d:r><d:rPr b="0"><d:solidFill><d:srgbClr val="112233"/></d:solidFill>
        <x:latin typeface="ignored"/><d:extLst><d:latin typeface="unrelated"/></d:extLst>
        </d:rPr><d:t>First</d:t></d:r>
        <d:r><d:rPr sz="2400"/><d:t>Second</d:t></d:r>
        </d:p></rich></tx></title></chart></chartSpace>"#;
    let (font, rounding) = Font::chart_header(xml);
    let (_, header) =
        crate::chart::reader::read_with_header(xml.as_slice(), &crate::chart::Limits::DEFAULT)
            .unwrap();
    assert_eq!(header.title_font.as_deref(), font.as_ref());
    assert_eq!(header.rounded_corners, None);
    let font = font.unwrap();
    assert!(!rounding);
    assert_eq!(font.name.as_deref(), Some("A&B"));
    assert_eq!(font.bold, Some(false));
    assert_eq!(font.size.unwrap().get(), 1100);
    assert_eq!(font.color, Some(Color::Rgb(Rgb::new(17, 34, 51))));
}

#[test]
fn title_without_text_keeps_its_overlay_and_formatting() {
    let body = r#"<c:overlay val="1"/><c:txPr><a:bodyPr/><a:p/></c:txPr>"#;
    let xml = std::str::from_utf8(CHART)
        .unwrap()
        .replace("<c:chart>", &format!("<c:chart><c:title>{body}</c:title>"));
    let xml = format!("\u{feff}{xml}");
    let chart = Package::from_xml(xml.as_bytes().to_vec()).unwrap();
    let mut unchanged = chart.edit();
    unchanged
        .set_title(Some(TitleText::from_string("")))
        .unwrap();
    assert_eq!(
        unchanged.commit().unwrap().package().xml_bytes(),
        xml.as_bytes()
    );
    let mut edit = chart.edit();
    edit.set_title(Some(TitleText::from_string("A & B")))
        .unwrap();
    let commit = edit.commit().unwrap();
    let out = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    let start = out.find("<c:tx>").unwrap();
    let end = out.find("</c:tx>").unwrap() + "</c:tx>".len();
    assert!(out[start..end].contains("<a:t>A &amp; B</a:t>"));
    assert!(out[end..].starts_with(body));
    assert_eq!(format!("{}{}", &out[..start], &out[end..]), xml);
}

#[test]
fn chart_readback_uses_last_label_font_and_first_series_gradient() {
    use super::formatting::{Fill, Formatting};
    let series = |i, fill: &str, bold| {
        format!(
            r#"<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:spPr>{fill}</c:spPr>
        <c:dLbls><c:txPr><a:p><a:pPr><a:defRPr b="{bold}"/></a:pPr></a:p></c:txPr></c:dLbls></c:ser>"#
        )
    };
    let gradient = r#"<a:gradFill><a:gsLst>
        <a:gs pos="0"><a:srgbClr val="112233"/></a:gs>
        <a:gs pos="100000"><a:srgbClr val="445566"/></a:gs>
        </a:gsLst><a:lin ang="60000"/></a:gradFill>"#;
    let mut xml = std::str::from_utf8(CHART).unwrap().to_owned();
    xml.replace_range(
        xml.find("<c:ser>").unwrap()..xml.find("</c:ser>").unwrap() + 8,
        &[
            series(0, "<a:noFill/>", 0),
            series(1, gradient, 0),
            series(2, &gradient.replace("60000", "120000"), 1),
        ]
        .concat(),
    );
    let package = Package::from_xml(xml.into_bytes()).unwrap();
    let format = Formatting::of(package.value());
    assert_eq!(format.labels.bold, Some(true));
    assert!(matches!(format.series.as_slice(), [Fill::Linear(_, 1)]));
}

#[test]
fn plot_edits_preserve_unrelated_markup_and_follow_chart_sequences() {
    use super::formatting::{Formatting, PlotChange as P};
    use crate::chart::BarShape;
    let alternate = r#"<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart" Requires="c14"><c14:style val="102"/></m:Choice><m:Fallback><c:style val="2"/></m:Fallback></m:AlternateContent>"#;
    let extension = r#"<c:extLst><c:ext uri="future"><c16:shape xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" val="cone"/></c:ext></c:extLst>"#;
    let input = std::str::from_utf8(CHART)
        .unwrap()
        .replace("barChart", "bar3DChart")
        .replace(r#"<c:style val="2"/>"#, alternate)
        .replace("</c:bar3DChart>", &format!("{extension}</c:bar3DChart>"))
        .replace(
            "</c:plotArea>",
            "<x:shape val='kept'/><c:spPr/></c:plotArea>",
        );
    for xml in [
        input.clone(),
        input.replace(
            "schemas.openxmlformats.org/drawingml/2006",
            "purl.oclc.org/ooxml/drawingml",
        ),
    ] {
        let options = Formatting {
            plot_options: vec![
                P::Shape(BarShape::Cylinder),
                P::GapDepth(123),
                P::VisibleOnly(false),
                P::DataTable(true),
            ],
            ..Default::default()
        };
        let out = options.apply(xml.as_bytes()).unwrap();
        let text = std::str::from_utf8(&out).unwrap();
        assert!(text.contains(r#"<c:gapDepth val="123"/><c:shape val="cylinder"/><c:axId"#));
        assert!(text.contains("</c:dTable><c:spPr/></c:plotArea>"));
        assert!(text.contains(r#"<c:plotVisOnly val="0"/><c:dispBlanksAs"#));
        for blob in [alternate, extension, "<x:shape val='kept'/>"] {
            assert!(text.contains(blob));
        }
        assert_eq!(options.apply(&out).unwrap(), out);
        Package::from_xml(out).unwrap();
    }
}

#[test]
fn new_title_precedes_auto_title_deleted() {
    let xml = std::str::from_utf8(CHART)
        .unwrap()
        .replace("<c:chart>", r#"<c:chart><c:autoTitleDeleted val="1"/>"#);
    let mut edit = Package::from_xml(xml.into_bytes()).unwrap().edit();
    edit.set_title(Some(TitleText::from_string("Sales")))
        .unwrap();
    let commit = edit.commit().unwrap();
    let xml = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert!(xml.contains("</c:title><c:autoTitleDeleted"));
}

#[test]
fn of_pie_labels_precede_split_settings_and_keep_deleted_series_labels() {
    use super::formatting::{Font, Formatting, PlotChange};
    let deleted = r#"<c:dLbls><c:delete val="1"/></c:dLbls>"#;
    let xml = format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <c:chart><c:plotArea><c:ofPieChart><c:ofPieType val="pie"/>
        <c:ser><c:idx val="0"/><c:order val="0"/><c:dLbls><c:showPercent val="1"/></c:dLbls></c:ser>
        <c:ser><c:idx val="1"/><c:order val="1"/>{deleted}</c:ser><c:splitType val="pos"/><c:splitPos val="2"/><c:secondPieSize val="75"/>
        </c:ofPieChart></c:plotArea></c:chart></c:chartSpace>"#
    );
    let fmt = Formatting {
        labels: Font {
            bold: Some(true),
            ..Font::default()
        },
        ..Formatting::default()
    };
    let labeled = fmt.apply(xml.as_bytes()).unwrap();
    assert!(
        std::str::from_utf8(&labeled)
            .unwrap()
            .contains("</c:dLbls><c:splitType")
    );
    let updated = Formatting {
        plot_options: vec![PlotChange::LeaderLines(true)],
        ..Formatting::default()
    }
    .apply(xml.as_bytes())
    .unwrap();
    let updated = std::str::from_utf8(&updated).unwrap();
    assert!(updated.contains(deleted));
    assert!(updated.contains("</c:ser><c:splitType"));
    assert_eq!(updated.matches("showLeaderLines").count(), 1);
}

#[test]
fn slice_color_selects_by_point_index_and_preserves_explosion_and_extensions() {
    use super::SeriesFormat;
    use crate::chart::authoring::{Kind, Series, Spec, Variant};
    use crate::color::Rgb;

    let spec =
        Spec::new(Variant::new(Kind::Pie)).with_series(Series::new("Sales", vec![2.0, 4.0, 6.0]));
    let xml = String::from_utf8(spec.to_xml(None).unwrap()).unwrap();
    let point = r#"<c:dPt><c:idx val="1"/><c:explosion val="20"/><c:extLst><c:ext uri="future"/></c:extLst></c:dPt>"#;
    let xml = xml.replace("<c:val>", &format!("{point}<c:val>"));
    let snapshot = Package::from_xml(xml.into_bytes()).unwrap();
    let mut edit = snapshot.edit();
    for i in [1, 0] {
        edit.format_series(
            Some(0),
            SeriesFormat::SliceColor(i, Rgb::new(0x12, 0x34, 0x56).into()),
        )
        .unwrap();
    }
    let commit = edit.commit().unwrap();
    let result = std::str::from_utf8(commit.package().xml_bytes()).unwrap();
    assert_eq!(result.matches("<c:dPt>").count(), 2);
    assert_eq!(result.matches("123456").count(), 2);
    assert!(result.contains(r#"<c:explosion val="20"/><c:spPr>"#));
    assert!(result.contains(r#"</c:spPr><c:extLst><c:ext uri="future"/>"#));
}

#[test]
fn manual_layout_keeps_unedited_modes_extensions_and_numeric_spellings() {
    use crate::chart::{Layout, authoring::Layouts, types::LayoutMode};
    let src = std::str::from_utf8(CHART).unwrap().replace(
        "<c:plotArea>",
        concat!(
            r#"<c:plotArea><c:layout><c:manualLayout><c:xMode val="edge"/>"#,
            r#"<c:x val="1.25E-1"/><c:w x:keep="yes" val="0.70"/>"#,
            r#"<c:extLst><c:ext uri="opaque"><x:future/></c:ext></c:extLst>"#,
            "</c:manualLayout></c:layout>"
        ),
    );
    let change = Layouts {
        plot: Some(Layout {
            x: Some(0.125),
            x_mode: Some(LayoutMode::Edge),
            width: Some(0.7),
            ..Default::default()
        }),
        ..Default::default()
    };
    let mut edit = Package::from_xml(src.as_bytes()).unwrap().edit();
    edit.set_layouts(&change).unwrap();
    let first = edit.commit().unwrap();
    assert_eq!(first.package().xml_bytes(), src.as_bytes());
    let mut edit = first.package().edit();
    edit.set_layouts(&Layouts {
        plot: Some(Layout {
            width: Some(0.65),
            ..Default::default()
        }),
        ..Default::default()
    })
    .unwrap();
    assert_eq!(
        edit.commit().unwrap().package().xml_bytes(),
        src.replace("0.70", "0.65").as_bytes()
    );
}

#[test]
fn reset_layout_preserves_opaque_markup_and_cleans_empty_containers() {
    use super::LayoutReset;
    use crate::chart::authoring::Layouts;
    let bare = std::str::from_utf8(CHART).unwrap();
    let position = r#"<c:xMode val="edge"/><c:x val="0.12"/>"#;
    let ext = r#"<c:extLst><c:ext uri="opaque"><x:future/></c:ext></c:extLst>"#;
    for (extra, expected) in [
        ("", "<c:layout/>".to_owned()),
        (
            ext,
            format!("<c:layout><c:manualLayout>{ext}</c:manualLayout></c:layout>"),
        ),
    ] {
        let src = bare.replace("<c:plotArea>", &format!(r#"<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="outer"/>{position}<c:w val="0.70"/>{extra}</c:manualLayout></c:layout>"#));
        let pkg = Package::from_xml(src.as_bytes()).unwrap();
        let reset = |pkg: &Package, plot| {
            let mut edit = pkg.edit();
            edit.update_layouts(
                &Layouts::default(),
                &LayoutReset {
                    plot,
                    ..Default::default()
                },
            )
            .unwrap();
            edit.commit().unwrap()
        };
        let first = reset(&pkg, [true, false, false, false]);
        assert_eq!(
            first.package().xml_bytes(),
            src.replace(position, "").as_bytes()
        );
        let second = reset(first.package(), [false, false, true, false]);
        assert_eq!(
            second.package().xml_bytes(),
            bare.replace("<c:plotArea>", &format!("<c:plotArea>{expected}"))
                .as_bytes()
        );
        assert!(!reset(second.package(), [true; 4]).diagnostics().changed());
    }
}

#[test]
fn point_edits_follow_sparse_indices_and_keep_the_existing_outline() {
    use super::SeriesFormat;
    use crate::color::Argb;
    let point = concat!(
        r#"<c:dPt><c:idx val="1"/><c:spPr>"#,
        r#"<a:solidFill><a:srgbClr val="abcdef"></a:srgbClr></a:solidFill>"#,
        r#"<a:ln w="20320"><a:prstDash val="dot"/></a:ln></c:spPr>"#,
        r#"<c:extLst><c:ext uri="other"><x:future/></c:ext></c:extLst></c:dPt>"#
    );
    let cache = r#"<c:numCache><c:ptCount val="2"/><c:pt idx="1"><c:v>4</c:v></c:pt></c:numCache>"#;
    let xml = std::str::from_utf8(CHART)
        .unwrap()
        .replace("<c:cat>", &format!("{point}<c:cat>"))
        .replace("</c:numRef>", &format!("{cache}</c:numRef>"))
        .replace(r#"<c:idx val="0"/>"#, r#"<c:idx val="7"/>"#);
    let snapshot = Package::from_xml(xml.clone().into_bytes()).unwrap();
    let mut edit = snapshot.edit();
    let rgb = Argb::parse("ABCDEF").unwrap();
    assert!(
        edit.format_series(Some(7), SeriesFormat::PointColor(0, rgb))
            .is_err()
    );
    edit.format_series(Some(7), SeriesFormat::PointColor(1, rgb))
        .unwrap();
    edit.format_series(Some(7), SeriesFormat::PointLine(1, rgb))
        .unwrap();
    let commit = edit.commit().unwrap();
    let expected = xml.replace(
        "<a:prstDash",
        r#"<a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill><a:prstDash"#,
    );
    assert_eq!(
        std::str::from_utf8(commit.package().xml_bytes()).unwrap(),
        expected
    );
}

#[test]
fn an_explicit_negative_point_fill_overrides_only_its_own_inversion() {
    use super::SeriesFormat as F;
    use crate::chart::authoring::{Kind, Series, Spec, Variant};
    use crate::color::Argb;
    let spec =
        Spec::new(Variant::new(Kind::Column)).with_series(Series::new("Sales", vec![5., -2., -4.]));
    let red = Argb::parse("FF0000").unwrap();
    let body = String::from_utf8(
        spec.with_series_formats(vec![F::Invert(true), F::PointColor(1, red)])
            .to_xml(None)
            .unwrap(),
    )
    .unwrap();
    let flag = r#"<c:invertIfNegative val="0"/>"#;
    assert!(body.contains(r#"<c:invertIfNegative val="1"/><c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/><c:spPr>"#));
    for existing in ["", flag, r#"<c:invertIfNegative val="1"/>"#] {
        let xml = body.replace(flag, existing);
        let mut edit = Package::from_xml(xml.into_bytes()).unwrap().edit();
        edit.format_series(Some(0), F::PointColor(1, red)).unwrap();
        assert_eq!(
            edit.commit().unwrap().package().xml_bytes(),
            body.as_bytes()
        );
    }
}

#[test]
fn a_new_point_copies_visuals_without_the_series_extension_lists() {
    use super::SeriesFormat;
    use crate::chart::authoring::{Kind, Series, Spec, Variant};
    use crate::color::Argb;
    let spec =
        Spec::new(Variant::new(Kind::Column)).with_series(Series::new("Sales", vec![2., 3.]));
    let base = String::from_utf8(spec.to_xml(None).unwrap()).unwrap();
    let ext = r#"<a:extLst><a:ext uri="future"/></a:extLst>"#;
    let line = format!(r#"<a:ln w="25400"><a:prstDash val="dash"/>{ext}</a:ln>"#);
    let effects = r#"<a:effectLst><a:softEdge rad="38100"/></a:effectLst>"#;
    let shape = format!("<c:spPr>{line}{effects}{ext}</c:spPr>");
    let xml = base.replace("<c:val>", &format!("{shape}<c:val>"));
    let mut edit = Package::from_xml(xml.into_bytes()).unwrap().edit();
    edit.format_series(
        Some(0),
        SeriesFormat::PointColor(1, Argb::parse("112233").unwrap()),
    )
    .unwrap();
    let result = edit.commit().unwrap();
    let text = std::str::from_utf8(result.package().xml_bytes()).unwrap();
    assert!(text.contains(&shape));
    assert_eq!(text.matches(ext).count(), 2);
    let point = text
        .split_once("<c:dPt>")
        .unwrap()
        .1
        .split_once("</c:dPt>")
        .unwrap()
        .0;
    assert!(
        point.contains(&line.replace(ext, "")) && point.contains(effects),
        "{point}"
    );
    assert!(point.contains(r#"<c:invertIfNegative val="0"/>"#));
}
