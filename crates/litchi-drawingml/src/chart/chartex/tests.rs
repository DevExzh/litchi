use super::*;
use crate::chart::authoring::Grouping;

fn sample(kind: Kind) -> Spec {
    let spec = Spec::new(Variant::new(kind))
        .with_title("Title & <more>")
        .with_categories(["A", "B", "C", "D"]);
    match kind {
        Kind::Histogram | Kind::BoxWhisker => spec
            .with_series(Series::new("First", vec![1.0, 2.0, 2.5, 7.0]))
            .with_series(Series::new("Second", vec![3.0, 4.0, 4.5, 9.0])),
        _ => spec.with_series(Series::new("Only", vec![10.0, -3.0, 4.0, 11.0])),
    }
}

const EXTENDED: [Kind; 7] = [
    Kind::Waterfall,
    Kind::Funnel,
    Kind::Treemap,
    Kind::Sunburst,
    Kind::Histogram,
    Kind::Pareto,
    Kind::BoxWhisker,
];

#[test]
fn every_family_round_trips_through_its_spec() {
    for kind in EXTENDED {
        for binding in [Binding::Literal, Binding::sheet("Sheet1")] {
            let spec = sample(kind).with_binding(binding.clone());
            let external = matches!(binding, Binding::Sheet { .. }).then_some("rId1");
            let xml = spec.to_xml(external).unwrap();
            assert_eq!(xml, spec.to_xml(external).unwrap(), "deterministic");
            let text = String::from_utf8(xml.clone()).unwrap();
            assert!(text.contains(r#"<cx:chartSpace "#), "{kind:?}");
            let chart = read(&xml, &Limits::DEFAULT).unwrap();
            assert_eq!(chart.spec.variant().kind, kind);
            assert_eq!(chart.external_data.as_deref(), external);
            assert_eq!(chart.spec.title(), Some("Title & <more>"));
            assert_eq!(chart.spec.series().len(), spec.series().len());
            assert_eq!(chart.spec.series()[0].values, spec.series()[0].values);
            assert!(
                chart.is_authored(&xml, &Limits::DEFAULT),
                "{kind:?} {binding:?}\n{text}"
            );
            assert_eq!(chart.spec.binding(), &binding, "{kind:?}");
        }
    }
}

#[test]
fn formatting_survives_the_round_trip() {
    let mut appearance = Appearance {
        increase_color: Some("00AA00".parse().unwrap()),
        decrease_color: Some("C00000".parse().unwrap()),
        total_color: Some("804472C4".parse().unwrap()),
        labels: Some(Labels {
            value: true,
            position: Some(DataLabelPosition::OutsideEnd),
            ..Labels::default()
        }),
        axis_min: Some(-10.0),
        axis_max: Some(40.0),
        major_unit: Some(5.0),
        gap_width: Some(80),
        hide_gridlines: true,
        subtotals: Some(vec![0, 3]),
        ..Appearance::default()
    };
    let spec = sample(Kind::Waterfall)
        .with_legend(Some(LegendPosition::TopRight))
        .with_category_axis_title("Quarter")
        .with_value_axis_title("Cash")
        .with_appearance(appearance.clone());
    let xml = spec.to_xml(None).unwrap();
    let chart = read(&xml, &Limits::DEFAULT).unwrap();
    assert!(chart.is_authored(&xml, &Limits::DEFAULT));
    let got = chart.spec.appearance();
    assert_eq!(
        got.increase_color.map(|color| color.to_string()).as_deref(),
        Some("00AA00")
    );
    assert_eq!(
        got.decrease_color.map(|color| color.to_string()).as_deref(),
        Some("C00000")
    );
    assert_eq!(
        got.total_color.map(|color| color.to_string()).as_deref(),
        Some("804472C4")
    );
    assert_eq!(got.subtotals, Some(vec![0, 3]));
    assert_eq!(got.axis_max, Some(40.0));
    assert_eq!(got.gap_width, Some(80));
    assert!(got.hide_gridlines);
    assert_eq!(chart.spec.legend(), Some(LegendPosition::TopRight));
    assert_eq!(chart.spec.category_axis_title(), Some("Quarter"));
    assert_eq!(chart.spec.value_axis_title(), Some("Cash"));

    appearance = Appearance {
        bins: Some(Bins {
            count: Some(4),
            closed_left: true,
            overflow: Some(8.0),
            ..Bins::default()
        }),
        ..Appearance::default()
    };
    let spec = sample(Kind::Histogram).with_appearance(appearance);
    let xml = spec.to_xml(None).unwrap();
    let chart = read(&xml, &Limits::DEFAULT).unwrap();
    assert!(chart.is_authored(&xml, &Limits::DEFAULT));
    assert_eq!(chart.spec.appearance().bins.unwrap().count, Some(4));

    let spec = sample(Kind::Treemap).with_appearance(Appearance {
        colors: vec![
            "FF0000".parse().unwrap(),
            "00FF00".parse().unwrap(),
            "0000FF".parse().unwrap(),
        ],
        parent_labels: Some(ParentLabels::Banner),
        ..Appearance::default()
    });
    let xml = spec.to_xml(None).unwrap();
    let chart = read(&xml, &Limits::DEFAULT).unwrap();
    assert!(chart.is_authored(&xml, &Limits::DEFAULT));
    assert_eq!(chart.spec.appearance().colors.len(), 3);

    let spec = sample(Kind::BoxWhisker).with_appearance(Appearance {
        quartile_method: Some(QuartileMethod::Inclusive),
        ..Appearance::default()
    });
    let xml = spec.to_xml(None).unwrap();
    assert!(
        read(&xml, &Limits::DEFAULT)
            .unwrap()
            .is_authored(&xml, &Limits::DEFAULT)
    );
}

#[test]
fn invalid_extended_specs_are_refused() {
    let two = sample(Kind::Waterfall).with_series(Series::new("Extra", vec![1.0]));
    assert!(matches!(two.to_xml(None), Err(Error::Invalid(_))));
    let stacked = Spec::new(Variant::new(Kind::Funnel).with_grouping(Grouping::Stacked))
        .with_series(Series::new("S", vec![1.0]));
    assert!(stacked.to_xml(None).is_err());
    let three_d = Spec::new(Variant::new(Kind::Treemap).with_three_d(true))
        .with_series(Series::new("S", vec![1.0]));
    assert!(three_d.to_xml(None).is_err());
    let both = sample(Kind::Histogram).with_appearance(Appearance {
        bins: Some(Bins {
            count: Some(2),
            size: Some(1.0),
            ..Bins::default()
        }),
        ..Appearance::default()
    });
    assert!(both.to_xml(None).is_err());
    let total = sample(Kind::Waterfall).with_appearance(Appearance {
        subtotals: Some(vec![9]),
        ..Appearance::default()
    });
    assert!(total.to_xml(None).is_err());
    assert!(sample(Kind::Waterfall).to_chart().is_err());
}

#[test]
fn foreign_parts_read_but_are_not_authored() {
    let xml = br#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:foo="urn:foreign"><cx:chartData><cx:data unknown:id="opaque" foo:id="wrong" id="0"><cx:numDim type="val"><cx:lvl ptCount="2"><cx:pt foo:idx="99" idx="0">1</cx:pt><cx:pt foo:idx="99" idx="1">2</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title><cx:tx><cx:rich><a:p><a:r><a:t>Rich</a:t></a:r></a:p></cx:rich></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="funnel"><cx:dataId foo:val="wrong" val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>"#;
    let chart = read(xml, &Limits::DEFAULT).unwrap();
    assert_eq!(chart.spec.variant().kind, Kind::Funnel);
    assert_eq!(chart.spec.title(), Some("Rich"));
    assert_eq!(chart.spec.series()[0].values, [1.0, 2.0]);
    assert!(!chart.is_authored(xml, &Limits::DEFAULT));
    assert!(read(b"<c:chartSpace xmlns:c=\"urn:x\"/>", &Limits::DEFAULT,).is_err());
    assert!(read(
        b"<cx:chartSpace xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\"><cx:chartData/><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId=\"regionMap\"/></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>",
        &Limits::DEFAULT,
    )
    .is_err());
}

#[test]
fn companion_parts_are_valid_chart_styles() {
    let style = crate::chart::style::parse(&style_xml(), &Limits::DEFAULT).unwrap();
    assert_eq!(style.info().entries.len(), 30);
    crate::chart::style::parse_color(&colors_xml(), &Limits::DEFAULT).unwrap();
}

#[test]
fn chartex_writer_checks_external_relationship_limit_before_output() {
    let spec = Spec::new(Variant::new(Kind::Funnel)).with_series(Series::new("Only", vec![1.0]));
    let mut limits = Limits::DEFAULT;
    limits.max_attribute_value_bytes = 2;
    assert!(matches!(
        write_with_limits(&spec, Some("rId3"), &limits),
        Err(Error::Limit {
            kind: crate::LimitKind::AttributeValueBytes,
            ..
        })
    ));
}

#[test]
fn chartex_text_limit_counts_decoded_general_references() {
    let spec = Spec::new(Variant::new(Kind::Funnel))
        .with_title("A&")
        .with_series(Series::new("S", vec![1.0]));
    let xml = spec.to_xml(None).unwrap();

    let mut exact = Limits::DEFAULT;
    exact.max_text_bytes = 2;
    assert!(read(&xml, &exact).is_ok());

    let mut narrow = Limits::DEFAULT;
    narrow.max_text_bytes = 1;
    assert!(matches!(
        read(&xml, &narrow),
        Err(Error::Limit {
            kind: crate::LimitKind::ChartTextBytes,
            ..
        })
    ));
}

#[test]
fn waterfall_subtotals_are_admitted_before_their_vector_grows() {
    let spec = Spec::new(Variant::new(Kind::Waterfall)).with_series(Series::new("Only", vec![1.0]));
    let xml = String::from_utf8(spec.to_xml(None).unwrap())
        .unwrap()
        .replace(
            "</cx:subtotals>",
            r#"<cx:idx val="0"/><cx:idx val="0"/></cx:subtotals>"#,
        );
    let mut limits = Limits::DEFAULT;
    limits.max_points = 2;
    assert!(matches!(
        read(xml.as_bytes(), &limits),
        Err(Error::Limit {
            kind: crate::LimitKind::ChartPoints,
            observed: 3,
            maximum: 2,
        })
    ));
}

#[test]
fn chartex_requires_one_complete_root_and_a_restricted_prolog() {
    let source = sample(Kind::Funnel).to_xml(None).unwrap();
    let mut second_root = source.clone();
    second_root.extend_from_slice(b"<cx:other/>");
    assert!(read(&second_root, &Limits::DEFAULT).is_err());

    let mut text_before_root = b"text".to_vec();
    text_before_root.extend_from_slice(&source);
    assert!(read(&text_before_root, &Limits::DEFAULT).is_err());

    let mut doctype = b"<!DOCTYPE cx:chartSpace>".to_vec();
    doctype.extend_from_slice(&source);
    assert!(read(&doctype, &Limits::DEFAULT).is_err());

    let mut processing_instruction = source;
    processing_instruction.extend_from_slice(b"<?chart extension?>");
    assert!(read(&processing_instruction, &Limits::DEFAULT).is_err());
}

#[test]
fn extended_text_preserves_schema_order_and_escaping() {
    use crate::chart::edit::formatting::Color;
    let mut spec = sample(Kind::BoxWhisker).with_value_axis_title("USD");
    let text = spec.extended_text_mut();
    text.title.bold = Some(true);
    text.title.name = Some("A&B".into());
    text.axis.color = Some(Color::Rgb(Rgb::new(18, 52, 86)));
    text.number_format = Some("\"$<\"0".into());
    let xml = spec.to_xml(None).unwrap();
    let wire = std::str::from_utf8(&xml).unwrap();
    assert!(wire.contains(r#"<a:defRPr b="1"><a:latin typeface="A&amp;B"/></a:defRPr></a:pPr><a:r><a:rPr b="1"><a:latin typeface="A&amp;B"/></a:rPr>"#));
    assert!(!wire.contains("</cx:tx><cx:txPr>"));
    assert!(wire.contains("</a:rPr><a:t>USD</a:t>"));
    assert!(wire.contains(
        r#"<cx:tickLabels/><cx:numFmt formatCode="&quot;$&lt;&quot;0" sourceLinked="0"/><cx:txPr>"#
    ));
    // Two in the axis title and two in the tick labels of each axis.
    assert_eq!(wire.matches(r#"<a:srgbClr val="123456"/>"#).count(), 6);
    let parsed = read(&xml, &Limits::DEFAULT).unwrap();
    assert_eq!(parsed.spec.extended_text(), spec.extended_text());
    assert!(parsed.is_authored(&xml, &Limits::DEFAULT));
    // Charts written before the tick labels had end properties.
    let end =
        r#"<a:endParaRPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:endParaRPr>"#;
    let old = wire.replace(end, "");
    assert_ne!(old, wire);
    let parsed = read(old.as_bytes(), &Limits::DEFAULT).unwrap();
    assert_eq!(parsed.spec.extended_text(), spec.extended_text());
    assert!(parsed.is_authored(old.as_bytes(), &Limits::DEFAULT));
    let other = old.replacen("123456", "654321", 1);
    let parsed = read(other.as_bytes(), &Limits::DEFAULT).unwrap();
    assert!(!parsed.is_authored(other.as_bytes(), &Limits::DEFAULT));
}

#[test]
fn excel_uses_value_attributes_for_bins_and_pareto_axes() {
    for (count, size, tag, value) in [
        (Some(4), None, "binCount", "4"),
        (None, Some(2.5), "binSize", "2.5"),
    ] {
        let mut spec = sample(Kind::Pareto).with_categories(Vec::<String>::new());
        spec.appearance_mut().bins = Some(Bins {
            count,
            size,
            ..Bins::default()
        });
        let xml = String::from_utf8(spec.to_xml(None).unwrap()).unwrap();
        let mut alternate = xml.clone();
        for (tag, value) in [(tag, value), ("axisId", "1"), ("axisId", "2")] {
            let attr = format!(r#"<cx:{tag} val="{value}"/>"#);
            assert!(xml.contains(&attr));
            alternate = alternate.replace(&attr, &format!("<cx:{tag}>{value}</cx:{tag}>"));
        }
        for source in [xml.as_bytes(), alternate.as_bytes()] {
            let parsed = read(source, &Limits::DEFAULT).unwrap();
            assert_eq!(parsed.spec.appearance().bins, spec.appearance().bins);
            assert_eq!(parsed.spec.to_xml(None).unwrap(), xml.as_bytes());
        }
    }
}

#[test]
fn editing_a_mixed_title_and_plot_keeps_other_markup() {
    use crate::chart::edit::formatting::{Area, Fill, Font};
    let xml = String::from_utf8(sample(Kind::Funnel).to_xml(None).unwrap()).unwrap()
        .replace("<a:r>", r#"<a:r><a:rPr sz="1200"/>"#)
        .replace("</a:r>", r#"</a:r><a:r><a:rPr sz="1600"/><a:t>Tail</a:t></a:r>"#)
        .replace("<cx:plotAreaRegion>", r#"<cx:plotAreaRegion><cx:plotSurface><cx:spPr><a:effectLst/><a:extLst><a:ext uri="keep"/></a:extLst></cx:spPr></cx:plotSurface>"#);
    let original = read(xml.as_bytes(), &Limits::DEFAULT).unwrap();
    assert_eq!(original.spec.extended_text().unwrap().title.size, None);
    let title = Font {
        size: Some(crate::text::TextSize::new(1200).unwrap()),
        ..Font::default()
    };
    let plot = Area {
        fill: Some(Fill::None),
        border: None,
    };
    let edited =
        Settings::patch_areas_and_title(xml.as_bytes(), &Area::default(), &plot, &title).unwrap();
    let edited = String::from_utf8(edited).unwrap();
    assert!(edited.contains(r#"<a:noFill/><a:effectLst/><a:extLst><a:ext uri="keep"/>"#));
    assert_eq!(edited.matches(r#"sz="1200""#).count(), 3);
    let parsed = read(edited.as_bytes(), &Limits::DEFAULT).unwrap();
    assert_eq!(parsed.spec.extended_text().unwrap().title, title);
    assert_eq!(parsed.spec.extended_settings().unwrap().plot, plot);
}

#[test]
fn numeric_dimension_matches_the_layout_and_reads_older_hierarchies() {
    for kind in EXTENDED {
        let spec = sample(kind);
        let xml = String::from_utf8(spec.to_xml(None).unwrap()).unwrap();
        let hierarchy = matches!(kind, Kind::Treemap | Kind::Sunburst);
        let dimension = if hierarchy { "size" } else { "val" };
        assert!(
            xml.contains(&format!(r#"<cx:numDim type="{dimension}">"#)),
            "{kind:?}"
        );
        let old = xml.replace(r#"<cx:numDim type="size">"#, r#"<cx:numDim type="val">"#);
        for source in [&xml, &old] {
            let parsed = read(source.as_bytes(), &Limits::DEFAULT).unwrap();
            assert_eq!(parsed.spec.series()[0].values, spec.series()[0].values);
            assert!(parsed.is_authored(source.as_bytes(), &Limits::DEFAULT));
            let edited = parsed.spec.with_title("Next").to_xml(None).unwrap();
            assert_eq!(
                edited,
                xml.replace("Title &amp; &lt;more&gt;", "Next").as_bytes()
            );
        }
    }
}
