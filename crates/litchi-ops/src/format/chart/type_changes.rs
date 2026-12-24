//! Changing family and its defaults in one edit must agree with two edits.
use super::admission_tests::FAMILIES;
use super::{
    ChartEdit, Code, FormatKey, Result, Scalar, Series, Spec, Summary, admission, parse_variant,
};

fn apply(
    xml: &[u8],
    summary: &Summary,
    family: Option<&str>,
    setting: Option<(FormatKey, Scalar<'_>)>,
) -> Result<Vec<u8>> {
    let mut edit = ChartEdit::default();
    if let Some(family) = family {
        edit.chart_type(summary, family)?;
    }
    if let Some((key, value)) = setting {
        edit.format(summary, key, admission::property(key), Some(value))?;
    }
    Ok(match edit.apply(xml.to_vec(), false)? {
        Some(change) => change.xml,
        None => xml.to_vec(),
    })
}

#[test]
fn off_settings_follow_the_destination_family() {
    use FormatKey as F;
    let off = Scalar::Bool(false);
    let none = Scalar::Text("none");
    for &before in FAMILIES {
        let variant = parse_variant(before).unwrap();
        let mut spec = Spec::new(variant).with_series(Series::new("A", vec![3.0, 4.0]));
        if !variant.kind.is_extended() {
            // Enough series to convert to either a combo or a stock chart.
            spec = spec
                .with_series(Series::new("B", vec![1.0, 2.0]))
                .with_series(Series::new("C", vec![2.0, 3.0]));
        }
        let xml = spec.to_xml(None).unwrap();
        let source = Summary::read(&xml).unwrap();
        for &after in FAMILIES {
            let first = apply(&xml, &source, Some(after), None);
            if variant.kind.is_extended() != parse_variant(after).unwrap().kind.is_extended() {
                assert_eq!(first.unwrap_err().property_wire(), Some("chartType"));
                continue;
            }
            let changed = first.unwrap_or_else(|e| panic!("{before} to {after}: {e}"));
            let target = Summary::read(&changed).unwrap();
            for (key, value) in [
                (F::Marker, none),
                (F::ShowMarkers, off),
                (F::Smooth, off),
                (F::Gridlines, none),
                (F::MinorGridlines, none),
                (F::VaryColors, off),
            ] {
                let setting = Some((key, value));
                let split = apply(&changed, &target, None, setting);
                let joined = apply(&xml, &source, Some(after), setting);
                let case = || format!("{before} to {after} with {key:?}");
                match joined {
                    Ok(actual) => {
                        let expected = split.unwrap_or_else(|e| panic!("{}: {e}", case()));
                        assert!(actual == expected, "{}", case());
                    },
                    Err(e) => {
                        assert_eq!(e.code(), Code::UnsupportedProperty, "{}: {e}", case());
                        assert_eq!(
                            e.property_wire(),
                            Some(admission::property(key)),
                            "{}",
                            case()
                        );
                    },
                }
            }
        }
    }
}

#[test]
fn chart_defaults_see_the_new_type_in_each_host_and_key_order() {
    use crate::batch::{Options, Unsupported};
    use crate::{BatchItem, Key, NewNode, Props};
    use litchi_core::FileFormat;
    use litchi_opc::{OpcPackage, PackURI};

    let options = Options::new().unsupported(Unsupported::Warn);
    for (format, folder, parent, child) in [
        (FileFormat::Xlsx, "xl", "/Sheet1", None),
        (
            FileFormat::Docx,
            "word",
            "/body/p[1]",
            Some(("/body", "paragraph", "text")),
        ),
        (
            FileFormat::Pptx,
            "ppt",
            "/slide[1]",
            Some(("/", "slide", "layout")),
        ),
    ] {
        let mut file = crate::create(format).unwrap();
        if let Some((root, kind, key)) = child {
            file = file
                .add(root, NewNode::wire(kind).prop(Key::wire(key), "Blank"))
                .unwrap()
                .file;
        }
        for (from, to, key, value, fragment) in [
            (
                "column",
                "line",
                "showMarkers",
                "false",
                r#"<c:symbol val="none""#,
            ),
            (
                "column",
                "scatter",
                "showMarkers",
                "false",
                r#"<c:symbol val="none""#,
            ),
            (
                "column",
                "line",
                "marker",
                "circle",
                r#"<c:symbol val="circle""#,
            ),
            ("pie", "line", "markerSize", "9", r#"<c:size val="9""#),
            ("column", "line", "smooth", "true", r#"<c:smooth val="1""#),
            ("column", "line", "lineWidth", "4", r#"w="50800""#),
            (
                "column",
                "scatter",
                "scatterStyle",
                "smooth",
                r#"<c:scatterStyle val="smooth""#,
            ),
            ("pie", "column", "gridlines", "none", ""),
            ("funnel", "waterfall", "gridlines", "none", ""),
            ("treemap", "histogram", "gridlines", "none", ""),
        ] {
            let chart = file
                .add(
                    parent,
                    NewNode::wire("chart")
                        .prop(Key::wire("chartType"), from)
                        .prop(Key::wire("data"), "A:1,2"),
                )
                .unwrap();
            let suffix = if parse_variant(to).unwrap().kind.is_extended() {
                "Ex"
            } else {
                ""
            };
            let part = PackURI::new(&format!("/{folder}/charts/chart{suffix}1.xml")).unwrap();
            for fields in [
                [("ChArtType", to), (key, value)],
                [(key, value), ("TYPE", to)],
            ] {
                let mut item = BatchItem::new("set");
                item.path = Some(chart.path.to_string().into());
                item.props = Some(Props::from_wire(fields));
                let single = chart.file.apply_with(&item, &options).unwrap();
                assert!(single.value().warnings.is_empty(), "{format:?} {fields:?}");
                let batch = chart.file.batch_with([item], &options).unwrap();
                for changed in [single.file(), batch.file()] {
                    let bytes = changed.to_bytes().unwrap();
                    let package = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
                    let xml = std::str::from_utf8(package.get_part(&part).unwrap().blob()).unwrap();
                    let applied = if fragment.is_empty() {
                        !xml.contains("majorGridlines")
                    } else {
                        xml.contains(fragment)
                    };
                    assert!(applied, "{format:?} {from} {fields:?}: {xml}");
                }
            }
        }
    }
}
