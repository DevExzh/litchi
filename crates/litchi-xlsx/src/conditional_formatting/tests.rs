//! Regression tests for the conditional-formatting model and codec.

use super::codec::capture_conditional_formatting;
use super::*;

use crate::color::Rgb;
use litchi_opc::PackURI;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;

use std::mem::size_of;

fn fixture(relative: &str, sheet: u32) -> (Vec<Differential>, Vec<Formatting>) {
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let package = litchi_opc::phys_pkg::OwnedPhysPkgReader::open(
        root.join(relative),
        litchi_opc::SourceLimits::default(),
    )
    .unwrap_or_else(|error| panic!("failed to open {relative}: {error}"));
    let styles_uri = PackURI::new("/xl/styles.xml").expect("valid styles URI");
    let styles_bytes = package
        .blob_for(&styles_uri)
        .unwrap_or_else(|error| panic!("failed to read styles in {relative}: {error}"));
    let differential_formats = parse_differential_formats(&styles_bytes)
        .unwrap_or_else(|error| panic!("failed to parse styles in {relative}: {error}"));
    let sheet_uri =
        PackURI::new(format!("/xl/worksheets/sheet{sheet}.xml")).expect("valid sheet URI");
    let sheet_bytes = package
        .blob_for(&sheet_uri)
        .unwrap_or_else(|error| panic!("failed to read sheet1 in {relative}: {error}"));
    let values = parse_conditional_formattings(&sheet_bytes, differential_formats.len())
        .unwrap_or_else(|error| {
            panic!("failed to parse conditional formatting in {relative}: {error}")
        });
    (differential_formats, values)
}

#[test]
fn parses_core_payloads_and_differential_reference() {
    let xml=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1:A3 C1"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color theme="2" tint="0.5"/></colorScale></cfRule><cfRule type="cellIs" priority="2" dxfId="0" operator="between" stopIfTrue="1"><formula>1</formula><formula><![CDATA[2]]></formula></cfRule></conditionalFormatting></worksheet>"#;
    let values = parse_conditional_formattings(xml, 1).unwrap();
    assert_eq!(values[0].ranges.len(), 2);
    assert_eq!(values[0].rules.len(), 2);
    assert_eq!(values[0].rules[1].formulas.as_slice(), ["1", "2"]);
    assert!(values[0].rules[1].stop_if_true);
    let encoded=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>$B$3&gt;5</formula></cfRule></conditionalFormatting></worksheet>"#;
    let captured = capture_conditional_formatting(encoded).unwrap();
    assert!(
        String::from_utf8_lossy(&captured[0].bytes).contains("&gt;"),
        "first capture was {:?}",
        String::from_utf8_lossy(&captured[0].bytes)
    );
    let values = parse_conditional_formattings(encoded, 0).unwrap();
    assert_eq!(values[0].rules[0].formulas.as_slice(), ["$B$3>5"]);
    let extension=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="futureThing"><x14:futurePayload/></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></worksheet>"#;
    assert!(parse_conditional_formattings(extension, 0).is_err());
}

#[test]
fn fixed_domains_are_compact_exact_and_strict() {
    assert_eq!(size_of::<Kind>(), 1);
    assert_eq!(size_of::<Operator>(), 1);
    assert_eq!(size_of::<ValueKind>(), 1);
    assert_eq!(size_of::<Period>(), 1);
    assert_eq!(size_of::<Direction>(), 1);
    assert_eq!(size_of::<Axis>(), 1);
    assert_eq!(size_of::<ColorRole>(), 1);
    assert_eq!(size_of::<IconSet>(), 1);
    assert_eq!(size_of::<IconSet14>(), 1);

    assert_eq!("cellIs".parse::<Kind>(), Ok(Kind::CellIs));
    assert_eq!("between".parse::<Operator>(), Ok(Operator::Between));
    assert_eq!("last7Days".parse::<Period>(), Ok(Period::Last7Days));
    assert_eq!(
        "rightToLeft".parse::<Direction>(),
        Ok(Direction::RightToLeft)
    );
    assert_eq!("middle".parse::<Axis>(), Ok(Axis::Middle));
    assert_eq!(
        "negativeFillColor".parse::<ColorRole>(),
        Ok(ColorRole::NegativeFill)
    );
    assert_eq!("5Rating".parse::<IconSet>(), Ok(IconSet::FiveRating));
    assert_eq!("3Stars".parse::<IconSet14>(), Ok(IconSet14::ThreeStars));
    assert!("futureThing".parse::<Kind>().is_err());
    assert!("3Stars".parse::<IconSet>().is_err());
    assert!("FF00Aa10".parse::<Rgb>().is_ok());
    assert!("00AA10".parse::<Rgb>().is_err());
}

#[test]
fn office_2010_icon_sets_are_distinct_from_core_sets() {
    let x14 = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="iconSet"><x14:iconSet iconSet="3Stars"><x14:cfvo type="autoMin"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="autoMax"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></worksheet>"#;
    let values = parse_conditional_formattings(x14, 0).unwrap();
    let Some(Payload::IconSet14(icons)) = &values[0].rules[0].payload else {
        panic!("expected a typed Office 2010 icon set")
    };
    assert_eq!(icons.set, IconSet14::ThreeStars);
    assert_eq!(icons.thresholds.len(), 3);
    assert_eq!(icons.thresholds[0].kind, ValueKind::AutoMin);
    assert_eq!(icons.thresholds[0].formula.as_deref(), Some("0"));

    let core = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1:A3"><cfRule type="iconSet" priority="1"><iconSet iconSet="3Stars"><cfvo type="min"/><cfvo type="percent" val="33"/><cfvo type="max"/></iconSet></cfRule></conditionalFormatting></worksheet>"#;
    assert!(parse_conditional_formattings(core, 0).is_err());

    let core_auto = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1:A3"><cfRule type="iconSet" priority="1"><iconSet iconSet="3Arrows"><cfvo type="autoMin"/><cfvo type="percent" val="33"/><cfvo type="max"/></iconSet></cfRule></conditionalFormatting></worksheet>"#;
    assert!(parse_conditional_formattings(core_auto, 0).is_err());
}

#[test]
fn rejects_malformed_and_dangerous_content() {
    let duplicate=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"/></conditionalFormatting><conditionalFormatting sqref="B1"><cfRule type="expression" priority="1"/></conditionalFormatting></worksheet>"#;
    assert!(parse_conditional_formattings(duplicate, 0).is_err());
    let dangling=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1" dxfId="2"/></conditionalFormatting></worksheet>"#;
    assert!(parse_conditional_formattings(dangling, 0).is_err());
    assert!(parse_conditional_formattings(br#"<!DOCTYPE x><worksheet/>"#, 0).is_err());
}

#[test]
fn parses_poi_and_libreoffice_conditional_formatting_fixtures() {
    let fixtures = [
        (
            "test-data/ooxml/xlsx/NewStyleConditionalFormattings.xlsx",
            1,
        ),
        ("test-data/ooxml/xlsx/test_conditional_formatting.xlsx", 1),
        (
            "test-data/ooxml/xlsx/conditional_formatting_multiple_ranges.xlsx",
            1,
        ),
        ("test-data/ooxml/xlsx/conditional_fmt_origin.xlsx", 1),
        ("test-data/ooxml/xlsx/conditional_fmt_checkpriority.xlsx", 1),
        (
            "test-data/poi/test-data/spreadsheet/ConditionalFormattingSamples.xlsx",
            2,
        ),
        (
            "test-data/poi/test-data/spreadsheet/61060-conditional-number-formatting.xlsx",
            1,
        ),
    ];
    let mut parsed = Vec::new();
    for (relative, sheet) in fixtures {
        let value = fixture(relative, sheet);
        assert!(
            !value.1.is_empty(),
            "no conditional formatting in {relative}"
        );
        parsed.push(value);
    }

    assert!(
        parsed[0]
            .1
            .iter()
            .flat_map(|value| &value.rules)
            .any(|rule| matches!(
                rule.payload,
                Some(
                    Payload::ColorScale(_)
                        | Payload::DataBar(_)
                        | Payload::IconSet(_)
                        | Payload::IconSet14(_)
                )
            ))
    );
    let formulas: Vec<_> = parsed[1]
        .1
        .iter()
        .flat_map(|value| &value.rules)
        .flat_map(|rule| &rule.formulas)
        .map(String::as_str)
        .collect();
    assert!(
        formulas.iter().any(|formula| formula.contains("$B$3>5")),
        "opaque formulas were {formulas:?}"
    );
    assert!(parsed[2].1.iter().any(|value| value.ranges.len() >= 3));
    assert!(
        parsed[2]
            .1
            .iter()
            .flat_map(|value| &value.rules)
            .flat_map(|rule| &rule.formulas)
            .any(|formula| formula.contains("B2"))
    );
    assert!(
        parsed[3]
            .1
            .iter()
            .flat_map(|value| &value.rules)
            .flat_map(|rule| &rule.formulas)
            .any(|formula| formula == "NOT(ISERROR(SEARCH(\"BAC\",B1)))")
    );
    let mut priorities: Vec<_> = parsed[4]
        .1
        .iter()
        .flat_map(|value| &value.rules)
        .filter_map(|rule| rule.priority)
        .collect();
    priorities.sort_unstable();
    assert!(priorities.windows(2).all(|pair| pair[0] < pair[1]));
    assert!(!parsed[5].0.is_empty());
    assert!(
        parsed[6]
            .0
            .iter()
            .any(|format| format.number_format.is_some())
    );
}

/// Every name in `markup` that does not resolve the way it resolves in the part
/// the fragment was cut from: an element whose name reaches no namespace at
/// all, or a prefixed name whose prefix has no declaration in the fragment.
///
/// A fragment cut out of a processed part has to carry the declarations it
/// inherits, so this is empty for the markup the accessors publish.
fn unresolved_names(markup: &[u8]) -> Vec<String> {
    let mut reader = NsReader::from_reader(markup);
    let mut unresolved = Vec::new();
    loop {
        let event = reader.read_event().unwrap().into_owned();
        let resolver = reader.resolver().clone();
        let (namespace, event) = resolver.resolve_event(event);
        match event {
            Event::Start(element) | Event::Empty(element) => {
                if !matches!(namespace, ResolveResult::Bound(_)) {
                    unresolved.push(String::from_utf8_lossy(element.name().as_ref()).into_owned());
                }
                for attribute in element.attributes() {
                    let attribute = attribute.unwrap();
                    if matches!(
                        resolver.resolve_attribute(attribute.key).0,
                        ResolveResult::Unknown(_)
                    ) {
                        unresolved
                            .push(String::from_utf8_lossy(attribute.key.as_ref()).into_owned());
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    unresolved
}

#[test]
fn retained_differential_markup_resolves_standalone() {
    let styles = concat!(
        r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" "#,
        r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
        r#"xmlns:p="urn:payload"><dxfs count="1"><dxf><font><p:hint p:v="1"/></font>"#,
        r#"<extLst><ext uri="urn:test"><p:payload/></ext></extLst></dxf></dxfs></styleSheet>"#,
    )
    .as_bytes();
    let values = parse_differential_formats(styles).unwrap();
    let value = &values[0];
    for markup in [
        value.raw_xml(),
        value.font.as_ref().unwrap().raw_xml(),
        value.extensions[0].raw_xml(),
    ] {
        assert!(
            unresolved_names(markup).is_empty(),
            "{}",
            String::from_utf8_lossy(markup)
        );
        assert!(
            String::from_utf8_lossy(markup)
                .contains(r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#)
        );
    }
    assert!(String::from_utf8_lossy(value.raw_xml()).contains(r#"xmlns:p="urn:payload""#));
}

#[test]
fn styles_that_end_inside_a_format_are_refused() {
    let whole = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dxfs count="1"><dxf><font><b/></font></dxf></dxfs></styleSheet>"#;
    assert_eq!(
        parse_differential_formats(whole.as_bytes()).unwrap().len(),
        1
    );
    let start = whole.find("<dxfs").unwrap();
    for end in start + 5..whole.find("</dxfs").unwrap() + 7 {
        assert!(
            parse_differential_formats(&whole.as_bytes()[..end]).is_err(),
            "{end}"
        );
    }
}
