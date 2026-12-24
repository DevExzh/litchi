use super::*;
use crate::conditional_formatting::{Bar, Bar14, Color, Rule, RuleMetadata, RuleType, Value};
use crate::data_validation::RecordKind;
use crate::page_setup::PageSetup;
use crate::raw::Limits;
use crate::sparkline::SparklineType;

#[test]
fn worksheet_record_order_separates_classic_rules_from_extensions() {
    let mut sheet = Worksheet::new("Data");
    sheet.set_page_setup(PageSetup::default());
    sheet.set_header_footer(Some("Header"), None).unwrap();
    sheet.add_hyperlink(Hyperlink::new(0, 0, 0, 0, "rId1".into()));
    sheet
        .set_sparkline_groups(authored_sparkline_groups(&[SparklineType::Line]))
        .unwrap();
    let mut extended = Validation::new(0, "B2".into());
    extended.record_kind = RecordKind::Extension14;
    sheet.add_data_validation(extended);
    sheet.add_data_validation(Validation::new(0, "A1".into()));

    let mut cf = Formatting::new_extension14(vec!["B1:B5".into()]);
    let mut rule = Rule::new(RuleType::DataBar, 1);
    rule.extension14 = Some(RuleMetadata {
        priority: 1,
        unused: 0,
        guid: [1; 16],
        guid_present: true,
        linked_classic_priority: None,
    });
    rule.data_bar14 = Some(Bar14::new(
        Value::new(8, None),
        Value::new(9, None),
        Color::from_argb(0xff44_72c4),
    ));
    cf.add_rule(rule);
    sheet.add_conditional_formatting(cf);
    let mut cf = Formatting::new(vec!["A1:A5".into()]);
    let mut rule = Rule::new(RuleType::DataBar, 2);
    rule.data_bar = Some(Bar::new(
        Value::new(2, None),
        Value::new(3, None),
        0xff44_72c4,
    ));
    cf.add_rule(rule);
    sheet.add_conditional_formatting(cf);

    let mut bytes = Vec::new();
    sheet
        .write(
            &mut Encoder::new(&mut bytes, Limits::DEFAULT),
            &mut crate::writer::SharedStringsWriter::new(),
        )
        .unwrap();
    let layout = crate::part_edit::SheetLayout::scan_with_limits(&bytes, Limits::DEFAULT).unwrap();
    let kinds: Vec<_> = layout.units.iter().map(|unit| unit.kind).collect();
    assert_eq!(
        kinds,
        [
            kind::BEGIN_COND_FORMATTING,
            kind::BEGIN_D_VALS,
            kind::H_LINK,
            kind::PAGE_SETUP,
            kind::BEGIN_HEADER_FOOTER,
            kind::FRT_BEGIN,
            kind::FRT_BEGIN,
            kind::FRT_BEGIN,
        ]
    );
    let first: Vec<_> = layout
        .units_of(kind::FRT_BEGIN)
        .map(|unit| {
            Records::new(&bytes[unit.span.clone()], Limits::DEFAULT)
                .nth(1)
                .unwrap()
                .unwrap()
                .kind()
        })
        .collect();
    assert_eq!(
        first,
        [
            kind::BEGIN_COND_FORMATTINGS,
            kind::BEGIN_D_VALS14,
            kind::BEGIN_SPARKLINE_GROUPS
        ]
    );
}
