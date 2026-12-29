//! Worksheet view and page properties.
use super::{Cow, Label, Value};
use litchi_xls::sheet_features::{SheetSettings, edit::PrintSettings};
pub(super) fn value(
    settings: &SheetSettings,
    print: &PrintSettings,
    index: usize,
) -> Option<Value<'static>> {
    match index {
        3 => settings
            .frozen_panes
            .map(|(x, y)| Value::Text(Cow::Owned(Label::cell(x.into(), y.into()).as_str().into()))),
        4 => settings.protected.then_some(Value::Bool(true)),
        5 => settings
            .zoom
            .filter(|&z| z != 100)
            .map(|z| Value::Int(i64::from(z))),
        6 => settings.right_to_left.then_some(Value::Token("rtl")),
        7 => settings.gridlines_hidden.then_some(Value::Bool(false)),
        8 => settings.headings_hidden.then_some(Value::Bool(false)),
        9 => {
            let (first, rest) = print.areas.split_first()?;
            let mut value = super::super::features::area_label(*first);
            for area in rest {
                value.push(',');
                value.push_str(&super::super::features::area_label(*area));
            }
            Some(Value::Text(value.into()))
        },
        10 => print
            .rows
            .map(|(a, b)| Value::Text(format!("{}:{}", u32::from(a) + 1, u32::from(b) + 1).into())),
        11 => print.columns.map(|(a, b)| {
            Value::Text(
                format!(
                    "{}:{}",
                    Label::column(a.into()).as_str(),
                    Label::column(b.into()).as_str()
                )
                .into(),
            )
        }),
        12 if !print.header.is_empty() => Some(Value::Text(print.header.clone().into())),
        13 if !print.footer.is_empty() => Some(Value::Text(print.footer.clone().into())),
        super::super::spec::TAB_COLOR => print.tab_color.map(super::super::style::color),
        super::super::spec::AUTO_FILTER => settings
            .auto_filter
            .map(|area| Value::Text(super::super::features::area_label(area).into())),
        _ => None,
    }
}
