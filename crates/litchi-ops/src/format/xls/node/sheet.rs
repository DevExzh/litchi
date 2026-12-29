//! Worksheet view and page properties.
use super::super::spec;
use super::{Cow, Format, Item, Label, Node, Props, Result, SHEET_PROPS, Sheet, Source, Value};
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
        spec::TAB_COLOR => print.tab_color.map(super::super::style::color),
        spec::AUTO_FILTER => settings
            .auto_filter
            .map(|area| Value::Text(super::super::features::area_label(area).into())),
        spec::ROW_HEIGHT => Some(Value::Length(crate::value::Length::from_twips(i32::from(
            print.default_row_height?,
        )))),
        spec::COL_WIDTH => Value::number(f64::from(print.default_column_width?) / 256.0),
        spec::ALTERNATE.. => Some(Value::Text(
            super::super::page_text::value(print, index)?
                .to_owned()
                .into(),
        )),
        _ => None,
    }
}

impl Node<'_> {
    pub(super) fn sheet_props(&self, sheet: &Sheet<'_>) -> Result<Props<'static>> {
        let (settings, print) = sheet
            .handle
            .is_grid()
            .then(|| self.file.owner().sheet_settings_with_print(sheet.position))
            .transpose()?
            .unwrap_or_default();
        Ok(Props::Sheet {
            name: sheet.handle.name().to_owned(),
            visibility: sheet.handle.visibility(),
            settings,
            print,
        })
    }

    /// Omit derived section strings and keep the font's automatic row height.
    pub(crate) fn dump_sheet_props(&self) -> Result<(Format<'_>, bool)> {
        self.file.finish(|| {
            let Item::Sheet(sheet) = &self.item else {
                return Ok((self.props_unfenced()?, false));
            };
            let mut props = self.sheet_props(sheet)?;
            let mut unreadable = false;
            if let Props::Sheet { print, .. } = &mut props {
                if print.automatic_height {
                    print.default_row_height = None;
                }
                unreadable = print.unreadable_text;
            }
            Ok((
                Format::new(&SHEET_PROPS[..spec::SECTIONS], Source::Xls(props)),
                unreadable,
            ))
        })
    }
}
