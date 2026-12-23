//! Sheet view and print properties of Excel binary worksheets.

use super::{Xlsb, features::filter_reference, node::SheetHandle};
use crate::{Result, value::Color};
use litchi_xlsb as xlsb;

impl SheetHandle {
    pub(super) fn settings(
        &self,
        file: &Xlsb,
        pos: usize,
        request: Option<&str>,
    ) -> Result<super::spec::print::Settings> {
        let sheet = self.sheet_settings(file, pos, request)?;
        super::spec::print::Settings::load(sheet, request, || {
            if !self.is_grid() {
                return Ok(Default::default());
            }
            Ok(match self {
                Self::Eager { .. } => self.eager()?.sheet_print_settings(pos)?,
                Self::Source { sheet, .. } => sheet.print_settings()?,
            })
        })
    }

    fn sheet_settings(
        &self,
        file: &Xlsb,
        pos: usize,
        request: Option<&str>,
    ) -> Result<crate::format::workbook::settings::Settings> {
        use crate::format::workbook::settings::{Settings, wants};
        use xlsb::sheet::FeatureSet;
        let mut out = Settings::default();
        if !self.is_grid() {
            return Ok(out);
        }
        let mut select = FeatureSet::empty();
        for (key, flag) in [
            ("freeze", FeatureSet::VIEW),
            ("zoom", FeatureSet::VIEW),
            ("autoFilter", FeatureSet::AUTO_FILTER),
            ("protect", FeatureSet::PROTECTION),
            ("tabColor", FeatureSet::TAB_COLOR),
        ] {
            if wants(request, key) {
                select |= flag;
            }
        }
        if !select.is_empty() {
            let features = self.features(select)?;
            if let Some(view) = features.view {
                out.view(&view);
            }
            out.filter = features.auto_filter.map(filter_reference);
            out.protected = features.protection.is_some_and(|p| p.locked);
            out.color = features.tab_color.and_then(|c| match c.color_type {
                xlsb::package::chartsheet::ColorType::Rgb => {
                    let [r, g, b, a] = c.rgba;
                    Some(Color::rgba(r, g, b, a))
                },
                xlsb::package::chartsheet::ColorType::Theme => {
                    Color::theme(crate::value::ThemeSlot::from_index(c.index.into())?)
                        .with_spreadsheet_tint(
                            f64::from(c.tint) / if c.tint < 0 { 32768.0 } else { 32767.0 },
                        )
                },
                _ => None,
            });
        }
        if wants(request, "printArea")
            && file.defined_names()?.iter().any(|name| {
                name.eq_ignore_ascii_case("Print_Area")
                    || name.eq_ignore_ascii_case("_xlnm.Print_Area")
            })
        {
            out.area = file
                .defined_name_entries()?
                .iter()
                .find(|n| {
                    n.built_in
                        && n.scope == Some(pos)
                        && (n.name.eq_ignore_ascii_case("Print_Area")
                            || n.name.eq_ignore_ascii_case("_xlnm.Print_Area"))
                })
                .and_then(|n| n.formula.as_deref())
                .map(crate::format::workbook::settings::area);
        }
        Ok(out)
    }
}
