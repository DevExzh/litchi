//! Sheet view and print properties of Excel binary worksheets.

use super::spec::print;
use super::{Xlsb, features::filter_reference, node::SheetHandle};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Entry, Table};
use crate::{Code, Result, value::Color};
use litchi_xlsb::{self as xlsb, sheet::FeatureSet};

pub(crate) static TABLE: Table<usize, 10, 0> = {
    let mut entries = [Entry::read(print::DETAILS[0]); 10];
    let mut i = 0;
    while i < print::LAYOUT.len() {
        entries[i] = print::LAYOUT[i];
        i += 1;
    }
    entries[8] = Entry {
        access: Access::Set(8),
        constraint: Constraint::Int {
            min: 0,
            max: 2_147_483_646,
        },
        ..Entry::read(print::DETAILS[0])
    };
    entries[9] = Entry {
        access: Access::Set(9),
        ..Entry::read(print::DETAILS[1])
    };
    Table::new(entries, [])
};

pub(super) static PROPS: [PropSpec; 17] = {
    let mut props = [print::DETAILS[0]; 17];
    let writable = TABLE.readable();
    let mut i = 0;
    while i < props.len() {
        props[i] = if i < writable.len() {
            writable[i]
        } else {
            print::DETAILS[i - print::LAYOUT.len()]
        };
        i += 1;
    }
    props
};

pub(crate) struct Settings {
    common: print::Settings,
    details: Details,
}

#[derive(Default)]
struct Details {
    display: Option<[bool; 2]>,
    page: Option<xlsb::PageSetup>,
    breaks: xlsb::page_breaks::PageBreaks,
    password_hash: Option<u16>,
    strong: Option<xlsb::sheet::StrongProtection>,
}

fn ids(breaks: &[xlsb::page_breaks::Break]) -> Option<Value<'static>> {
    use std::fmt::Write;
    let mut ids = String::new();
    for b in breaks {
        if !ids.is_empty() {
            ids.push(',');
        }
        write!(ids, "{}", b.id).ok()?;
    }
    (!ids.is_empty()).then(|| Value::Text(ids.into()))
}

/// BrtWsProp alone fits to a single page ([MS-XLSB] 2.4.875).
pub(super) fn fit_dimensions(page: &xlsb::PageSetup) -> Option<(u32, u32)> {
    page.fit_to_page
        .then_some((page.fit_width.unwrap_or(1), page.fit_height.unwrap_or(1)))
}

impl Settings {
    pub(super) fn value(&self, index: usize) -> Option<Value<'static>> {
        use base64::{Engine, engine::general_purpose::STANDARD};
        let Some(i) = index.checked_sub(print::SHEET.len()) else {
            return self.common.value(index);
        };
        let d = &self.details;
        let page = d.page.as_ref();
        Some(match i {
            0 | 1 => Value::Bool(d.display?[i]),
            2..=7 => {
                let m = page?.margins?;
                let v = [m.left, m.right, m.top, m.bottom, m.header, m.footer][i - 2];
                if !(0.0..49.0).contains(&v) {
                    return None;
                }
                Value::Number(v)
            },
            8 => Value::Int(page?.paper_size.filter(|&n| n < i32::MAX as u32)?.into()),
            9 => {
                let (w, h) = fit_dimensions(page?)?;
                if w.max(h) > 32767 {
                    return None;
                }
                Value::Text(format!("{w}x{h}").into())
            },
            10 => return ids(&d.breaks.rows),
            11 => return ids(&d.breaks.columns),
            12 => Value::Text(format!("{:04X}", d.password_hash?).into()),
            13 => Value::Text(d.strong.as_ref()?.algorithm.clone().into()),
            14 => Value::Text(STANDARD.encode(&d.strong.as_ref()?.hash).into()),
            15 => Value::Text(STANDARD.encode(&d.strong.as_ref()?.salt).into()),
            16 => Value::Int(d.strong.as_ref()?.spin_count.into()),
            _ => return None,
        })
    }
}

impl SheetHandle {
    pub(super) fn settings(
        &self,
        file: &Xlsb,
        pos: usize,
        request: Option<&str>,
        omitted: Option<&mut bool>,
    ) -> Result<Settings> {
        let mut details = Details::default();
        let dump = omitted.is_some();
        let sheet = self.sheet_settings(file, pos, request, &mut details, omitted)?;
        let common = print::Settings::load(sheet, request, || {
            if dump || !self.is_grid() {
                return Ok(Default::default());
            }
            Ok(match self {
                Self::Eager { .. } => self.eager()?.sheet_print_settings(pos)?,
                Self::Source { sheet, .. } => sheet.print_settings()?,
            })
        })?;
        Ok(Settings { common, details })
    }

    fn sheet_settings(
        &self,
        file: &Xlsb,
        pos: usize,
        request: Option<&str>,
        details: &mut Details,
        omitted: Option<&mut bool>,
    ) -> Result<crate::format::workbook::settings::Settings> {
        use crate::format::workbook::settings::{Settings, wants};
        let mut out = Settings::default();
        if !self.is_grid() {
            return Ok(out);
        }
        let mut select = FeatureSet::empty();
        for (key, flag) in [
            ("gridlines", FeatureSet::VIEW),
            ("headings", FeatureSet::VIEW),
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
        if let Some(key) = request {
            if key == "passwordHash" || key.starts_with("protection.") {
                select |= FeatureSet::PROTECTION;
            } else if key.starts_with("margin.") || matches!(key, "paperSize" | "fitToPage") {
                select |= FeatureSet::PAGE_SETUP;
            } else if matches!(key, "rowBreaks" | "colBreaks") {
                select |= FeatureSet::PAGE_BREAKS;
            }
        }
        let dump = omitted.is_some();
        if dump {
            select.remove(FeatureSet::PROTECTION);
            select.insert(FeatureSet::SETUP_PRESENCE);
        }
        if !select.is_empty() {
            // Reuse the auto-filter layout scan. On damaged optional content,
            // retain the existing sheet properties and any intact collection.
            let features = if dump || request.is_some() {
                self.features(select)?
            } else {
                let page = FeatureSet::PAGE_SETUP;
                let breaks = FeatureSet::PAGE_BREAKS;
                match self.features(select | page | breaks) {
                    Err(e)
                        if matches!(e.code(), Code::CorruptFile | Code::UnsupportedCapability) =>
                    {
                        let mut f = self.features(select)?;
                        f.page_setup = self.features(page).ok().and_then(|v| v.page_setup);
                        f.page_breaks = self
                            .features(breaks)
                            .map(|v| v.page_breaks)
                            .unwrap_or_default();
                        f
                    },
                    result => result?,
                }
            };
            if let Some(skipped) = omitted {
                *skipped = features.has_setup
                    || features
                        .view
                        .as_ref()
                        .is_some_and(|v| !v.display.grid_lines || !v.display.row_column_headers);
            }
            details.page = features.page_setup;
            details.breaks = features.page_breaks;
            details.password_hash = features.protection.and_then(|p| p.password_hash);
            details.strong = features.strong_protection;
            if select.contains(FeatureSet::VIEW) {
                let view = features.view.unwrap_or_default();
                details.display = Some([view.display.grid_lines, view.display.row_column_headers]);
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
        if !dump
            && wants(request, "printArea")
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
