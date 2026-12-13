//! Bind the differential formats of BIFF cell tests to their compiled
//! XLSB rules. A sheet can coalesce rules sharing the same range list.

use std::collections::BTreeMap;

use crate::error::Result;
use crate::report::{Category, Location, Reason, Recorder};
use crate::sheet::model::{self, CfRule, Color, Dxf, Pattern, Workbook};
use litchi_xlsb::Package;
use litchi_xlsb::conditional_formatting::edit::{DifferentialStyle, Underline};

fn rgb(color: &Color) -> Option<u32> {
    let Color::Rgb(color) = color else {
        return None;
    };
    Some(u32::from_be_bytes([0, color.r, color.g, color.b]))
}

fn style(dxf: &Dxf) -> Option<DifferentialStyle> {
    if dxf.border.is_some() || dxf.number_format.is_some() {
        return None;
    }
    let mut out = DifferentialStyle::default();
    if let Some(fill) = &dxf.fill {
        if fill.pattern != Pattern::Solid || fill.gradient {
            return None;
        }
        out.fill = Some(rgb(&fill.foreground)?);
    }
    if let Some(color) = &dxf.font_color {
        out.font_color = Some(rgb(color)?);
    }
    out.bold = dxf.bold;
    out.italic = dxf.italic;
    out.strike = dxf.strike;
    out.underline = dxf.underline.map(|u| match u {
        model::Underline::None => Underline::None,
        model::Underline::Single => Underline::Single,
        model::Underline::Double => Underline::Double,
        model::Underline::SingleAccounting => Underline::SingleAccounting,
        model::Underline::DoubleAccounting => Underline::DoubleAccounting,
    });
    Some(out)
}

struct Pending {
    ranges: Vec<String>,
    style: DifferentialStyle,
}

#[derive(Default)]
pub(in crate::sheet) struct Styles(BTreeMap<usize, BTreeMap<u32, Pending>>);

impl Styles {
    /// Preserve source order while the binary writer compiles the operands.
    /// Its priority is the one-based source rule position even when it
    /// refuses another rule on the same sheet.
    pub(in crate::sheet) fn prepare(
        book: &mut Workbook,
        recorder: &mut Recorder<'_>,
    ) -> Result<Self> {
        let mut styles = Self::default();
        for (sheet, tab) in book.sheets.iter_mut().enumerate() {
            for (index, format) in tab.conditional_formats.iter_mut().enumerate() {
                if format.style == Dxf::default()
                    || !matches!(format.rule, CfRule::CellIs { .. } | CfRule::Expression(_))
                {
                    continue;
                }
                let Some(style) = style(&format.style) else {
                    continue;
                };
                let Ok(priority) = u32::try_from(index + 1) else {
                    continue;
                };
                // BIFF DXFN has additional font and border options outside
                // the common projection. Strict conversion cannot assume
                // they have the same appearance.
                recorder.degraded(
                    Category::ConditionalFormatting,
                    Location::SheetObject { sheet, index },
                    Reason::Approximated,
                )?;
                let ranges = format.ranges.iter().map(model::Range::text).collect();
                styles
                    .0
                    .entry(sheet)
                    .or_default()
                    .insert(priority, Pending { ranges, style });
                format.style = Dxf::default();
            }
        }
        Ok(styles)
    }

    pub(in crate::sheet) fn apply(self, package: Package) -> Option<Package> {
        if self.0.is_empty() {
            return Some(package);
        }
        let mut edit = package.edit_conditional_formats().ok()?;
        for (sheet, mut pending) in self.0 {
            for (slot, mut group) in edit.formats(sheet).ok()?.into_iter().enumerate() {
                let mut changed = false;
                for rule in &mut group.rules {
                    let Some(item) = pending.remove(&rule.priority) else {
                        continue;
                    };
                    if group.ranges != item.ranges || rule.dxf_id.is_some() {
                        return None;
                    }
                    rule.dxf_id = Some(edit.add_differential(&item.style).ok()?);
                    changed = true;
                }
                if changed {
                    edit.set(sheet, slot, group).ok()?;
                }
            }
        }
        Some(edit.commit().ok()?.into_package())
    }
}
