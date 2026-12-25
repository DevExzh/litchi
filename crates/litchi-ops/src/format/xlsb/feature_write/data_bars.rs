//! Negative color, axis and direction of XLSB data bars.

use super::{
    Arg, BarStyle, CfKey, CfKind, CfRequest, Code, Commit, Feature, FeatureEdit as _, FileFormat,
    Props, Result, SemanticLimits, Xlsb, appearance, authored, error, features, invalid,
};
use crate::format::xlsb::features::Data;
use crate::registry::Access;
use litchi_xlsb as xlsb;
use litchi_xlsb::conditional_formatting::{AxisPosition14, Direction14, RuleType};

pub(super) fn assign(
    style: &mut BarStyle,
    key: CfKey,
    name: &'static str,
    arg: &Arg,
) -> Result<()> {
    let text = || arg.text().unwrap_or_default();
    match key {
        CfKey::AxisPosition => {
            style.position = Some(match text().as_str() {
                "automatic" => AxisPosition14::Automatic,
                "middle" => AxisPosition14::Midpoint,
                "none" => AxisPosition14::None,
                _ => return Err(invalid(name, "expected automatic, middle or none")),
            });
        },
        CfKey::Direction => {
            style.direction = Some(match text().as_str() {
                "context" => Direction14::Context,
                "leftToRight" => Direction14::LeftToRight,
                "rightToLeft" => Direction14::RightToLeft,
                _ => {
                    return Err(invalid(
                        name,
                        "expected context, leftToRight or rightToLeft",
                    ));
                },
            });
        },
        _ => {
            let Arg::Color(color) = arg else {
                return Err(invalid(name, "expected an RGB color"));
            };
            let crate::value::Base::Rgb(rgb) = color.base() else {
                return Err(invalid(name, "expected an RGB color"));
            };
            if !color.transforms().is_empty() || rgb.alpha() != 255 {
                return Err(invalid(name, "expected an opaque RGB color"));
            }
            let value = Some(u32::from_be_bytes([0, rgb.red(), rgb.green(), rgb.blue()]));
            if key == CfKey::NegativeColor {
                style.negative = value;
            } else {
                style.axis = value;
            }
        },
    }
    Ok(())
}

/// Only a data bar takes these settings.
pub(super) fn check(request: &CfRequest, kind: CfKind) -> Result<()> {
    if request.bar != BarStyle::default() && kind != CfKind::DataBar {
        return Err(invalid("type", "these settings require a data bar"));
    }
    Ok(())
}

impl Xlsb {
    pub(super) fn set_bar_style(
        &self,
        sheet: usize,
        feature: &Feature,
        props: &Props<'_>,
        style: BarStyle,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        for (key, _) in props.iter() {
            let (_, entry) = features::CF_TABLE.resolve(key.as_str())?;
            if !matches!(
                entry.access,
                Access::SetAndAdd(
                    CfKey::NegativeColor
                        | CfKey::AxisColor
                        | CfKey::AxisPosition
                        | CfKey::Direction
                )
            ) {
                return Err(error(
                    Code::InvalidArgument,
                    "set data-bar styling separately from classic rule properties",
                ));
            }
        }
        appearance::check_staged(props, size_of::<BarStyle>(), limits, FileFormat::Xlsb)?;
        if let Data::Cf(cf) = &feature.data
            && cf
                .formatting
                .rules
                .first()
                .is_none_or(|rule| rule.rule_type != RuleType::DataBar)
        {
            let refused = error(
                Code::UnsupportedProperty,
                "the conditional format is not a data bar",
            );
            return Err(match props.iter().next() {
                Some((key, _)) => refused.with_property_wire(key.as_str()),
                None => refused,
            });
        }
        self.edit_formats(limits, &mut |edit| {
            edit.set_bar_style(sheet, feature.index as usize, style)
                .map(drop)
                .map_err(authored)
        })
    }

    /// Publish one edit of the conditional formats.
    #[inline(never)]
    pub(super) fn edit_formats(
        &self,
        limits: &SemanticLimits,
        change: &mut dyn FnMut(&mut xlsb::conditional_formatting::edit::Edit) -> Result<()>,
    ) -> Result<Commit> {
        let editor = self.editor_for_write()?;
        let mut edit =
            xlsb::conditional_formatting::edit::Edit::open(&editor, limits.max_snapshot_bytes())?;
        change(&mut edit)?;
        self.publish(edit, 1, limits.max_snapshot_bytes())
    }
}
