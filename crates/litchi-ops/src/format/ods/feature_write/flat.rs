//! Check the parts of a flat rule the projected package edit would replace.
use super::super::{OdsOwner, core_error};
use super::{
    CfKey, CfKind, CfState, Code, DvState, Error, Ods, Props, Result, ValidationKey, error,
    features, sf,
};

fn unsupported(key: &str, reason: &'static str) -> Error {
    error(Code::UnsupportedProperty, reason).with_property_wire(key)
}

// A shared validation or a multi-rule format blocks every assignment to
// this target. Report the first remaining key on each warning-mode retry.
pub(super) fn blocked(file: &Ods, props: &Props<'_>, error: Error) -> Error {
    if file.flat_bytes().is_some()
        && error.code() == Code::UnsupportedCapability
        && error.property_wire().is_none()
        && let Some((key, _)) = props.iter().next()
    {
        return error
            .caused_by_argument(Code::UnsupportedProperty)
            .with_property_wire(key.as_str())
            .with_suggestion("edit the shared or multi-rule definition in Calc");
    }
    error
}

pub(super) fn condition(
    file: &Ods,
    state: &CfState,
    request: &super::CfRequest,
    props: &Props<'_>,
) -> Result<()> {
    if file.flat_bytes().is_none() {
        return Ok(());
    }
    let fields = &features::CF_TABLE;
    let kind = state.kind;
    for (key, _) in props.iter() {
        let supplied = key.as_str();
        if let Some(super::cf::Rule::ColorScale(scale)) = &state.graphic
            && scale.entries.len() < 2
        {
            return Err(unsupported(
                supplied,
                "the color scale needs at least two thresholds; repair the rule in Calc",
            ));
        }
        let applies = match fields.keys[(fields.resolve)(supplied)?] {
            CfKey::Operator | CfKey::Value => kind == CfKind::CellIs,
            CfKey::Value2 => {
                kind == CfKind::CellIs && request.operator.unwrap_or(state.operator) < 2
            },
            CfKey::Formula => kind == CfKind::Formula,
            CfKey::Text => matches!(kind, CfKind::Text(_)),
            CfKey::Rank | CfKey::Percent | CfKey::Bottom => kind == CfKind::TopN,
            CfKey::AboveAverage | CfKey::EqualAverage => kind == CfKind::AboveAverage,
            CfKey::Period => kind == CfKind::TimePeriod,
            CfKey::Color
            | CfKey::NegativeColor
            | CfKey::AxisColor
            | CfKey::AxisPosition
            | CfKey::MinLength
            | CfKey::MaxLength => kind == CfKind::DataBar,
            CfKey::ShowValue => matches!(kind, CfKind::DataBar | CfKind::IconSet),
            CfKey::Min | CfKey::Max => matches!(kind, CfKind::DataBar | CfKind::ColorScale),
            CfKey::MinColor | CfKey::MidColor | CfKey::MaxColor | CfKey::Midpoint => {
                kind == CfKind::ColorScale
            },
            CfKey::Iconset => kind == CfKind::IconSet,
            CfKey::Ref => true,
            _ => state.takes_style(),
        };
        if !applies {
            return Err(unsupported(
                supplied,
                "this property does not apply to the selected conditional rule",
            ));
        }
    }
    Ok(())
}

pub(super) fn format(
    file: &Ods,
    sheet: &str,
    index: usize,
    current: &features::CfFeature,
    props: &Props<'_>,
) -> Result<()> {
    if let OdsOwner::Flat(flat) = file.owner()
        && flat
            .format_has_extensions(sheet, index, &current.format)
            .map_err(core_error)?
        && let Some((key, _)) = props.iter().next()
    {
        return Err(unsupported(
            key.as_str(),
            "editing this conditional format would discard extensions; edit the rule in Calc",
        ));
    }
    Ok(())
}

pub(super) fn validation(file: &Ods, state: &DvState, props: &Props<'_>) -> Result<()> {
    if file.flat_bytes().is_none() {
        return Ok(());
    }
    let fields = &features::VALIDATION_TABLE;
    let comparison = !matches!(state.kind.as_str(), "none" | "list" | "custom");
    for (key, arg) in props.iter() {
        let supplied = key.as_str();
        let applies = match fields.keys[(fields.resolve)(supplied)?] {
            ValidationKey::Operator => comparison,
            ValidationKey::Formula1 => {
                state.kind != "none" || matches!(arg, crate::PropValue::Null)
            },
            ValidationKey::Formula2 => {
                (comparison && state.operator < 2) || matches!(arg, crate::PropValue::Null)
            },
            _ => true,
        };
        if !applies {
            return Err(unsupported(
                supplied,
                "this property does not apply to the selected validation condition",
            ));
        }
    }
    Ok(())
}

pub(super) fn messages(
    file: &Ods,
    held: &sf::Validation,
    before: &sf::ValidationSpec,
    after: &sf::ValidationSpec,
    props: &Props<'_>,
) -> Result<()> {
    let OdsOwner::Flat(flat) = file.owner() else {
        return Ok(());
    };
    if before.help == after.help && before.error == after.error {
        return Ok(());
    }
    let (help, error) = flat
        .validation_message_extensions(held, before)
        .map_err(core_error)?;
    let fields = &features::VALIDATION_TABLE;
    for (key, _) in props.iter() {
        let supplied = key.as_str();
        let lost = match fields.keys[(fields.resolve)(supplied)?] {
            ValidationKey::ShowInput | ValidationKey::PromptTitle | ValidationKey::Prompt => {
                help && before.help != after.help
            },
            ValidationKey::ShowError
            | ValidationKey::ErrorTitle
            | ValidationKey::Error
            | ValidationKey::ErrorStyle => error && before.error != after.error,
            _ => false,
        };
        if lost {
            return Err(unsupported(
                supplied,
                "editing this validation message would discard its markup; edit the message in Calc",
            ));
        }
    }
    Ok(())
}
