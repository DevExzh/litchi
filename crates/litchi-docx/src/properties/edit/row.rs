//! Direct row dimensions, independent of any table-property exceptions.
use super::{Change, Kind, Refusal, Row, field, layout, single_value};
use crate::properties::{Twips, Width};

pub(super) fn dimensions(
    current: &Row,
    target: &Row,
    strict: bool,
    changes: &mut Vec<Change>,
) -> Result<(), Refusal> {
    super::conditional(
        changes,
        current.conditional_style,
        target.conditional_style,
        strict,
    )?;
    for (name, old, new) in [
        ("gridBefore", current.grid_before, &target.grid_before),
        ("gridAfter", current.grid_after, &target.grid_after),
    ] {
        field(changes, name, &old, new, |n| {
            Ok(single_value(Kind::Integer, n.to_string()))
        })?;
    }
    for (name, old, new) in [
        ("wBefore", current.width_before, &target.width_before),
        ("wAfter", current.width_after, &target.width_after),
    ] {
        field(changes, name, &old, new, |w| {
            if matches!(w, Width::Percent(..0) | Width::Twips(Twips(..0))) {
                return Err(Refusal::InvalidPropertyValue);
            }
            Ok(layout::width_plan(*w, strict))
        })?;
    }
    Ok(())
}

// Clearing a scalar removes the whole element. Refuse to discard children
// or attributes that the property readers do not own.
pub(super) fn check_clear(
    context: &super::Context<'_>,
    node: &super::Node,
    local: &'static str,
) -> Result<(), super::SpliceError> {
    let allowed: &[&str] = match local {
        "vMerge" | "hMerge" | "gridBefore" | "gridAfter" | "tblHeader" | "cantSplit" | "hidden"
        | "tblStyle" => &["val"],
        "trHeight" => &["val", "hRule"],
        "wBefore" | "wAfter" | "tblCellSpacing" => &["w", "type"],
        "framePr" => &[
            "w", "h", "x", "y", "hSpace", "vSpace", "hAnchor", "vAnchor", "wrap", "dropCap",
            "lines",
        ],
        "cnfStyle" => &crate::properties::conditional::FLAGS,
        "shd" => &[
            "val",
            "color",
            "themeColor",
            "themeTint",
            "themeShade",
            "fill",
            "themeFill",
            "themeFillTint",
            "themeFillShade",
        ],
        _ => return Ok(()),
    };
    let content = &context.xml[node.tag_end..node.end];
    if (!node.empty && !content.trim_ascii_start().starts_with(b"</"))
        || super::element_attributes(context, node.start)?
            .iter()
            .any(|(name, _)| {
                name.as_deref().is_none_or(|n| {
                    !(allowed.iter().any(|k| k.as_bytes() == n)
                        || local == "cnfStyle" && n == b"val")
                })
            })
    {
        return Err(crate::Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedProperty,
            local,
            "clearing this property would remove unrecognized XML",
        )
        .into());
    }
    Ok(())
}
