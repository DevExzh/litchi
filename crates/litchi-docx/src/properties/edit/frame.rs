//! Splice only the frame attributes selected by this edit.
use super::{Change, Kind, Refusal, Sign, Unit, field, leaf, measured, optional};
use crate::properties::ParagraphFrame;

pub(super) fn changes(
    changes: &mut Vec<Change>,
    current: &Option<Box<ParagraphFrame>>,
    target: &Option<Box<ParagraphFrame>>,
) -> Result<(), Refusal> {
    field(changes, "framePr", current, target, |frame| {
        let empty = ParagraphFrame::default();
        let old = current.as_deref().unwrap_or(&empty);
        let mut plan = leaf([]);
        for (name, before, after, sign) in [
            ("w", old.width, frame.width, Sign::Unsigned),
            ("h", old.height, frame.height, Sign::Unsigned),
            ("x", old.x, frame.x, Sign::Signed),
            ("y", old.y, frame.y, Sign::Signed),
            (
                "hSpace",
                old.horizontal_space,
                frame.horizontal_space,
                Sign::Unsigned,
            ),
            (
                "vSpace",
                old.vertical_space,
                frame.vertical_space,
                Sign::Unsigned,
            ),
        ] {
            if before != after {
                let value = after.map(|v| measured(v.0, sign)).transpose()?;
                plan.attributes
                    .push(optional(name, Kind::Measure(Unit::Twips, sign), value));
            }
        }
        for (name, before, after) in [
            (
                "hAnchor",
                old.horizontal_anchor.map(|a| a.as_str()),
                frame.horizontal_anchor.map(|a| a.as_str()),
            ),
            (
                "vAnchor",
                old.vertical_anchor.map(|a| a.as_str()),
                frame.vertical_anchor.map(|a| a.as_str()),
            ),
            (
                "wrap",
                old.wrap.map(|w| w.as_str()),
                frame.wrap.map(|w| w.as_str()),
            ),
            (
                "dropCap",
                old.drop_cap.map(|d| d.as_str()),
                frame.drop_cap.map(|d| d.as_str()),
            ),
        ] {
            if before != after {
                plan.attributes
                    .push(optional(name, Kind::Exact, after.map(str::to_owned)));
            }
        }
        if old.lines != frame.lines {
            plan.attributes.push(optional(
                "lines",
                Kind::Integer,
                frame.lines.map(|n| n.to_string()),
            ));
        }
        for (index, name) in ["xAlign", "yAlign"].into_iter().enumerate() {
            if old.aligned[index] && !frame.aligned[index] {
                plan.attributes.push(optional(name, Kind::Exact, None));
            }
        }
        Ok(plan)
    })
}
