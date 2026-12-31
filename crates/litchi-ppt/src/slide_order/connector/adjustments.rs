//! Preserve a preset's handles as its parent stretches. PowerPoint
//! expresses some distances as a fraction of the shorter logical side,
//! while OfficeArt stores each handle along one axis of a 21600-unit box.
use crate::Anchor;
use crate::odraw::{self, Shape, prop::Id};
use crate::slide_order::{DrawingChange, Error, Refusal, Result};

const END: i32 = 21600;
const MID: i32 = END / 2;

// (slot, axis, origin, default distance). The sign identifies the end
// from which PowerPoint measures the handle. The shaft and the head of
// a callout, for example, use different axes.
fn handles(kind: u16) -> Option<&'static [(u16, usize, i32, i32)]> {
    Some(match kind {
        7 | 9 | 66 => &[(0, 0, 0, 5400)],
        13 | 15 | 55 | 94 => &[(0, 0, END, -5400)],
        22 | 68 => &[(0, 1, 0, 5400)],
        67 => &[(0, 1, END, -5400)],
        69 => &[(0, 0, 0, 4320)],
        70 => &[(1, 1, 0, 4320)],
        77 => &[(1, 1, MID, -5400), (2, 0, 0, 3600), (3, 1, MID, -2700)],
        78 => &[(1, 1, MID, -5400), (2, 0, END, -3600), (3, 1, MID, -2700)],
        79 => &[(1, 0, MID, -5400), (2, 1, 0, 3600), (3, 0, MID, -2700)],
        80 => &[(1, 0, MID, -5400), (2, 1, END, -3600), (3, 0, MID, -2700)],
        81 => &[(1, 1, MID, -5400), (2, 0, 0, 2700), (3, 1, MID, -2700)],
        82 => &[(1, 0, MID, -5400), (2, 1, 0, 2700), (3, 0, MID, -2700)],
        85..=88 => &[(0, 1, 0, 1800)],
        102 => &[(0, 1, END, -8640), (1, 1, END, -2160), (2, 0, END, -7200)],
        103 => &[(0, 1, END, -8640), (1, 1, END, -2160), (2, 0, 0, 7200)],
        104 => &[(0, 0, END, -8640), (1, 0, END, -2160), (2, 1, 0, 7200)],
        105 => &[(0, 0, END, -8640), (1, 0, END, -2160), (2, 1, END, -7200)],
        // Rounded rectangles, bevels, line callouts and the other
        // unchanged presets already store their normalized values.
        1..=6
        | 8
        | 10..=12
        | 16
        | 18..=21
        | 23
        | 32..=54
        | 56..=65
        | 71..=76
        | 83
        | 84
        | 89..=93
        | 95..=101
        | 106..=135
        | 176
        | 177
        | 182..=202 => &[],
        _ => return None,
    })
}

impl DrawingChange {
    /// Whether a native shape preset can carry adjustment slots in a replay.
    #[must_use]
    pub fn restorable_preset(kind: u16) -> bool {
        !matches!(kind, 20 | 32..=40 | 75 | 202) && handles(kind).is_some()
    }

    /// The OfficeArt preset adjustments of a group member placed on the slide.
    /// Explicit adjustments are included even when scaling leaves them intact.
    ///
    /// # Errors
    ///
    /// Refuses unsupported or unrepresentable adjustments on stretched members.
    pub fn member_adjustments(parent: &Shape<'_>, shape: &Shape<'_>) -> Result<Vec<Self>> {
        let kind = shape.native_kind().raw();
        let unsupported = || {
            Error::Refused(Refusal::GroupAdjustment {
                shape: shape.id(),
                kind,
            })
        };
        let mut changes = Vec::new();
        if shape.group_bounds().is_some() || matches!(kind, 20 | 32..=40 | 75 | 202) {
            return Ok(changes);
        }
        let group = odraw::logical_anchor(parent)?.ok_or_else(unsupported)?;
        let bounds = parent.group_bounds().ok_or_else(unsupported)?;
        let extent = [
            f64::from(bounds.right) - f64::from(bounds.left),
            f64::from(bounds.bottom) - f64::from(bounds.top),
        ];
        if extent.iter().any(|v| *v <= 0.) {
            return Err(unsupported());
        }
        let mut scale = [
            f64::from(group.width()) / extent[0],
            f64::from(group.height()) / extent[1],
        ];
        // PowerPoint draws the newer preset. On promotion only its
        // outline survives, which would distort rings and arrow heads.
        // Allow one percent for rounding to integral slide units.
        if matches!(kind, 0 | 100)
            && (scale[0] - scale[1]).abs() > scale[0].abs().max(scale[1].abs()) / 100.
            && crate::record_wire::has_metro_blob(shape)?
        {
            let name = odraw::shape_labels(shape)
                .0
                .unwrap_or_else(|| shape.id().to_string());
            return Err(Error::Refused(Refusal::NewerPreset { name }));
        }
        let Some(rules) = handles(kind) else {
            if scale[0] != scale[1] {
                return Err(unsupported());
            }
            return Ok(changes);
        };
        let props = shape.props();
        let mut values = [None; 10];
        for prop in props.iter().filter(|p| (327..=336).contains(&p.raw_id())) {
            if prop.is_complex() {
                return Err(unsupported());
            }
            values[usize::from(prop.raw_id() - 327)] = Some(prop.raw_value());
        }
        if scale[0] != scale[1] && !rules.is_empty() {
            let a = odraw::anchor(shape)?.ok_or_else(unsupported)?;
            let mut size = [a.width(), a.height()].map(f64::from);
            if Anchor::is_transposed(props.get_int(Id::Rotation).unwrap_or_default()) {
                size.swap(0, 1);
                scale.swap(0, 1);
            }
            let short = size[0].min(size[1]);
            let new = (size[0] * scale[0]).min(size[1] * scale[1]);
            if short <= 0. || new <= 0. {
                return Err(unsupported());
            }
            let mut center_shift = 0.;
            for &(slot, axis, origin, default) in rules {
                let value = &mut values[usize::from(slot)];
                let old = value.unwrap_or(origin + default);
                let factor = new / (short * scale[axis]);
                // A curved arrow's second handle measures from the
                // halfway point between its rounded first handle and
                // the far edge. Carry that centre shift before rounding.
                let exact = f64::from(origin) + (f64::from(old) - f64::from(origin)) * factor;
                let adjusted = (exact + center_shift).round();
                center_shift = if matches!(kind, 102..=105) && slot == 0 {
                    (adjusted - exact) / 2.
                } else {
                    0.
                };
                if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&adjusted) {
                    return Err(unsupported());
                }
                if adjusted as i32 != old {
                    *value = Some(adjusted as i32);
                }
            }
        }
        for (i, v) in values.into_iter().enumerate() {
            if let Some(v) = v {
                changes.push(Self::Scalar(Id::from(327 + i as u16), v));
            }
        }
        Ok(changes)
    }
}
