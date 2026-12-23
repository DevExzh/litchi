//! Two-color OfficeArt shades in the clockwise DrawingML angle convention.
use super::{
    DrawingChange, DrawingDefaults, Fields, Id, Props, Refusal, Result, ShapeEnum, Transaction,
    invalid, rewrite, wire,
};
use crate::slide_order::{Position, blank, effective::Defaults};
use std::collections::HashMap;

/// Two RGB endpoints of a linear shade. Zero degrees runs left to right.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct LinearGradient {
    /// Starting and ending colors, in that order.
    pub colors: [[u8; 3]; 2],
    /// Clockwise degrees in the range 0 to 359.
    pub angle: u16,
}

impl LinearGradient {
    /// Resolve a two-color linear fill. Compound or reflected gradients have
    /// no exact representation as two endpoints.
    pub fn read(props: &Props<'_>, defaults: &DrawingDefaults) -> Option<Self> {
        let scalar = |id| props.get_int(id).or_else(|| defaults.scalar(id));
        if !matches!(scalar(Id::FillType), Some(4 | 7))
            || defaults.has_shade_stops(props)
            || defaults.uniform_opacity(props).is_none()
            || props.get_bool(Id::Filled).or_else(|| {
                defaults
                    .scalar(Id::from(0x1bf))
                    .filter(|flags| flags & (16 << 16) != 0)
                    .map(|flags| flags & 16 != 0)
            }) == Some(false)
        {
            return None;
        }
        let angle = scalar(Id::FillAngle).unwrap_or(0);
        let focus = scalar(Id::FillFocus).unwrap_or(0);
        if angle % 65536 != 0 || !matches!(focus, 0 | 100) {
            return None;
        }
        let mut colors = [
            defaults.rgb(scalar(Id::FillColor)?)?,
            defaults.rgb(scalar(Id::FillBackColor)?)?,
        ];
        if (angle >= 0) == (focus == 0) {
            colors.swap(0, 1);
        }
        Some(Self {
            colors,
            angle: (90 - angle / 65536).rem_euclid(360) as u16,
        })
    }
}

impl DrawingDefaults {
    /// Whether the shape has an explicit or inherited gradient stop list.
    pub fn has_shade_stops(&self, props: &Props<'_>) -> bool {
        self.shade_stops || props.get(Id::FillShadeColors).is_some()
    }

    /// The fill opacity when a single number can describe the entire shade.
    pub fn uniform_opacity(&self, props: &Props<'_>) -> Option<i32> {
        let scalar = |id| props.get_int(id).or_else(|| self.scalar(id));
        let front = scalar(Id::FillOpacity)?;
        if matches!(scalar(Id::FillType), Some(4..=8)) && scalar(Id::FillBackOpacity) != Some(front)
        {
            return None;
        }
        Some(front)
    }

    // The drawing group's default FOPT precedes master and direct values.
    // A delayed picture store can be large, so skip it by record length.
    pub(super) fn gradient_defaults(&mut self, group: &[u8]) {
        let Ok(Some(opt)) = blank::find_nested(group, &[0xf00b]) else {
            return;
        };
        let Ok(count) = wire::record_instance(opt) else {
            return;
        };
        let Some(data) = opt.get(8..8 + 6 * usize::from(count)) else {
            return;
        };
        if !data
            .chunks_exact(6)
            .any(|v| matches!(v, [0x80, 1, 4 | 7, 0, 0, 0]))
        {
            return;
        }
        for f in data.as_chunks::<6>().0 {
            let id = u16::from_le_bytes([f[0], f[1]]);
            self.shade_stops |= id & 0x3fff == Id::FillShadeColors.raw();
            if matches!(id, 0x180..=0x184 | 0x18b | 0x18c | 0x1bf) {
                self.values
                    .insert(id, i32::from_le_bytes([f[2], f[3], f[4], f[5]]));
            }
        }
    }
}

// Drop only shade-specific descriptors and their complex payloads. In
// particular fillOpacity still applies to the new solid paint.
pub(super) fn shade_field(id: u16) -> bool {
    matches!(id, 0x183 | 0x184 | 0x18b..=0x190 | 0x196 | 0x197 | 0x19c)
}

impl Fields<'_> {
    // Resolve both ends before applying any key, independent of wire order.
    pub(super) fn prepare_shade(
        &mut self,
        defaults: &DrawingDefaults,
        changes: &[DrawingChange],
    ) -> Result<bool> {
        use DrawingChange::{ClearGradient, Fill, Gradient, Scalar};
        let scalar = |id: Id| {
            self.0
                .get(&id.raw())
                .map(|f| f.value)
                .or_else(|| defaults.scalar(id))
        };
        let current = scalar(Id::FillType);
        let shade = matches!(current, Some(4 | 7));
        let solid = changes.iter().any(|c| matches!(c, Fill(_)));
        let clear = changes.contains(&ClearGradient);
        if (solid && shade) || (clear && matches!(current, Some(4..=8))) {
            // The master can keep its own gradient. Override the type here.
            self.set(Id::FillType, 0)?;
            if !solid {
                self.bit(0x01bf, 16, false)?;
            }
            return Ok(true);
        }
        let gradient = changes.iter().any(|c| matches!(c, Gradient(_)));
        let opacity = changes.iter().find_map(|c| {
            if let Scalar(Id::FillOpacity, n) = c {
                Some(*n)
            } else {
                None
            }
        });
        // Stops contain colors and positions. Opacity belongs to the two
        // endpoints, including on shades with more than two stops.
        if !gradient {
            let Some(alpha) = opacity.filter(|_| matches!(current, Some(4..=8))) else {
                return Ok(false);
            };
            if scalar(Id::FillBackOpacity) != Some(alpha) {
                self.set(Id::FillBackOpacity, alpha)?;
            }
            return Ok(true);
        }
        let alpha = scalar(Id::FillOpacity).unwrap_or(65536);
        let refuse = |reason| {
            super::Error::Refused(Refusal::UnsupportedElement {
                element: "gradient",
                reason,
            })
        };
        if defaults.shade_stops || self.0.contains_key(&Id::FillShadeColors.raw()) {
            return Err(refuse(
                "the gradient has explicit or inherited stops. Set a solid fill first",
            ));
        }
        if shade && opacity.is_none() && scalar(Id::FillBackOpacity) != Some(alpha) {
            return Err(refuse(
                "the gradient has different endpoint opacities. Specify a uniform opacity to replace both",
            ));
        }
        self.set(Id::FillBackOpacity, opacity.unwrap_or(alpha))?;
        Ok(true)
    }

    pub(super) fn gradient(&mut self, shade: LinearGradient) -> Result<()> {
        if shade.angle >= 360 {
            return Err(invalid("expected a gradient angle below 360 degrees"));
        }
        self.set(Id::FillType, 4)?;
        // [MS-ODRAW] 2.3.7.14 and 2.3.7.15 measure from the vertical.
        // Positive angles with focus zero start at the background color.
        self.set(
            Id::FillAngle,
            (90 - i32::from(shade.angle)).rem_euclid(360) << 16,
        )?;
        self.set(Id::FillFocus, 0)?;
        for (id, [r, g, b]) in [Id::FillBackColor, Id::FillColor]
            .into_iter()
            .zip(shade.colors)
        {
            self.set(id, i32::from_le_bytes([r, g, b, 0]))?;
        }
        self.bit(0x01bf, 16, true)
    }
}

impl Transaction {
    pub(crate) fn set_gradients(
        &mut self,
        position: Position,
        changes: &[(Position, LinearGradient, Option<i32>)],
    ) -> Result<()> {
        self.require_position(position)?;
        let persist = self.document.slides()?[position.get()].persist_id();
        let source = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or_else(missing)?;
        let reader = self.working_presentation()?;
        let slide = reader.slide_at(source)?.ok_or_else(missing)?;
        let shapes = slide.shapes()?;
        let mut selected = HashMap::new();
        for (slot, &(index, _, _)) in changes.iter().enumerate() {
            let Some(shape @ (ShapeEnum::TextBox(_) | ShapeEnum::AutoShape(_))) =
                shapes.get(index.get())
            else {
                return Err(missing());
            };
            if selected.insert(shape.id(), slot).is_some() {
                return Err(invalid("a gradient was assigned twice"));
            }
        }
        let limits = crate::odraw::limits_for_source(self.source.limits());
        let defaults = Defaults::for_slide(&reader, &slide);
        let update = self.rewrite_frames(
            &reader,
            source,
            shapes,
            selected,
            &mut |slot, child, output| {
                let (_, shade, alpha) = changes[slot];
                let edits = [
                    DrawingChange::Gradient(shade),
                    DrawingChange::Scalar(Id::FillOpacity, alpha.unwrap_or_default()),
                ];
                output.extend_from_slice(&rewrite(
                    child,
                    &edits[..1 + usize::from(alpha.is_some())],
                    limits,
                    &defaults,
                    false,
                )?);
                Ok(())
            },
        )?;
        if let Some(update) = update {
            self.publish_pages(vec![update])?;
        }
        Ok(())
    }
}

pub(super) fn missing() -> super::Error {
    super::Error::Refused(Refusal::UnsupportedElement {
        element: "gradient",
        reason: "a gradient needs an unambiguous top-level shape",
    })
}
