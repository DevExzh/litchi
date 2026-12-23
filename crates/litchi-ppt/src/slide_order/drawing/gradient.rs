//! Two-color OfficeArt shades in the clockwise DrawingML angle convention.
use super::{
    DrawingChange, DrawingDefaults, Fields, Id, Props, Result, ShapeEnum, Transaction, invalid,
    rewrite, unsupported, wire,
};
use crate::slide_order::{Position, blank, effective::Defaults, records::Replacement};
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
            || props.get(Id::FillShadeColors).is_some()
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
            if matches!(id, 0x180..=0x184 | 0x18b | 0x18c | 0x1bf) {
                self.values
                    .insert(id, i32::from_le_bytes([f[2], f[3], f[4], f[5]]));
            }
        }
    }
}

impl Fields<'_> {
    pub(super) fn gradient(&mut self, shade: LinearGradient) -> Result<()> {
        if shade.angle >= 360 {
            return Err(invalid("expected a gradient angle below 360 degrees"));
        }
        if self.0.contains_key(&Id::FillShadeColors.raw()) {
            return Err(unsupported(
                "a gradient with explicit shade stops needs a stop-list edit",
            ));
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
        changes: &[(Position, LinearGradient)],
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
        for &(index, shade) in changes {
            let Some(shape @ (ShapeEnum::TextBox(_) | ShapeEnum::AutoShape(_))) =
                shapes.get(index.get())
            else {
                return Err(missing());
            };
            if selected.insert(shape.id(), shade).is_some() {
                return Err(invalid("a gradient was assigned twice"));
            }
        }
        if shapes
            .iter()
            .filter(|s| selected.contains_key(&s.id()))
            .count()
            != selected.len()
        {
            return Err(missing());
        }
        let limits = crate::odraw::limits_for_source(self.source.limits());
        let defaults = Defaults::for_slide(&reader, &slide);
        self.stage_records(Some(position), false, |view| {
            let before = view.slide.ok_or_else(missing)?.bytes;
            let path = &[crate::RecordType::PPDrawing as u16, 0xf002, 0xf003];
            let group = blank::find_nested(before, path)?.ok_or_else(missing)?;
            let mut output = Vec::with_capacity(group.len());
            for child in wire::children(group)? {
                let child = child?;
                if wire::record_type(child)? == 0xf004
                    && let Some(id) = wire::shape_id_of(child)?
                    && let Some(shade) = selected.remove(&id)
                {
                    output.extend_from_slice(&rewrite(
                        child,
                        &[DrawingChange::Gradient(shade)],
                        limits,
                        &defaults,
                        false,
                    )?);
                } else {
                    output.extend_from_slice(child);
                }
            }
            if !selected.is_empty() {
                return Err(missing());
            }
            Ok(Replacement {
                slide: (wire::payload(group)? != output)
                    .then(|| blank::replace_nested(before, path, &output))
                    .transpose()?,
                document: None,
            })
        })
        .map(drop)
    }
}

fn missing() -> super::Error {
    unsupported("a gradient needs an unambiguous top-level shape")
}
