use super::{
    DrawingChange, DrawingDefaults, Field, Fields, Id, LinearGradient, Props, Result, invalid,
};
use litchi_odraw::prop::{
    ColorRef,
    gradient::{self, Position, Stop},
};

fn reverse(stop: Stop) -> Stop {
    // Stop positions are checked 16.16 values in the closed unit interval.
    Stop::new(
        stop.color(),
        Position::new(65536 - stop.position().raw()).unwrap_or(Position::START),
    )
}

impl DrawingChange {
    /// Resolve an enabled linear shade in clockwise order. Indirect colors
    /// need a matching scheme. Reflected shades have no single direction.
    pub fn read_gradient(props: &Props<'_>, defaults: &DrawingDefaults) -> Option<Self> {
        let Some(array) = gradient::parse(props).ok()? else {
            return LinearGradient::read(props, defaults).map(Self::Gradient);
        };
        let (angle, swap) = LinearGradient::direction(props, defaults)?;
        if array.len() < 2 {
            return None;
        }
        let mut stops = Vec::with_capacity(array.len());
        for stop in array.iter() {
            let [r, g, b] = defaults.rgb(stop.color().raw() as i32)?;
            let rgb = ColorRef::from_raw(u32::from_le_bytes([r, g, b, 0]));
            let s = Stop::new(rgb, stop.position());
            stops.push(if swap { reverse(s) } else { s });
        }
        if swap {
            stops.reverse();
        }
        if let [a, b] = stops.as_slice()
            && a.position() == Position::START
            && b.position() == Position::END
        {
            let colors = [a, b].map(|s| {
                let [r, g, b, _] = s.color().raw().to_le_bytes();
                [r, g, b]
            });
            return Some(Self::Gradient(LinearGradient { colors, angle }));
        }
        Some(Self::GradientStops {
            stops: stops.into(),
            angle,
        })
    }
}

impl Fields<'_> {
    pub(super) fn shade_stops(&mut self, stops: &[Stop], angle: u16) -> Result<()> {
        let bad = || invalid("expected ordered RGB stops from 0 to 100 percent");
        let [first, .., last] = stops else {
            return Err(bad());
        };
        if first.position() != Position::START
            || last.position() != Position::END
            || stops.len() > gradient::MAX_STOPS
            || stops.iter().any(|s| s.color().flags() != 0)
        {
            return Err(bad());
        }
        let colors = [first, last].map(|s| {
            let [r, g, b, _] = s.color().raw().to_le_bytes();
            [r, g, b]
        });
        self.gradient(LinearGradient { colors, angle })?;
        // At zero focus the non-negative OfficeArt angle starts with
        // fillBackColor. The array runs from fillColor to fillBackColor.
        let native = stops.iter().rev().copied().map(reverse).collect::<Vec<_>>();
        let payload = gradient::encode(&native, Default::default()).map_err(|_| bad())?;
        self.0.insert(
            Id::FillShadeColors.raw(),
            Field {
                flags: 0x8000,
                value: payload.len() as i32,
                data: payload.into(),
            },
        );
        Ok(())
    }
}

impl DrawingDefaults {
    /// Whether a reader using only the endpoint properties would see
    /// colors different from the explicit OfficeArt shade array.
    pub fn stale_shade_colors(&self, props: &Props<'_>) -> bool {
        if props.get(Id::FillShadeColors).is_none()
            || LinearGradient::direction(props, self).is_none()
        {
            return false;
        }
        let Ok(Some(stops)) = gradient::parse(props) else {
            return false;
        };
        if stops.len() < 2 {
            return false;
        }
        [(Id::FillColor, 0), (Id::FillBackColor, stops.len() - 1)]
            .into_iter()
            .any(|(id, i)| {
                props
                    .get_int(id)
                    .or_else(|| self.scalar(id))
                    .and_then(|v| self.rgb(v))
                    != stops.get(i).and_then(|s| self.rgb(s.color().raw() as i32))
            })
    }
}
