//! Turns and moves in `draw:transform`.

/// The turn about the origin and the move that a transform list amounts to.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Motion {
    /// Clockwise turn on a page whose vertical axis points down, in radians.
    pub clockwise: f64,
    /// Move after the turn, in the unit of the length reader.
    pub offset: [f64; 2],
}

impl Motion {
    /// Read a list of rotations and translations. A list that skews, scales
    /// or uses a matrix is no such motion. LibreOffice writes a rotation as
    /// counterclockwise radians without a unit.
    #[must_use]
    pub fn parse(transform: &str, length: fn(&str) -> Option<f64>) -> Option<Self> {
        let mut motion = Self {
            clockwise: 0.0,
            offset: [0.0; 2],
        };
        let mut rest = transform.trim();
        while !rest.is_empty() {
            let (name, tail) = rest.split_once('(')?;
            let (arguments, tail) = tail.split_once(')')?;
            rest = tail.trim_start_matches(|c: char| c == ',' || c.is_ascii_whitespace());
            let mut arguments = arguments
                .split(|c: char| c == ',' || c.is_ascii_whitespace())
                .filter(|s| !s.is_empty());
            let first = arguments.next()?;
            match name.trim() {
                "rotate" => {
                    let angle = -radians(first)?;
                    motion.clockwise += angle;
                    motion.offset = turn(motion.offset, angle);
                },
                "translate" => {
                    motion.offset[0] += length(first)?;
                    motion.offset[1] += arguments.next().map_or(Some(0.0), length)?;
                },
                "skewX" | "skewY" if radians(first)? == 0.0 => {},
                _ => return None,
            }
            if arguments.next().is_some() {
                return None;
            }
        }
        Some(motion)
    }
}

/// Turn a point clockwise about the origin.
#[must_use]
pub fn turn([x, y]: [f64; 2], clockwise: f64) -> [f64; 2] {
    let (sin, cos) = clockwise.sin_cos();
    [x * cos - y * sin, x * sin + y * cos]
}

fn radians(text: &str) -> Option<f64> {
    let (number, scale) = if let Some(n) = text.strip_suffix("deg") {
        (n, std::f64::consts::PI / 180.0)
    } else if let Some(n) = text.strip_suffix("grad") {
        (n, std::f64::consts::PI / 200.0)
    } else {
        (text.strip_suffix("rad").unwrap_or(text), 1.0)
    };
    let value = number.trim().parse::<f64>().ok()? * scale;
    value.is_finite().then_some(value)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn centimetres(text: &str) -> Option<f64> {
        text.strip_suffix("cm")?.parse().ok()
    }

    #[test]
    fn a_turn_after_a_move_also_turns_the_move() {
        let read = |s| Motion::parse(s, centimetres);
        let motion = read("rotate (-1.5707963267949) translate (3cm 4cm)").unwrap();
        assert!((motion.clockwise - std::f64::consts::FRAC_PI_2).abs() < 1e-12);
        assert_eq!(motion.offset, [3.0, 4.0]);
        let motion = read("translate(3cm,4cm), rotate(-90deg)").unwrap();
        assert!((motion.offset[0] + 4.0).abs() < 1e-12 && (motion.offset[1] - 3.0).abs() < 1e-12);
        assert!(read("skewX (0) translate (1cm)").is_some());
        for other in [
            "skewX (0.1)",
            "scale (2)",
            "rotate (x)",
            "translate (1cm 2cm 3cm)",
            "rotate",
        ] {
            assert!(read(other).is_none(), "{other}");
        }
    }
}
