//! Cell and page geometry of worksheet pictures.
use super::{Arg, Frame, Parent, invalid, parse_rect};
use crate::{
    Code, Error, Result,
    format::ods::{Ods, charts::create::geometry},
};
use litchi_ods::advanced::sheet_features::{DrawingSpec, drawing::Placement};

#[derive(Default)]
pub(super) struct Position {
    frame: Frame,
    cells: [Option<u32>; 4],
    pub(super) mode: Option<String>,
    pub(super) anchor: Option<String>,
}

impl Position {
    pub(super) fn set(&mut self, axis: usize, name: &'static str, arg: &Arg) -> Result<()> {
        if let Some(n) = arg.text().and_then(|s| s.trim().parse::<u32>().ok()) {
            self.cells[axis] = Some(n);
            Ok(())
        } else {
            self.frame.set(axis, name, arg)
        }
    }

    pub(super) fn add(
        self,
        file: &Ods,
        parent: &Parent,
        spec: &mut DrawingSpec,
        placement: &mut Placement,
    ) -> Result<()> {
        let mut mode = self.mode.as_deref().map(str::to_ascii_lowercase);
        let mut bounds = [0, 0, 5, 5];
        if let Some((row, col, ..)) = parent.reference {
            bounds[..2].copy_from_slice(&[col, row]);
        }
        if let Some(anchor) = self.anchor.as_deref() {
            let token = anchor.to_ascii_lowercase();
            if matches!(token.as_str(), "onecell" | "twocell" | "absolute") {
                if mode.replace(token).is_some() {
                    return Err(invalid("anchor", "use anchor or anchorMode separately"));
                }
            } else {
                let (y, x, last, edge) = parse_rect(anchor)
                    .ok_or_else(|| invalid("anchor", "the anchor is not an A1 range"))?;
                if self.cells.iter().any(Option::is_some)
                    || !self.frame.is_empty()
                    || mode.is_some()
                {
                    return Err(invalid(
                        "anchor",
                        "use the anchor range or individual measures separately",
                    ));
                }
                bounds = if anchor.contains(':') {
                    [x, y, edge - x + 1, last - y + 1]
                } else {
                    [x, y, 4, 2]
                };
                mode = Some("twocell".into());
            }
        }
        for (d, n) in bounds.iter_mut().zip(self.cells) {
            if let Some(n) = n {
                *d = n;
            }
        }
        let [x, y, w, h] = bounds;
        let cells = self.cells.iter().any(Option::is_some);
        let lengths = self.frame.0;
        let mode = mode.as_deref().unwrap_or_else(|| {
            if lengths[0].is_some() || lengths[1].is_some() {
                "absolute"
            } else if !cells && parent.reference.is_none() {
                "absolute"
            } else if !cells || !self.frame.is_empty() {
                "onecell"
            } else {
                "twocell"
            }
        });
        if w == 0 || h == 0 {
            return Err(invalid("width", "a size must be positive"));
        }
        if x >= 16384 || y >= 1048576 || (mode == "twocell" && (w >= 16384 - x || h >= 1048576 - y))
        {
            return Err(
                Error::new(Code::OutOfRange, "the picture extends past the worksheet")
                    .with_property_wire("anchor"),
            );
        }
        match mode {
            "absolute" => {
                spec.frame = self.frame.resolve(spec.frame);
                for (i, n) in self.cells.iter().enumerate() {
                    if let Some(n) = n {
                        spec.frame[i] = f64::from(*n) * [2.258, 0.452][i % 2];
                    }
                }
            },
            "onecell" | "twocell" => {
                if lengths[0].is_some() || lengths[1].is_some() {
                    return Err(invalid("x", "a picture's origin is a cell"));
                }
                placement.cell = Some((y, x));
                if mode == "twocell" {
                    if !self.frame.is_empty() {
                        return Err(invalid("width", "a two-cell anchor needs a size in cells"));
                    }
                    spec.end_cell = Some((y + h, x + w));
                    let [_, _, w, h] = geometry(file, parent.sheet, bounds)?;
                    spec.frame = [0., 0., w, h];
                } else {
                    spec.frame = self.frame.resolve([
                        0.,
                        0.,
                        self.cells[2].map_or(5.08, |n| f64::from(n) * 2.258),
                        self.cells[3].map_or(5.08, |n| f64::from(n) * 0.452),
                    ]);
                }
            },
            _ => {
                return Err(invalid(
                    "anchorMode",
                    "anchorMode is oneCell, twoCell or absolute",
                ));
            },
        }
        Ok(())
    }
}

pub(super) fn link(arg: &Arg) -> Result<Option<String>> {
    let Some(raw) = arg
        .text()
        .filter(|s| !s.is_empty() && !s.eq_ignore_ascii_case("none"))
    else {
        return Ok(None);
    };
    if raw.chars().any(char::is_control) {
        return Err(invalid(
            "hyperlink",
            "a drawing hyperlink cannot contain control characters",
        ));
    }
    super::check_url("hyperlink", &raw)?;
    if raw.trim_start().starts_with('#') || !raw.contains(':') && raw.contains('!') {
        return Err(Error::new(
            Code::UnsupportedProperty,
            "a drawing hyperlink needs an external target",
        )
        .with_property_wire("hyperlink"));
    }
    Ok(Some(raw))
}
