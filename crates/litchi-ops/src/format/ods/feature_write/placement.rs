//! Cell and page geometry of worksheet pictures.
use super::{Arg, Frame, Parent, invalid, parse_rect};
use crate::{
    Code, Error, Result,
    format::ods::{Ods, charts::create::grid_geometry},
};
use litchi_ods::advanced::sheet_features::{DrawingSpec, drawing::Placement};

// Calc takes the dimensions from the cell markers. Excel imports the
// physical size as a one-cell anchor on its 48 by 15 point default grid.
fn geometry(file: &Ods, sheet: u32, bounds: [u32; 4]) -> Result<[f64; 4]> {
    grid_geometry(
        file,
        sheet,
        bounds,
        litchi_ods::advanced::sheet_features::drawing::EXCEL_GRID_CM,
    )
}

#[derive(Default)]
pub(super) struct Position {
    pub(super) frame: Frame,
    cells: [Option<u32>; 4],
    pub(super) mode: Option<String>,
    pub(super) anchor: Option<String>,
}

impl Position {
    pub(super) fn require_lengths(&self, reason: &'static str) -> Result<()> {
        if let Some(i) = self.cells.iter().position(Option::is_some) {
            return Err(Error::new(Code::UnsupportedProperty, reason)
                .with_property_wire(["x", "y", "width", "height"][i]));
        }
        Ok(())
    }
    pub(super) fn set(&mut self, axis: usize, name: &'static str, arg: &Arg) -> Result<()> {
        if let Some(n) = arg.text().and_then(|s| s.trim().parse::<u32>().ok()) {
            self.cells[axis] = Some(n);
            Ok(())
        } else {
            self.frame.set(axis, name, arg)
        }
    }

    pub(super) fn anchor_key(&self) -> &'static str {
        if self.anchor.is_some() {
            "anchor"
        } else if self.cells[0].is_some() {
            "x"
        } else if self.cells[1].is_some() {
            "y"
        } else {
            "anchorMode"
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
        for (i, (key, at, span, limit)) in [
            (["x", "width"], x, w, 16384),
            (["y", "height"], y, h, 1048576),
        ]
        .into_iter()
        .enumerate()
        {
            if span == 0 {
                return Err(invalid(key[1], "a size must be positive"));
            }
            let axis = usize::from(at < limit && self.cells[i + 2].is_some());
            if at >= limit || mode == "twocell" && span >= limit - at {
                return Err(
                    Error::new(Code::OutOfRange, "the drawing extends past the worksheet")
                        .with_property_wire(
                            if self.anchor.is_some() && self.cells.iter().all(Option::is_none) {
                                "anchor"
                            } else {
                                key[axis]
                            },
                        ),
                );
            }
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
                    return Err(invalid(
                        if lengths[0].is_some() { "x" } else { "y" },
                        "a picture's origin is a cell",
                    ));
                }
                placement.cell = Some((y, x));
                if mode == "twocell" {
                    if !self.frame.is_empty() {
                        return Err(invalid(
                            if lengths[2].is_some() {
                                "width"
                            } else {
                                "height"
                            },
                            "a two-cell anchor needs a size in cells",
                        ));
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

impl Position {
    pub(super) fn change(
        mut self,
        file: &Ods,
        sheet: u32,
        standard: bool,
        drawing: &litchi_ods::advanced::sheet_features::Drawing,
        change: &mut litchi_ods::advanced::sheet_features::DrawingChange,
    ) -> Result<Option<(u32, u32)>> {
        if self.frame.is_empty() && self.cells.iter().all(Option::is_none) {
            return Ok(None);
        }
        if !standard {
            self.require_lengths(litchi_ods::advanced::sheet_features::drawing::UNUSUAL_PREFIXES)?;
        }
        let mut destination = None;
        let current = [0, 1, 2, 3].map(|i| drawing.frame[i].unwrap_or(if i < 2 { 0. } else { 1. }));
        if let Some((row, col)) = drawing.cell {
            let [x, y, w, h] = self.cells;
            let (x, y) = (x.unwrap_or(col), y.unwrap_or(row));
            if x >= 16384 || y >= 1048576 {
                return Err(invalid(
                    if x >= 16384 { "x" } else { "y" },
                    "the picture extends past the worksheet",
                ));
            }
            if self.frame.0[0].is_some() || self.frame.0[1].is_some() {
                let key = if self.frame.0[0].is_some() { "x" } else { "y" };
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "a cell anchor needs column and row numbers",
                )
                .with_property_wire(key));
            }
            if (y, x) != (row, col) {
                destination = Some((y, x));
            }
            if standard && let Some((end_row, end_col)) = drawing.end_cell {
                if !self.frame.is_empty() {
                    change.end_cell = Some(None);
                } else {
                    let (w, h) = (
                        w.unwrap_or(end_col.saturating_sub(col)),
                        h.unwrap_or(end_row.saturating_sub(row)),
                    );
                    if w >= 16384 - x || h >= 1048576 - y {
                        let k = if w >= 16384 - x {
                            if self.cells[2].is_some() {
                                "width"
                            } else {
                                "x"
                            }
                        } else if self.cells[3].is_some() {
                            "height"
                        } else {
                            "y"
                        };
                        return Err(invalid(k, "the picture extends past the worksheet"));
                    }
                    let end = (y + h, x + w);
                    if end == (end_row, end_col) && destination.is_none() {
                        return Ok(None);
                    }
                    // A foreign frame can end in its starting column or row.
                    // Its offset carries the size along that axis on relocation.
                    if w == 0 && end_col != col || h == 0 && end_row != row {
                        return Err(invalid(
                            if w == 0 && end_col != col {
                                "width"
                            } else {
                                "height"
                            },
                            "a size must be positive",
                        ));
                    }
                    change.end_cell = Some(Some(end));
                    let [_, _, width, height] = geometry(file, sheet, [x, y, w, h])?;
                    self.frame.0[2] = (w != 0).then_some(width);
                    self.frame.0[3] = (h != 0).then_some(height);
                }
            }
            self.cells[..2].fill(None);
        }
        for (i, n) in self.cells.into_iter().enumerate() {
            if let Some(n) = n {
                if i >= 2 && n == 0 {
                    return Err(invalid(
                        if i == 2 { "width" } else { "height" },
                        "a size must be positive",
                    ));
                }
                self.frame.0[i].get_or_insert(f64::from(n) * [2.258, 0.452][i % 2]);
            }
        }
        let target = self.frame.resolve(current);
        if target.map(|v| (v * 360_000.).round()) != current.map(|v| (v * 360_000.).round()) {
            change.frame = Some(target);
        }
        Ok(destination)
    }
}

#[cold]
#[inline(never)]
pub(super) fn refusal(error: litchi_odf_common::Error, key: &'static str) -> Error {
    if let litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(message)) = error {
        return Error::new(Code::UnsupportedProperty, message).with_property_wire(key);
    }
    super::native(error)
}

#[cold]
#[inline(never)]
pub(super) fn spelled(error: Error, props: &crate::Props<'_>) -> Error {
    if let Some(name) = error.property_wire() {
        let mut geometry = None;
        for (key, _) in props.iter() {
            let raw = key.as_str();
            let canonical = super::features::PICTURE_TABLE
                .resolve(raw)
                .ok()
                .map(|(_, e)| e.spec.name)
                .or_else(|| {
                    super::features::SHAPE_TABLE
                        .resolve(raw)
                        .ok()
                        .map(|(_, e)| e.spec.name)
                });
            if canonical == Some(name) {
                return error.with_property_wire(key.as_str().to_owned());
            }
            if matches!(canonical, Some("x" | "y" | "width" | "height")) {
                geometry = Some(key.as_str());
            }
        }
        if name == "rotation"
            && let Some(key) = geometry
        {
            return error.with_property_wire(key.to_owned());
        }
    }
    error
}
