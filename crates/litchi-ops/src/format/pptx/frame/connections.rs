//! Resolve connector endpoints and place them on DrawingML preset sites.
use super::{DrawingFormat, Handle, Item, Nav, Position, Pptx, error};
use crate::{Code, Result};
use litchi_pptx::shape::Bounds;
use litchi_pptx::shape::appearance::{Appearance, Attribute};

#[derive(Default)]
pub(super) struct Connections {
    pub(super) targets: [Option<String>; 2],
    pub(super) indices: [Option<u32>; 2],
    pub(super) sides: [Option<&'static str>; 2],
    pub(super) clear: [bool; 2],
}

#[derive(Default)]
pub(super) struct Endpoints {
    pub(super) sites: [Option<(u32, u32)>; 2],
    targets: [Option<Handle>; 2],
    clear: [bool; 2],
    retained: [Option<u32>; 2],
    connector: Option<Handle>,
}

impl Connections {
    pub(super) fn resolve(
        &self,
        file: &Pptx,
        slide: usize,
        connector: Option<Position>,
    ) -> Result<Endpoints> {
        let mut endpoints = Endpoints::default();
        if self.targets.iter().all(Option::is_none)
            && self.indices == [None; 2]
            && self.sides == [None; 2]
            && self.clear == [false; 2]
        {
            return Ok(endpoints);
        }
        let scene = file
            .slide_scene(slide)?
            .ok_or_else(|| error(Code::PathNotFound, "connector slide is missing"))?;
        let mut current = [None; 2];
        if let Some(shape) = connector {
            let handle = scene
                .shape(shape)
                .ok()
                .flatten()
                .ok_or_else(|| error(Code::PathNotFound, "connector is missing"))?;
            for attr in Appearance::attributes(&handle.view().self_contained_xml()?)? {
                match attr {
                    Attribute::StartConnection(id, idx) => current[0] = Some((id, idx)),
                    Attribute::EndConnection(id, idx) => current[1] = Some((id, idx)),
                    _ => {},
                }
            }
            endpoints.connector = Some(handle);
        }
        let mut ids = current.map(|end| end.map(|site| site.0));
        let mut retargeted = None;
        for (i, previous) in current.into_iter().enumerate() {
            let invalid = || {
                error(
                    Code::InvalidValue,
                    "expected a top-level drawing on the connector's slide",
                )
                .with_property_wire(["from", "to"][i])
            };
            let side = ["fromSide", "toSide"][i];
            if self.sides[i].is_some() && (self.clear[i] || self.indices[i].is_some()) {
                return Err(error(
                    Code::UnsupportedProperty,
                    "a named side needs an attached end without an explicit site index",
                )
                .with_property_wire(side));
            }
            if self.clear[i] {
                if self.indices[i].is_some() {
                    return Err(error(
                        Code::UnsupportedProperty,
                        "a detached end has no connection site",
                    )
                    .with_property_wire(["fromIdx", "toIdx"][i]));
                }
                endpoints.clear[i] = previous.is_some();
                ids[i] = None;
                continue;
            }
            let reference = self.targets[i].as_deref();
            let number = reference.and_then(|s| s.trim().parse::<u32>().ok());
            let id = match (reference, number) {
                // An existing endpoint may refer into a group or to a missing
                // drawing. Its reported ID is never a positional selector.
                (_, Some(id)) if ids[i] == Some(id) => id,
                (Some(reference), number) => {
                    let handle = if let Some(n) = number {
                        let mut by_id = None;
                        for drawing in scene.iter().filter(|h| h.view().id() == Some(n)) {
                            if drawing.parent().is_some() || by_id.is_some() {
                                return Err(invalid());
                            }
                            by_id = Some(drawing);
                        }
                        if by_id.is_none() && current[1 - i].is_some_and(|(id, _)| id == n) {
                            return Err(error(
                                Code::InvalidValue,
                                "the other connector end refers to a missing drawing",
                            )
                            .with_property_wire(["from", "to"][i]));
                        }
                        // Only an unused ID can be a one-based frame position.
                        by_id
                            .or_else(|| scene.roots().nth(n.checked_sub(1)? as usize))
                            .ok_or_else(invalid)?
                    } else {
                        let path = crate::path::raw::path(reference)?;
                        let target = crate::path::resolve::get(&Nav::new(file), &path)?;
                        let Item::Tree(tree) = target.item() else {
                            return Err(invalid());
                        };
                        if tree.container.slide().map(|s| s as usize) != Some(slide)
                            || tree.handle.parent().is_some()
                        {
                            return Err(invalid());
                        }
                        tree.handle.clone()
                    };
                    if connector == Some(handle.position()) {
                        return Err(invalid());
                    }
                    let id = handle.view().id().ok_or_else(invalid)?;
                    endpoints.targets[i] = Some(handle);
                    id
                },
                (None, _) if self.indices[i].is_some() || self.sides[i].is_some() => {
                    previous
                        .ok_or_else(|| {
                            error(
                                Code::UnsupportedProperty,
                                "the connector end is not attached to a drawing",
                            )
                            .with_property_wire(
                                if self.sides[i].is_some() {
                                    ["fromSide", "toSide"][i]
                                } else {
                                    ["fromIdx", "toIdx"][i]
                                },
                            )
                        })?
                        .0
                },
                (None, _) => continue,
            };
            // Reapplying the reported ID must also retain a nonzero site.
            let idx = self.indices[i]
                .or_else(|| previous.filter(|p| p.0 == id).map(|p| p.1))
                .unwrap_or(0);
            if ids[i] != Some(id) {
                ids[i] = Some(id);
                retargeted = Some(i);
            }
            if previous != Some((id, idx)) {
                if previous.is_some_and(|p| p.0 == id)
                    && !scene.iter().any(|drawing| drawing.view().id() == Some(id))
                {
                    return Err(error(
                        Code::InvalidValue,
                        "cannot change the connection site because the attached drawing is missing",
                    )
                    .with_property_wire(["fromIdx", "toIdx"][i])
                    .with_suggestion("attach the connector end to an existing drawing first"));
                }
                endpoints.sites[i] = Some((id, idx));
            }
        }
        // Check the final pair so both ends can be swapped in one request.
        if let Some(i) = retargeted
            && ids[0] == ids[1]
        {
            return Err(error(
                Code::InvalidValue,
                "a connector cannot attach both ends to the same drawing",
            )
            .with_property_wire(["from", "to"][i]));
        }
        if endpoints.sites != [None; 2] || self.sides != [None; 2] {
            for (i, &target_id) in ids.iter().enumerate() {
                if endpoints.targets[i].is_none()
                    && let Some(id) = target_id
                {
                    endpoints.targets[i] = scene.roots().find(|h| h.view().id() == Some(id));
                }
                if let Some((id, idx)) = current[i]
                    && ids[i] == Some(id)
                {
                    endpoints.retained[i] = Some(idx);
                }
                if self.sides[i].is_some() {
                    endpoints.sites[i] = ids[i].map(|id| (id, 0));
                }
            }
        }
        // The connection writer cannot target just one compatibility
        // branch. Leave unchanged ends alone and identify the requested
        // change so a move of the whole drawing can still proceed.
        if scene.is_rewritten()
            && let Some(i) = (0..2).find(|&i| endpoints.clear[i] || endpoints.sites[i].is_some())
        {
            let key = if self.sides[i].is_some() {
                ["fromSide", "toSide"][i]
            } else if self.indices[i].is_some() {
                ["fromIdx", "toIdx"][i]
            } else {
                ["from", "to"][i]
            };
            return Err(error(
                Code::UnsupportedProperty,
                "connector ends cannot be edited across markup compatibility branches",
            )
            .with_property_wire(key));
        }
        if let Some(i) = self.sides.iter().position(Option::is_some)
            && (endpoints
                .connector
                .as_ref()
                .is_some_and(|c| c.parent().is_some() || c.view().bounds().is_none())
                || !endpoints.has_bounds())
        {
            return Err(error(
                Code::UnsupportedProperty,
                "positioning a side needs two attached drawings with bounds",
            )
            .with_property_wire(["fromSide", "toSide"][i]));
        }
        Ok(endpoints)
    }
}

impl Endpoints {
    fn has_bounds(&self) -> bool {
        self.targets
            .iter()
            .all(|h| h.as_ref().is_some_and(|t| target_bounds(t, "from").is_ok()))
    }

    pub(super) fn retarget(
        &mut self,
        input: &Connections,
        drawing: &mut DrawingFormat,
    ) -> Result<Option<(i64, i64, i64, i64)>> {
        let Some(connector) = &self.connector else {
            return Ok(None);
        };
        if self.sites == [None; 2] {
            return Ok(None);
        }
        // An end can point at a grouped or damaged drawing without local
        // bounds. Preserve the existing frame when only IDs can be updated.
        if connector.parent().is_some() || connector.view().bounds().is_none() || !self.has_bounds()
        {
            return Ok(None);
        }
        self.position(input, drawing).map(Some)
    }

    pub(super) fn position(
        &mut self,
        input: &Connections,
        drawing: &mut DrawingFormat,
    ) -> Result<(i64, i64, i64, i64)> {
        let [Some(start), Some(end)] = &self.targets else {
            return Err(error(
                Code::InvalidValue,
                "a connector with only one attached end needs explicit bounds (x, y, width and height) or a second target",
            )
            .with_property_wire(if self.targets[0].is_some() {
                "from"
            } else {
                "to"
            }));
        };
        let a = target_bounds(start, "from")?;
        let b = target_bounds(end, "to")?;
        let point = |handle: &Handle, b, other, i: usize| {
            connection_point(
                handle,
                b,
                other,
                input.indices[i].or(self.retained[i]),
                input.sides[i],
            )
        };
        let (x1, y1, from) = point(start, a, b, 0);
        let (x2, y2, to) = point(end, b, a, 1);
        self.sites[0] = self.sites[0].map(|(id, _)| (id, from));
        self.sites[1] = self.sites[1].map(|(id, _)| (id, to));
        let current = self
            .connector
            .as_ref()
            .and_then(|h| h.view().transform().ok().flatten());
        if x2 < x1 || current.as_ref().is_some_and(|t| t.flip_horizontal()) {
            drawing.flip_h.get_or_insert(x2 < x1);
        }
        if y2 < y1 || current.as_ref().is_some_and(|t| t.flip_vertical()) {
            drawing.flip_v.get_or_insert(y2 < y1);
        }
        Ok((x1.min(x2), y1.min(y2), (x2 - x1).abs(), (y2 - y1).abs()))
    }

    pub(super) fn attach(
        &self,
        edit: &mut litchi_pptx::opened::Edit,
        slide: usize,
        shape: Position,
    ) -> Result<()> {
        if self.sites != [None; 2] || self.clear != [false; 2] {
            let changes = std::array::from_fn(|i| {
                if self.clear[i] {
                    Some(None)
                } else {
                    self.sites[i].map(Some)
                }
            });
            edit.edit_connector_connections(slide, shape, changes)?;
        }
        Ok(())
    }
}

fn target_bounds(handle: &Handle, key: &'static str) -> Result<Bounds> {
    use litchi_drawingml::coordinate::{MAX_EMU, MIN_EMU};
    handle
        .view()
        .bounds()
        .filter(|b| {
            (MIN_EMU..=MAX_EMU).contains(&b.x())
                && (MIN_EMU..=MAX_EMU).contains(&b.y())
                && b.width() <= MAX_EMU
                && b.height() <= MAX_EMU
        })
        .ok_or_else(|| {
            error(
                Code::InvalidValue,
                "supply explicit connector bounds because the drawing has no usable bounds",
            )
            .with_property_wire(key)
        })
}

/// DrawingML preset sites start at the top and run towards the left for
/// rectangles and ellipses. The ellipse also has four diagonal sites.
fn preset_site(
    handle: &Handle,
    b: Bounds,
    index: Option<u32>,
    facing: (i64, i64),
) -> Option<(i64, i64, u32)> {
    use std::f64::consts::FRAC_1_SQRT_2 as D;
    static DIRECTIONS: [(f64, f64); 8] = [
        (0., -1.),
        (-D, -D),
        (-1., 0.),
        (-D, D),
        (0., 1.),
        (D, D),
        (1., 0.),
        (D, -D),
    ];
    let shape = handle.view();
    let geometry = Appearance::of_shape(shape).ok()?.geometry?;
    let stride = match geometry.as_str() {
        "rect"
        | "roundRect"
        | "round1Rect"
        | "diamond"
        | "flowChartProcess"
        | "flowChartDecision"
        | "flowChartTerminator" => 2,
        "ellipse" | "donut" | "flowChartConnector" => 1,
        _ => return None,
    };
    let transform = shape.transform().ok()??;
    let (sin, cos) = (f64::from(transform.rotation().value()) / 60_000.)
        .to_radians()
        .sin_cos();
    let flip_x = if transform.flip_horizontal() { -1. } else { 1. };
    let flip_y = if transform.flip_vertical() { -1. } else { 1. };
    // Map the facing direction back into the preset's local coordinates.
    // The same site determines both the stored index and the drawn endpoint.
    let index = match index {
        Some(i) => i,
        None => {
            let (x, y) = (facing.0 as f64, facing.1 as f64);
            let u = (x * cos + y * sin) * flip_x;
            let v = (y * cos - x * sin) * flip_y;
            let score = |i: usize| {
                let (dx, dy) = DIRECTIONS[i * stride];
                dx * u + dy * v
            };
            (0..DIRECTIONS.len() / stride).max_by(|&a, &b| score(a).total_cmp(&score(b)))? as u32
        },
    };
    let &(dx, dy) = DIRECTIONS.get((index as usize).checked_mul(stride)?)?;
    let (w, h) = (b.width() as f64 / 2., b.height() as f64 / 2.);
    let (dx, dy) = (dx * w * flip_x, dy * h * flip_y);
    Some((
        b.x() + (w + dx * cos - dy * sin).round() as i64,
        b.y() + (h + dx * sin + dy * cos).round() as i64,
        index,
    ))
}

fn connection_point(
    handle: &Handle,
    b: Bounds,
    other: Bounds,
    index: Option<u32>,
    side: Option<&str>,
) -> (i64, i64, u32) {
    let x = b.x() + b.width() / 2;
    let y = b.y() + b.height() / 2;
    let dx = other.x() + other.width() / 2 - x;
    let dy = other.y() + other.height() / 2 - y;
    let facing = match side {
        Some("top") => (0, -1),
        Some("bottom") => (0, 1),
        Some("left") => (-1, 0),
        Some("right") => (1, 0),
        Some("center") => return (x, y, 0),
        _ if dx == 0 && dy == 0 && index.is_none() => return (x, y, 0),
        _ if dx.abs() >= dy.abs() => (dx.signum(), 0),
        _ => (0, dy.signum()),
    };
    let index = if side.is_some() { None } else { index };
    if let Some(point) = preset_site(handle, b, index, facing) {
        return point;
    }
    // Unknown presets and unrecognised indices use the facing edge.
    let idx = index.unwrap_or(0);
    match facing {
        (1, _) => (b.x() + b.width(), y, idx),
        (-1, _) => (b.x(), y, idx),
        (_, 1) => (x, b.y() + b.height(), idx),
        (_, -1) => (x, b.y(), idx),
        _ => (x, y, idx),
    }
}
