//! Resolve connector endpoints and place them on DrawingML preset sites.
use super::{DrawingFormat, Handle, Item, Nav, Position, Pptx, error, placement, sites};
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
    previous: [Option<(u32, u32)>; 2],
    connector: Option<Handle>,
    keys: [&'static str; 2],
}

impl Connections {
    pub(super) fn resolve(
        &self,
        file: &Pptx,
        slide: usize,
        connector: Option<Position>,
        group: Option<&Handle>,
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
        endpoints.previous = current;
        endpoints.keys = std::array::from_fn(|i| {
            if self.sides[i].is_some() {
                ["fromSide", "toSide"][i]
            } else if self.indices[i].is_some() {
                ["fromIdx", "toIdx"][i]
            } else {
                ["from", "to"][i]
            }
        });
        let parent = endpoints
            .connector
            .as_ref()
            .and_then(Handle::parent)
            .map(|h| h.position());
        let available = |h: &Handle| match group {
            Some(owner) => h.parent().is_some_and(|p| p.position() == owner.position()),
            None => h.parent().is_none_or(|p| Some(p.position()) == parent),
        };
        let mut ids = current.map(|end| end.map(|site| site.0));
        let mut retargeted = None;
        for (i, previous) in current.into_iter().enumerate() {
            let invalid = || {
                error(
                    Code::InvalidValue,
                    if group.is_some() {
                        "expected a drawing in the connector's group"
                    } else {
                        "expected a top-level drawing on the connector's slide"
                    },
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
                            if !available(&drawing) || by_id.is_some() {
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
                            .or_else(|| {
                                group
                                    .map_or_else(|| scene.roots(), Handle::children)
                                    .nth(n.checked_sub(1)? as usize)
                            })
                            .ok_or_else(invalid)?
                    } else {
                        let path = crate::path::raw::path(reference)?;
                        let target = crate::path::resolve::get(&Nav::new(file), &path)?;
                        let Item::Tree(tree) = target.item() else {
                            return Err(invalid());
                        };
                        if tree.container.slide().map(|s| s as usize) != Some(slide)
                            || !available(&tree.handle)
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
            // A changed reference starts from the old index. It is checked
            // against the new target's sites once both ends are known.
            let idx = self.indices[i]
                .or_else(|| previous.map(|p| p.1))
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
                    endpoints.targets[i] = scene
                        .iter()
                        .find(|h| available(h) && h.view().id() == Some(id));
                }
                if self.sides[i].is_some() {
                    endpoints.sites[i] = ids[i].map(|id| (id, 0));
                }
            }
        }
        for (i, old) in current.into_iter().enumerate() {
            if self.indices[i].is_none()
                && self.sides[i].is_none()
                && let Some((id, idx)) = endpoints.sites[i]
                && old.is_some_and(|old| old.0 != id)
            {
                endpoints.sites[i] = Some((id, endpoints.carried_index(i, idx)));
            }
        }
        Ok(endpoints)
    }

    fn side_error(&self, i: usize) -> crate::Error {
        error(
            Code::UnsupportedProperty,
            "the target has no usable connection site for this side",
        )
        .with_property_wire(["fromSide", "toSide"][i])
    }
}

impl Endpoints {
    /// Keep an index carried over from the previous target only if the new
    /// target has that site. Otherwise use the site facing the other end,
    /// or zero for a target whose sites are unknown.
    fn carried_index(&self, i: usize, idx: u32) -> u32 {
        let (Some(connector), Some(target)) = (&self.connector, &self.targets[i]) else {
            return 0;
        };
        let Ok(b) = target_bounds(target, "from") else {
            return 0;
        };
        let mid = placement::center(b);
        if sites::point(target, b, mid, Some(idx), None).is_some() {
            return idx;
        }
        // An opposite end that changes too no longer lies where it is drawn.
        let other = if self.sites[1 - i].is_some() {
            self.targets[1 - i].as_ref().and_then(|h| {
                let b = target_bounds(h, "from").ok()?;
                placement::local(connector, h, placement::center(b))
            })
        } else {
            let shape = connector.view();
            shape
                .bounds()
                .zip(shape.transform().ok().flatten())
                .map(|(b, t)| placement::ends(b, &t)[1 - i])
        };
        let other = other
            .and_then(|p| placement::outward(connector, target, p))
            .unwrap_or(mid);
        sites::point(target, b, other, None, None).map_or(0, |(_, n)| n)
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
        let shape = connector.view();
        let (Some(b), Ok(Some(t))) = (shape.bounds(), shape.transform()) else {
            if let Some(i) = input.sides.iter().position(Option::is_some) {
                return Err(input.side_error(i));
            }
            return Ok(None);
        };
        // The opposite end can be free or manually placed. Recover both
        // drawn positions from the original frame before moving either.
        let old = placement::ends(b, &t);
        let mut ends = old;
        for (i, site) in self.sites.iter_mut().enumerate() {
            let Some((_, idx)) = site else { continue };
            let side = input.sides[i];
            let point = self.targets[i].as_ref().and_then(|target| {
                let b = target_bounds(target, "from").ok()?;
                let (p, n) =
                    sites::point(target, b, old[1 - i], side.is_none().then_some(*idx), side)?;
                Some((placement::local(connector, target, p)?, n))
            });
            if let Some((p, n)) = point {
                *idx = n;
                if *site == self.previous[i] {
                    *site = None;
                    // Quantising the centre and extents can displace a
                    // resolved site by one EMU. Never accumulate that
                    // rounding on a repeated named-side assignment.
                    if (p[0] - old[i][0]).abs() <= 1. && (p[1] - old[i][1]).abs() <= 1. {
                        continue;
                    }
                }
                ends[i] = p;
            } else if side.is_some() {
                return Err(input.side_error(i));
            }
        }
        if ends == old {
            return Ok(None);
        }
        let fixed = (0..2).find(|&i| ends[i] == old[i]).map(|i| old[i]);
        Ok(Some(placement::frame(ends, Some(&t), fixed, drawing)))
    }

    pub(super) fn position(
        &mut self,
        input: &Connections,
        drawing: &mut DrawingFormat,
    ) -> Result<(i64, i64, i64, i64)> {
        let [Some(start), Some(end)] = &self.targets else {
            if let Some(i) = input.sides.iter().position(Option::is_some) {
                return Err(input.side_error(i));
            }
            return Err(error(
                Code::InvalidValue,
                "a connector with only one attached end needs explicit bounds (x, y, width and height) or a second target",
            )
            .with_property_wire(if self.targets[0].is_some() { "from" } else { "to" }));
        };
        let bounds = [target_bounds(start, "from")?, target_bounds(end, "to")?];
        let mut ends = bounds.map(placement::center);
        for (i, handle) in [start, end].into_iter().enumerate() {
            let other = placement::center(bounds[1 - i]);
            let b = bounds[i];
            if let Some((p, idx)) = sites::point(handle, b, other, input.indices[i], input.sides[i])
            {
                ends[i] = p;
                self.sites[i] = self.sites[i].map(|(id, _)| (id, idx));
            } else if input.sides[i].is_some() {
                return Err(input.side_error(i));
            } else {
                // A new connector has no previous frame. Keep the placement
                // used by the original add command for an unrecognised site.
                let [x, y] = sites::facing(ends[i], other);
                ends[i][0] += x * b.width() as f64 * 0.5;
                ends[i][1] += y * b.height() as f64 * 0.5;
            }
        }
        Ok(placement::frame(ends, None, None, drawing))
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
            edit.edit_connector_connections(slide, shape, changes)
                .map_err(|e| {
                    let end = e.refusal().map(|r| r.operation());
                    let err = crate::Error::from(e);
                    match end {
                        Some("from") => err.with_property_wire(self.keys[0]),
                        Some("to") => err.with_property_wire(self.keys[1]),
                        _ => err,
                    }
                })?;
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
