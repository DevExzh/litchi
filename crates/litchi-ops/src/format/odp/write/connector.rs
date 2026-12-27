//! Resolve endpoint references against the original slide before moving either end.
use super::super::connector::{IDS, SITES, bounds, glue_points, points, rectangle, reverse, route};
use super::{Item, Kind, Nav, Node, Odp, Plan, SemanticLimits, Values, WriteCommit, admit};
use crate::{
    Code, Error, Placement, Props, Result,
    format::odf_units::odf_length,
    value::{Length, Scalar},
};
use litchi_core::FileFormat;
use litchi_odp::scene::{Change, Connector, Object, ObjectRef, Scope};

#[derive(Debug, Default)]
pub(super) struct Request {
    targets: [Option<String>; 2],
    axes: [Option<i64>; 4],
    sites: [Option<u32>; 2],
    sides: [Option<u32>; 2],
    replay: bool,
    route: Option<&'static str>,
}

impl Request {
    pub(super) fn stage(&mut self, i: u8, value: Option<Scalar<'_>>) -> Result<()> {
        let i = usize::from(i);
        let invalid = || Error::new(Code::InvalidValue, "invalid connector property");
        match (i, value) {
            (0 | 1, Some(Scalar::Text(s))) => self.targets[i] = Some(s.to_owned()),
            (2 | 3, Some(Scalar::Int(n))) => {
                self.sites[i - 2] = Some(reverse(u32::try_from(n).map_err(|_| invalid())?))
            },
            (9 | 10, Some(Scalar::Token(s))) => {
                let site = super::super::connector::SIDES
                    .index(s)
                    .expect("canonical side");
                if site == 4 {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "the target has no usable connection site for this side",
                    ));
                }
                self.sides[i - 9] = Some(reverse(site as u32));
            },
            (5..=8, Some(Scalar::Length(n))) => self.axes[i - 5] = Some(n.emu()),
            (4, Some(Scalar::Token(s))) => {
                self.route = Some(match s {
                    "straightConnector1" => "line",
                    "bentConnector3" => "standard",
                    "curvedConnector3" => "curve",
                    _ => return Err(invalid()),
                })
            },
            _ => return Err(invalid()),
        }
        Ok(())
    }
}

const END: [&str; 2] = ["from", "to"];
const SITE: [&str; 2] = ["fromIdx", "toIdx"];
const AXIS: [&str; 4] = ["x", "y", "width", "height"];

#[inline(never)]
fn error(props: &Props<'_>, key: &str, code: Code, reason: &'static str) -> Error {
    let wire = props
        .iter()
        .find(|(k, _)| {
            k.eq_ignore_ascii_case(key)
                || key == "lineWidth" && k.eq_ignore_ascii_case("line.width")
                || key == SITE[0] && k.eq_ignore_ascii_case("startIdx")
                || key == SITE[1] && k.eq_ignore_ascii_case("endIdx")
                || key == SITE[0] && k.eq_ignore_ascii_case("fromSide")
                || key == SITE[1] && k.eq_ignore_ascii_case("toSide")
        })
        .map_or(key, |(k, _)| k.as_str());
    Error::new(code, reason)
        .with_format(FileFormat::Odp)
        .with_property_wire(wire)
}

#[inline(never)]
pub(super) fn resolve(file: &Odp, objects: &[Object], page: usize, value: &str) -> Option<usize> {
    if value.starts_with('/') {
        let path = crate::path::raw::path(value).ok()?;
        let node = crate::path::resolve::get(&Nav::new(file), &path).ok()?;
        let Item::Object(at, _) = node.item() else {
            return None;
        };
        return (at.page == page && at.path.len() == 1 && at.scope == Scope::Page)
            .then(|| at.path[0]);
    }
    // A legal XML ID cannot start with a decimal digit.
    if let Ok(number) = value.parse::<usize>() {
        return number.checked_sub(1).filter(|n| *n < objects.len());
    }
    let mut hits = objects
        .iter()
        .enumerate()
        .filter(|(_, o)| o.id() == Some(value));
    let (n, _) = hits.next()?;
    hits.next().is_none().then_some(n)
}

fn center([x, y, u, v]: [i64; 4]) -> [i64; 2] {
    [x.midpoint(u), y.midpoint(v)]
}

fn facing(a: [i64; 2], b: [i64; 2]) -> u32 {
    if a[0].abs_diff(b[0]) >= a[1].abs_diff(b[1]) {
        if a[0] <= b[0] { 1 } else { 3 }
    } else if a[1] <= b[1] {
        2
    } else {
        0
    }
}

// Find the two diagonally opposite corners without summing coordinates.
// An unattached end must never be placed back on the chosen glue point.
fn single_end(
    coords: &mut [i64; 4],
    i: usize,
    sites: [[i64; 2]; 4],
    site: Option<u32>,
    axes: [Option<i64>; 4],
) -> u32 {
    let mut edges = [[0; 2]; 2];
    for axis in 0..2 {
        let a = coords[axis];
        let b = coords[axis + 2];
        let low = axes[axis].unwrap_or(a.min(b));
        edges[axis] = [
            low,
            axes[axis + 2].map_or(a.max(b), |n| low.saturating_add(n)),
        ];
    }
    let distance = |a: i64, [lo, hi]: [i64; 2]| a.abs_diff(lo).min(a.abs_diff(hi));
    let n = site.map_or_else(
        || {
            (0..4)
                .min_by_key(|&n| {
                    distance(sites[n][0], edges[0]).saturating_add(distance(sites[n][1], edges[1]))
                })
                .unwrap_or(0)
        },
        |n| n as usize,
    );
    for axis in 0..2 {
        let point = sites[n][axis];
        let [lo, hi] = edges[axis];
        let far = if point.abs_diff(lo) <= point.abs_diff(hi) {
            hi
        } else {
            lo
        };
        // With no explicit bounds retarget only the attached end unless
        // the old free end is precisely the corner we are attaching.
        let free = 2 * (1 - i) + axis;
        if axes[axis].is_some() || axes[axis + 2].is_some() || coords[free] == point {
            coords[free] = far;
        }
        coords[2 * i + axis] = point;
    }
    n as u32
}

#[derive(Clone, Copy)]
struct Target<'a> {
    object: &'a Object,
    position: Option<usize>,
    transformed: bool,
}

// Existing connector IDs can point into a group. Such a site edit
// reuses the reference instead of assigning the enclosing group's ID.
fn member<'a>(drawings: &'a [Object], id: &str, transformed: bool) -> Option<Target<'a>> {
    for drawing in drawings {
        let turned = transformed || drawing.transform().is_some();
        for child in drawing.children() {
            if child.id() == Some(id) {
                return Some(Target {
                    object: child,
                    position: None,
                    transformed: turned || child.transform().is_some(),
                });
            }
        }
        if !drawing.children().is_empty()
            && let Some(child) = member(drawing.children(), id, turned)
        {
            return Some(child);
        }
    }
    None
}

fn count_ids(objects: &[Object], ids: &mut std::collections::HashMap<String, usize>) {
    for target in objects {
        if let Some(id) = target.id() {
            *ids.entry(id.to_owned()).or_default() += 1;
        }
        if !target.children().is_empty() {
            count_ids(target.children(), ids);
        }
    }
}

#[inline(never)]
fn attachments(
    file: &Odp,
    page: usize,
    object: Option<&Object>,
    request: &Request,
    props: &Props<'_>,
    edit: &mut Connector,
    grouped: &mut [Option<u32>; 2],
    coords: &mut [i64; 4],
) -> Result<&'static str> {
    let invalid = |key, msg| error(props, key, Code::InvalidValue, msg);
    let refuse = |key, msg| error(props, key, Code::UnsupportedProperty, msg);
    let explicit = request.axes.iter().all(Option::is_some);
    let mut sites = request.sites;
    let scene = file.scene()?;
    let objects = scene.pages()[page].objects();
    let xml = file.content_xml()?;
    let mut positions = [None; 2];
    let mut changed = [false; 2];

    let mut key = "shape";
    let attr = |name| object.and_then(|o| scene.connector_attribute(xml, o, name));
    for i in 0..2 {
        let old = attr(IDS[i]);
        let site = attr(SITES[i]).and_then(|v| v.parse().ok());
        let target = request.targets[i].as_deref();
        if let Some(side) = request.sides[i]
            && sites[i].replace(side).is_some()
        {
            return Err(refuse(
                ["fromSide", "toSide"][i],
                "a named side needs an attached end without an explicit site index",
            ));
        }
        if target.is_some_and(|v| {
            v.is_empty() || v.eq_ignore_ascii_case("none") || v.eq_ignore_ascii_case("clear")
        }) {
            if sites[i].is_some() {
                return Err(refuse(SITE[i], "a detached end has no connection site"));
            }
            edit.clear[i] = old.is_some() || attr(SITES[i]).is_some();
            continue;
        }
        let Some(value) = target.or(old.as_deref()) else {
            if sites[i].is_some() {
                return Err(refuse(
                    SITE[i],
                    "attach this end before choosing a glue point",
                ));
            }
            continue;
        };
        let same = old.as_deref() == Some(value);
        let pos = resolve(file, objects, page, value);
        positions[i] = match pos {
            Some(n) => Some(Target {
                object: &objects[n],
                position: Some(n),
                transformed: false,
            }),
            None if same => member(objects, value, false),
            None => None,
        };
        let existing =
            same || pos.is_some_and(|n| old.is_some() && objects[n].id() == old.as_deref());
        if existing && (sites[i].is_none() || sites[i] == site) {
            sites[i] = site;
            continue;
        }
        key = if existing { SITE[i] } else { END[i] };
        let Some(resolved) = positions[i] else {
            if existing {
                return Err(refuse(
                    key,
                    "the existing connector target cannot be resolved",
                ));
            }
            return Err(invalid(
                key,
                "expected a top-level drawing on the connector's slide",
            ));
        };
        let shape = resolved.object;
        if resolved.transformed || resolved.position.is_none() && rectangle(shape).is_none() {
            return Err(refuse(
                key,
                "cannot locate a safe glue point inside this group",
            ));
        }
        if object.is_some_and(|o| std::ptr::eq(o, shape)) {
            return Err(invalid(key, "a connector cannot attach to itself"));
        }
        if let Some(id) = shape.id() {
            let ids = file.0.connector_ids.get_or_init(|| {
                let mut ids = std::collections::HashMap::new();
                for slide in scene.pages() {
                    count_ids(slide.objects(), &mut ids);
                }
                ids
            });
            if ids.get(id) != Some(&1) || !scene.can_attach_connector(xml, shape) {
                return Err(refuse(
                    key,
                    "the target needs a unique, consistent drawing ID",
                ));
            }
        }
        if sites[i].is_some_and(|n| n > 3) {
            return Err(refuse(
                SITE[i],
                "only rectangular glue points can be assigned",
            ));
        }

        changed[i] = true;
    }
    if changed.contains(&true)
        && matches!(positions, [Some(a), Some(b)] if std::ptr::eq(a.object,b.object))
    {
        return Err(invalid(key, "a connector requires distinct targets"));
    }
    let single = positions.iter().flatten().count() == 1;
    // A replay with one fixed end must orient both axes from that point.
    // The automatic end's stored corner can differ from its facing side.
    let one_fixed = request.replay && explicit && sites.iter().flatten().count() == 1;
    if object.is_none() && !explicit && single {
        return Err(invalid(key, "a single attachment needs all four bounds"));
    }
    for i in 0..2 {
        let Some(resolved) = positions[i]
            .filter(|_| changed[i] || (single && explicit && sites[i].is_some_and(|v| v < 4)))
        else {
            continue;
        };
        if one_fixed && sites[i].is_none() {
            edit.ends[i] = resolved.position.map(|n| (n, None));
            continue;
        }
        let other = positions[1 - i]
            .filter(|p| !p.transformed)
            .and_then(|p| rectangle(p.object))
            .map(center);
        let site = match rectangle(resolved.object) {
            Some(rect) => {
                let pairs = glue_points(rect);
                if single || one_fixed {
                    single_end(coords, i, pairs, sites[i], request.axes)
                } else {
                    let site =
                        sites[i].unwrap_or_else(|| other.map_or(0, |b| facing(center(rect), b)));
                    coords[2 * i..2 * i + 2].copy_from_slice(&pairs[site as usize]);
                    site
                }
            },
            None if explicit => {
                if single && changed[i] {
                    *coords = [0; 4];
                }
                sites[i].unwrap_or(0)
            },
            None => {
                return Err(error(
                    props,
                    if request.targets[i].is_some() {
                        END[i]
                    } else {
                        SITE[i]
                    },
                    Code::UnsupportedProperty,
                    "this target needs explicit connector bounds",
                ));
            },
        };
        if changed[i] {
            // An ordinary add chooses a fixed side. On replay that choice
            // only orients the cached path: an omitted site stays automatic.
            if let Some(n) = resolved.position {
                edit.ends[i] = Some((n, if request.replay { sites[i] } else { Some(site) }));
            } else {
                grouped[i] = Some(site);
            }
        }
    }
    Ok(key)
}

fn prepare(
    file: &Odp,
    page: usize,
    object: Option<&Object>,
    values: &mut Values,
    props: &Props<'_>,
    grouped: &mut [Option<u32>; 2],
) -> Result<Connector> {
    let scene = file.scene()?;
    let xml = file.content_xml()?;
    let invalid = |key, msg| error(props, key, Code::InvalidValue, msg);
    let refuse = |key, msg| error(props, key, Code::UnsupportedProperty, msg);
    let empty = Request::default();
    let request = values.connector.as_deref().unwrap_or(&empty);
    let mut edit = Connector::default();
    if let Some(label) = values.text.take()
        && object.is_none_or(|o| o.text() != label)
    {
        // Reject a bad label at its own batch item, before the shared splice.
        if label.chars().any(|c| {
            matches!(c, '\u{fffe}' | '\u{ffff}') || c < ' ' && !matches!(c, '\n' | '\r' | '\t')
        }) {
            return Err(invalid("text", "connector text must be valid XML"));
        }
        if !scene.can_label_connector(object) {
            return Err(refuse("text", "cannot replace a mixed connector label"));
        }
        edit.text = Some(label);
    }
    edit.route = request
        .route
        .filter(|r| object.and_then(|o| route(scene, xml, o)) != Some(*r));
    let axes = request.axes;
    let explicit = axes.iter().all(Option::is_some);
    if object.is_some()
        && axes.iter().all(Option::is_none)
        && request.targets == [None, None]
        && request.sites == [None, None]
        && request.sides == [None, None]
        && edit.route.is_none()
    {
        return Ok(edit);
    }
    let old = object.and_then(|o| points(scene, xml, o));
    // A free line starts one inch wide, as in the PPTX adapter.
    let mut coords = old.unwrap_or([0, 0, 914_400, 0]);
    let mut key = attachments(
        file,
        page,
        object,
        request,
        props,
        &mut edit,
        grouped,
        &mut coords,
    )?;
    let reroute = *grouped != [None; 2] || edit.ends != [None, None] || edit.route.is_some();
    if object.is_some() && old.is_none() && !explicit && edit.ends.contains(&None) {
        if !reroute && axes.iter().all(Option::is_none) {
            return Ok(edit);
        }
        let key = axes
            .iter()
            .position(Option::is_some)
            .map_or(key, |i| AXIS[i]);
        return Err(refuse(
            key,
            "supply all four bounds for a connector without coordinates",
        ));
    }
    let mut rect = bounds(coords).ok_or_else(|| invalid(key, "connector extent is too large"))?;
    for (i, value) in axes.into_iter().enumerate() {
        if let Some(v) = value {
            key = AXIS[i];
            rect[i] = v;
        }
    }
    for i in 0..2 {
        let reverse = coords[i] > coords[i + 2];
        coords[i] = rect[i];
        coords[i + 2] = rect[i]
            .checked_add(rect[i + 2])
            .ok_or_else(|| invalid(key, "connector coordinate overflow"))?;
        if reverse {
            coords.swap(i, i + 2)
        }
    }
    if Some(coords) != old || reroute {
        if !scene.can_route_connector() || object.is_some_and(|o| o.transform().is_some()) {
            return Err(refuse(
                key,
                "routing requires SVG coordinates without a transform",
            ));
        }
        edit.points = Some(coords.map(|v| odf_length(Length::from_emu(v))));
    }
    Ok(edit)
}

pub(super) fn set(
    node: &Node<'_>,
    at: &ObjectRef,
    values: &mut Values,
    props: &Props<'_>,
    plan: &mut Plan,
) -> Result<()> {
    // Route changes depend on other drawings. Independent labels and
    // strokes use the same per-object barrier as graphic style edits.
    plan.separate |= values.connector.is_some() || values.name.is_some();
    values.reads_style = true;
    let mut sites = [None; 2];
    let connector = prepare(
        node.file(),
        at.page,
        node.object(),
        values,
        props,
        &mut sites,
    )?;
    if connector.points.is_some() || connector.text.is_some() || connector.clear.contains(&true) {
        plan.staged = plan
            .staged
            .saturating_add(connector.text.as_ref().map_or(0, String::len));
        let connector = Box::new(connector);
        let object = at.clone();
        let change = if sites == [None; 2] {
            Change::SetConnector { object, connector }
        } else {
            Change::SetMemberSites {
                object,
                connector,
                sites,
            }
        };
        if values.graphic.is_empty() && values.name.is_none() && values.z_index.is_none() {
            plan.changes.push(change);
        } else {
            plan.cell_text.push(change);
        }
    } else if values.graphic.is_empty() {
        // A joined item reports a mutation. Let a no-op report its actual
        // result after any earlier writes to the same connector are published.
        plan.separate = true;
    }
    Ok(())
}

pub(super) fn add(
    file: &Odp,
    parent: &Node<'_>,
    page: usize,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "connectors require end placement",
        ));
    }
    let (change, z) = insertion(file, page, node, limits, replay)?;
    super::stack::add(
        parent,
        page,
        Kind::Connector,
        &[change],
        z,
        None,
        replay,
        limits,
    )
}

#[inline(never)]
pub(super) fn insertion(
    file: &Odp,
    page: usize,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
    replay: bool,
) -> Result<(Change, Option<u32>)> {
    let mut values = admit(file, None, Kind::Connector, node.props(), limits)?;
    if let Some(request) = &mut values.connector {
        request.replay = replay;
    }
    let mut connector = prepare(file, page, None, &mut values, node.props(), &mut [None; 2])?;
    connector.route.get_or_insert("line");
    connector.name = values.name;
    Ok((
        Change::InsertConnector {
            page,
            connector: Box::new(connector),
            properties: values.graphic,
        },
        values.z_index,
    ))
}
