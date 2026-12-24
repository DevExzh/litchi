//! Resolve endpoint references against the original slide before moving either end.
use super::super::connector::{IDS, SITES, bounds, points, reverse, route};
use super::{
    Item, Kind, Nav, Node, Odp, Plan, SemanticLimits, Values, WriteCommit, admit, commit_changes,
    object_kind, owned_path,
};
use crate::{
    Code, Error, Placement, Props, Result,
    format::odf_units::odf_length,
    value::{Length, Scalar},
};
use litchi_core::{FileFormat, Position};
use litchi_odp::scene::{Change, Connector, Object, ObjectRef, Scope};

#[derive(Debug, Default)]
pub(super) struct Request {
    targets: [Option<String>; 2],
    sites: [Option<u32>; 2],
    route: Option<&'static str>,
}

impl Request {
    pub(super) fn stage(&mut self, i: usize, value: Option<Scalar<'_>>) -> Result<()> {
        let invalid = || Error::new(Code::InvalidValue, "invalid connector property");
        match (i, value) {
            (0 | 1, Some(Scalar::Text(s))) => self.targets[i] = Some(s.to_owned()),
            (2 | 3, Some(Scalar::Int(n))) => {
                self.sites[i - 2] = Some(reverse(u32::try_from(n).map_err(|_| invalid())?))
            },
            (4, Some(Scalar::Text(s))) => {
                self.route = Some(match s.to_ascii_lowercase().as_str() {
                    "straight" | "straightconnector1" => "line",
                    "elbow" | "bentconnector2" | "bentconnector3" => "standard",
                    "curve" | "curvedconnector2" | "curvedconnector3" => "curve",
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

fn error(props: &Props<'_>, key: &str, code: Code, reason: &'static str) -> Error {
    let wire = props
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case(key))
        .map_or(key, |(k, _)| k.as_str());
    Error::new(code, reason)
        .with_format(FileFormat::Odp)
        .with_property_wire(wire)
}

fn resolve(file: &Odp, objects: &[Object], page: usize, value: &str) -> Option<usize> {
    if value.starts_with('/') {
        let path = crate::path::raw::path(value).ok()?;
        let node = crate::path::resolve::get(&Nav::new(file), &path).ok()?;
        let Item::Object(at, _) = node.item() else {
            return None;
        };
        return (at.page == page && at.path.len() == 1 && at.scope == Scope::Page)
            .then(|| at.path[0]);
    }
    let mut hits = objects
        .iter()
        .enumerate()
        .filter(|(_, o)| o.id() == Some(value));
    if let Some((n, _)) = hits.next() {
        return hits.next().is_none().then_some(n);
    }
    let n = value.parse::<usize>().ok()?.checked_sub(1)?;
    (n < objects.len()).then_some(n)
}

fn rectangle(object: &Object) -> Option<[i64; 4]> {
    if object.transform().is_some() {
        return None;
    }
    let [x, y, w, h] = [
        object.x().unwrap_or("0cm"),
        object.y().unwrap_or("0cm"),
        object.width()?,
        object.height()?,
    ]
    .map(|s| Length::parse(s).ok().map(Length::emu));
    let (x, y, w, h) = (x?, y?, w?, h?);
    Some([x, y, x.checked_add(w)?, y.checked_add(h)?])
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

fn prepare(
    file: &Odp,
    page: usize,
    object: Option<&Object>,
    values: &mut Values,
    props: &Props<'_>,
) -> Result<Connector> {
    let scene = file.scene()?;
    let objects = scene.pages()[page].objects();
    let xml = file.content_xml()?;
    let request = values.connector.take().unwrap_or_default();
    let mut edit = Connector::default();
    if let Some(label) = values.text.take()
        && object.is_none_or(|o| o.text() != label)
    {
        if object.is_some_and(|o| !scene.can_label_connector(o)) {
            return Err(error(
                props,
                "text",
                Code::UnsupportedProperty,
                "cannot replace a mixed connector label",
            ));
        }
        edit.text = Some(label);
    }
    edit.route = request
        .route
        .filter(|r| object.and_then(|o| route(file, o)) != Some(*r));
    let mut positions = [None; 2];
    let mut changed = [false; 2];
    let sites = request.sites;
    let mut rectangles = [None; 2];
    let mut key = "shape";
    let attr = |name| object.and_then(|o| scene.connector_attribute(xml, o, name));
    for i in 0..2 {
        if request.targets == [None, None] && sites == [None, None] {
            break;
        }
        let old = attr(IDS[i]);
        let site = attr(SITES[i]).and_then(|v| v.parse().ok()).unwrap_or(0);
        let target = request.targets[i].as_deref();
        let Some(value) = target.or(old.as_deref()) else {
            if sites[i].is_some() {
                return Err(error(
                    props,
                    SITE[i],
                    Code::UnsupportedProperty,
                    "attach this end before choosing a glue point",
                ));
            }
            continue;
        };
        let same = old.as_deref() == Some(value);
        let pos = resolve(file, objects, page, value);
        positions[i] = pos;
        let existing =
            same || pos.is_some_and(|n| old.is_some() && objects[n].id() == old.as_deref());
        if existing && sites[i].is_none_or(|s| s == site) {
            continue;
        }
        key = if existing { SITE[i] } else { END[i] };
        let Some(n) = pos else {
            return Err(error(
                props,
                key,
                Code::InvalidValue,
                "expected a drawing on the connector's slide",
            ));
        };
        let shape = &objects[n];
        if object.is_some_and(|o| std::ptr::eq(o, shape)) {
            return Err(error(
                props,
                key,
                Code::InvalidValue,
                "a connector cannot attach to itself",
            ));
        }
        if sites[i].is_some_and(|n| n > 3) {
            return Err(error(
                props,
                SITE[i],
                Code::UnsupportedProperty,
                "only rectangular glue points can be assigned",
            ));
        }
        rectangles[i] = rectangle(shape);
        changed[i] = true;
    }
    if changed.contains(&true) && positions[0] == positions[1] {
        return Err(error(
            props,
            key,
            Code::InvalidValue,
            "a connector requires distinct targets",
        ));
    }
    let axes = std::mem::take(&mut values.geometry);
    if object.is_some()
        && axes.iter().all(Option::is_none)
        && !changed.contains(&true)
        && edit.route.is_none()
    {
        return Ok(edit);
    }
    let old = object.and_then(|o| points(file, o));
    let mut coords = old.unwrap_or([0, 0, 914400, 0]);
    let explicit = axes.iter().all(Option::is_some);
    for i in 0..2 {
        if !changed[i] {
            continue;
        }
        let n = positions[i].expect("resolved target");
        let other = positions[1 - i]
            .and_then(|p| rectangle(&objects[p]))
            .map(center);
        let site = match rectangles[i] {
            Some(rect @ [x, y, u, v]) => {
                let c = center(rect);
                let site = sites[i].unwrap_or_else(|| other.map_or(0, |b| facing(c, b)));
                let pair = [[c[0], y], [u, c[1]], [c[0], v], [x, c[1]]][site as usize];
                coords[2 * i..2 * i + 2].copy_from_slice(&pair);
                site
            },
            None if explicit => sites[i].unwrap_or(0),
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
        edit.ends[i] = Some((n, site));
    }
    let mut box_ = bounds(coords).ok_or_else(|| {
        error(
            props,
            key,
            Code::InvalidValue,
            "connector extent is too large",
        )
    })?;
    for (i, value) in axes.into_iter().enumerate() {
        if let Some(v) = value {
            key = AXIS[i];
            box_[i] = Length::parse(&v)
                .map_err(|_| error(props, key, Code::InvalidValue, "invalid coordinate"))?
                .emu();
        }
    }
    for i in 0..2 {
        let reverse = coords[i] > coords[i + 2];
        coords[i] = box_[i];
        coords[i + 2] = box_[i].checked_add(box_[i + 2]).ok_or_else(|| {
            error(
                props,
                key,
                Code::InvalidValue,
                "connector coordinate overflow",
            )
        })?;
        if reverse {
            coords.swap(i, i + 2)
        }
    }
    if Some(coords) != old || changed.contains(&true) || edit.route.is_some() {
        if object.is_some_and(|o| o.transform().is_some()) {
            return Err(error(
                props,
                key,
                Code::UnsupportedProperty,
                "cannot reroute a transformed connector",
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
    let connector = prepare(node.file(), at.page, node.object(), values, props)?;
    if connector != Connector::default() {
        plan.staged = plan
            .staged
            .saturating_add(connector.text.as_ref().map_or(0, String::len));
        plan.cell_text.push(Change::SetConnector {
            object: at.clone(),
            connector: Box::new(connector),
        });
    }
    Ok(())
}

pub(super) fn add(
    file: &Odp,
    parent: &Node<'_>,
    page: usize,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "connectors require end placement",
        ));
    }
    let mut values = admit(None, Kind::Connector, node.props(), limits)?;
    let mut connector = prepare(file, page, None, &mut values, node.props())?;
    connector.route.get_or_insert("line");
    connector.name = values.name;
    let ordinal = file.scene()?.pages()[page]
        .objects()
        .iter()
        .filter(|o| object_kind(o) == Kind::Connector)
        .count();
    let commit = commit_changes(
        file,
        &[Change::InsertConnector {
            page,
            connector: Box::new(connector),
            properties: values.graphic,
        }],
        limits,
    )?;
    let mut steps = parent.steps().to_vec();
    steps.push(crate::node::PathStep::at(
        "connector",
        Position::new(ordinal),
    ));
    Ok((commit, owned_path(&steps)))
}
