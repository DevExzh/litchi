//! Put sibling drawings into a group, and dissolve a group into its members.
//!
//! A new group has the box around its members and maps it onto itself, so no
//! member changes. When a group is dissolved, each member takes over the
//! place, size, rotation and flips that the group gave it, and a member that
//! was painted with the fill of the group gets that fill as its own.

use std::ops::Range;

use litchi_core::edit::RefusalKind;
use litchi_drawingml::transform::{Transform, codec};

use super::{
    Node, Splices, bool_value, child, children, inherit_declarations, invalid, rewrite_properties,
    root, sppr_rank,
};
use crate::{Error, Result};

/// A full turn, in 60,000ths of a degree.
const TURN: i64 = 21_600_000;

fn refused(kind: RefusalKind, message: &'static str) -> Error {
    Error::refused(kind, "ungroup_drawing", message)
}

/// Where a group puts what is drawn in its child coordinates.
#[derive(Clone, Copy)]
struct Placement {
    /// The centre of the group, in the coordinates of its parent.
    to: (f64, f64),
    /// The centre of the child coordinates.
    from: (f64, f64),
    scale: (f64, f64),
    rotation: i64,
    flip_h: bool,
    flip_v: bool,
}

/// `x`, `y`, width and height of a transform, or of its child coordinates.
fn rect(t: &Transform, inner: bool) -> Option<[f64; 4]> {
    let (at, size) = if inner {
        (t.child_offset()?, t.child_extent()?)
    } else {
        (t.offset()?, t.extent()?)
    };
    Some([
        at.x().as_emu()? as f64,
        at.y().as_emu()? as f64,
        size.width().as_emu() as f64,
        size.height().as_emu() as f64,
    ])
}

fn centre([x, y, w, h]: [f64; 4]) -> (f64, f64) {
    (x + w / 2., y + h / 2.)
}

impl Placement {
    /// `None` for a group that leaves its members where they are.
    fn of(t: &Transform) -> Result<Option<Self>> {
        let incomplete = || {
            refused(
                RefusalKind::UnsupportedContent,
                "the group has no complete position and size",
            )
        };
        let outer = rect(t, false).ok_or_else(incomplete)?;
        let inner = if t.child_offset().is_none() && t.child_extent().is_none() {
            outer
        } else {
            rect(t, true).ok_or_else(incomplete)?
        };
        let rotation = i64::from(t.rotation().value()).rem_euclid(TURN);
        let (flip_h, flip_v) = (t.flip_horizontal(), t.flip_vertical());
        if outer == inner && rotation == 0 && !flip_h && !flip_v {
            return Ok(None);
        }
        let scale = |outer: f64, inner: f64| if inner > 0. { outer / inner } else { 1. };
        Ok(Some(Self {
            to: centre(outer),
            from: centre(inner),
            scale: (scale(outer[2], inner[2]), scale(outer[3], inner[3])),
            rotation,
            flip_h,
            flip_v,
        }))
    }

    /// The transform element of a member, as it is without the group.
    fn apply(&self, xfrm: &[u8], model: bool) -> Result<Vec<u8>> {
        let old = codec::read(xfrm, &codec::Limits::DEFAULT)?;
        let local = rect(&old, false).ok_or_else(unplaced)?;
        let angle = i64::from(old.rotation().value()).rem_euclid(TURN);
        // A member that lies on its side is stretched along its own axes. One
        // flip turns the angle the other way round, which decides at exactly
        // an eighth of a turn, as in PowerPoint.
        let seen = if old.flip_horizontal() == old.flip_vertical() {
            angle
        } else {
            -angle
        };
        let sideways = (TURN / 8..TURN * 3 / 8).contains(&seen.rem_euclid(TURN / 2));
        let (sx, sy) = if sideways {
            (self.scale.1, self.scale.0)
        } else {
            self.scale
        };
        let (w, h) = ((local[2] * sx).round(), (local[3] * sy).round());
        let mirror = |flip: bool| if flip { -1. } else { 1. };
        let (cx, cy) = centre(local);
        let dx = (cx - self.from.0) * self.scale.0 * mirror(self.flip_h);
        let dy = (cy - self.from.1) * self.scale.1 * mirror(self.flip_v);
        let (sin, cos) = match self.rotation {
            0 => (0., 1.),
            5_400_000 => (1., 0.),
            10_800_000 => (0., -1.),
            16_200_000 => (-1., 0.),
            a => (a as f64 / 60_000.).to_radians().sin_cos(),
        };
        let x = (self.to.0 + cos * dx - sin * dy - w / 2.).round() as i64;
        let y = (self.to.1 + sin * dx + cos * dy - h / 2.).round() as i64;
        // A 3D frame carries the group's effective extent already. Its
        // origin, like the fallback picture's, is still local.
        let (w, h) = if model {
            (local[2] as i64, local[3] as i64)
        } else {
            (w as i64, h as i64)
        };
        // One mirror turns a rotation the other way round.
        let own = if self.flip_h == self.flip_v {
            angle
        } else {
            -angle
        };
        let turned = (own + self.rotation).rem_euclid(TURN);
        let turned = (turned != 0).then(|| turned.to_string());
        let flip = |old: bool, group: bool| (old != group).then(|| bool_value(true));
        boxed(
            xfrm,
            [x, y, w, h],
            &[
                (b"rot", turned.as_deref().map(str::as_bytes)),
                (b"flipH", flip(old.flip_horizontal(), self.flip_h)),
                (b"flipV", flip(old.flip_vertical(), self.flip_v)),
            ],
        )
    }
}

fn unplaced() -> Error {
    refused(
        RefusalKind::UnsupportedContent,
        "the drawing has no position and size of its own",
    )
}

/// Refuse a box that no transform can hold.
fn in_range([x, y, w, h]: [i64; 4]) -> Result<()> {
    let _ = litchi_drawingml::transform::Point::emu(x, y)?;
    let _ = litchi_drawingml::transform::Size::emu(w, h)?;
    Ok(())
}

/// Replace the offset and extent of a transform and change its attributes.
/// A group's child coordinates stay as they are.
fn boxed(
    xfrm: &[u8],
    [x, y, w, h]: [i64; 4],
    attributes: &[(&[u8], Option<&[u8]>)],
) -> Result<Vec<u8>> {
    in_range([x, y, w, h])?;
    let node = root(xfrm)?;
    let kids = children(xfrm, &node)?;
    let mut splices = Splices::new();
    splices.replace(
        0..node.open_end,
        super::rewrite_start_tag(&xfrm[..node.open_end], attributes, false)?,
    );
    for (name, keys, values) in [
        (b"off", [b"x".as_slice(), b"y"], [x, y]),
        (b"ext", [b"cx", b"cy"], [w, h]),
    ] {
        let kid = child(xfrm, &kids, name).ok_or_else(unplaced)?;
        let values = values.map(|v| v.to_string());
        splices.replace(
            kid.span.clone(),
            rewrite_properties(
                &xfrm[kid.span.clone()],
                &[
                    (keys[0], Some(values[0].as_bytes())),
                    (keys[1], Some(values[1].as_bytes())),
                ],
                &[],
                |_| 0,
            )?,
        );
    }
    splices.apply(xfrm)
}

/// What replaces the group fill of a member.
enum Fill {
    /// The group is itself painted with the fill of its parent.
    Inherited,
    None,
    Own(Vec<u8>),
}

fn part<'n>(xml: &[u8], kids: &'n [Node], name: &[u8]) -> Result<&'n Node> {
    child(xml, kids, name).ok_or_else(|| invalid("a grouped drawing has no properties"))
}

/// Where a drawing goes.
enum Place {
    /// It stays where it is.
    Same,
    /// It leaves this group.
    Out(Placement),
    /// It takes this position and size.
    At(u32, [i64; 4]),
}

fn drawing_id(xml: &[u8], node: &Node) -> Result<Option<u32>> {
    for properties in children(xml, node)? {
        if properties.local(xml).starts_with(b"nv")
            && let Some(id) = child(xml, &children(xml, &properties)?, b"cNvPr")
        {
            return Ok(super::element_attribute(&xml[id.span.clone()], b"id")?
                .and_then(|value| value.trim().parse().ok()));
        }
    }
    Ok(None)
}

/// A drawing with another position and size, in every branch of its
/// alternate content.
pub(in crate::opened) fn reframed(element: &[u8], id: u32, to: [i64; 4]) -> Result<Vec<u8>> {
    placed(element, &Place::At(id, to), &Fill::Inherited)
}

fn is_model(xml: &[u8], kids: &[Node]) -> Result<bool> {
    let Some(graphic) = child(xml, kids, b"graphic") else {
        return Ok(false);
    };
    let contents = children(xml, graphic)?;
    let Some(data) = child(xml, &contents, b"graphicData") else {
        return Ok(false);
    };
    Ok(
        super::element_attribute(&xml[data.span.start..data.open_end], b"uri")?.as_deref()
            == Some(crate::model3d::GRAPHIC_URI),
    )
}

/// A drawing in its new place, with a fill of its own for that of the group.
fn placed(element: &[u8], place: &Place, fill: &Fill) -> Result<Vec<u8>> {
    let node = root(element)?;
    let kids = children(element, &node)?;
    let mut splices = Splices::new();
    let holder = match node.local(element) {
        b"AlternateContent" => {
            for branch in &kids {
                let drawings = children(element, branch)?;
                for kid in &drawings {
                    // A group transform applies to every member. An absolute
                    // placement applies only to the drawing being moved.
                    if let Place::At(id, _) = place
                        && drawings.len() > 1
                        && drawing_id(element, kid)? != Some(*id)
                    {
                        continue;
                    }
                    splices.replace(
                        kid.span.clone(),
                        placed(&element[kid.span.clone()], place, fill)?,
                    );
                }
            }
            return splices.apply(element);
        },
        b"graphicFrame" => {
            if let Place::Out(group) = place {
                if group.rotation != 0 || group.flip_h || group.flip_v {
                    return Err(refused(
                        RefusalKind::UnsupportedContent,
                        "a table, chart or diagram cannot take over the rotation or flip of the group",
                    ));
                }
                if group.scale != (1., 1.)
                    && memchr::memmem::find(element, b"drawingml/2006/table").is_some()
                {
                    return Err(refused(
                        RefusalKind::UnsupportedContent,
                        "a table cannot take over the scale of the group",
                    ));
                }
            }
            &node
        },
        b"grpSp" => part(element, &kids, b"grpSpPr")?,
        b"sp" | b"pic" | b"cxnSp" => part(element, &kids, b"spPr")?,
        _ if matches!(place, Place::Same) => return Ok(element.to_vec()),
        _ => {
            return Err(refused(
                RefusalKind::UnsupportedContent,
                "a member of the group is of a kind that cannot be placed",
            ));
        },
    };
    let inner = children(element, holder)?;
    if !matches!(place, Place::Same) {
        let span = child(element, &inner, b"xfrm")
            .ok_or_else(unplaced)?
            .span
            .clone();
        let xfrm = &element[span.clone()];
        let xfrm = match place {
            Place::Out(group) => group.apply(
                xfrm,
                node.local(element) == b"graphicFrame" && is_model(element, &kids)?,
            )?,
            Place::At(_, to) => boxed(xfrm, *to, &[])?,
            Place::Same => return Ok(element.to_vec()),
        };
        splices.replace(span, xfrm);
    }
    if let Some(old) = child(element, &inner, b"grpFill") {
        match fill {
            Fill::Inherited => {},
            Fill::None => splices.replace(
                old.span.clone(),
                super::drawing_format::empty(old.prefix(element), "noFill"),
            ),
            Fill::Own(bytes) => splices.replace(old.span.clone(), bytes.clone()),
        }
    }
    splices.apply(element)
}

/// Replace the group at `span` by its members.
pub(in crate::opened) fn dissolve(xml: &[u8], span: Range<usize>) -> Result<Vec<u8>> {
    let group = &xml[span.clone()];
    let node = root(group)?;
    if node.local(group) != b"grpSp" {
        return Err(refused(
            RefusalKind::UnsupportedContent,
            "the group has alternate content for other applications",
        ));
    }
    let kids = children(group, &node)?;
    let properties = part(group, &kids, b"grpSpPr")?;
    let own = children(group, properties)?;
    let place = match child(group, &own, b"xfrm") {
        Some(xfrm) => Placement::of(&codec::read(
            &group[xfrm.span.clone()],
            &codec::Limits::DEFAULT,
        )?)?
        .map_or(Place::Same, Place::Out),
        None => Place::Same,
    };
    let wrapper = &group[..node.open_end];
    let fill = match own.iter().find(|kid| sppr_rank(kid.local(group)) == 2) {
        None => Fill::None,
        Some(kid) if kid.local(group) == b"grpFill" => Fill::Inherited,
        Some(kid) => Fill::Own(inherit_declarations(
            &group[properties.span.start..properties.open_end],
            group[kid.span.clone()].to_vec(),
        )?),
    };
    let mut splices = Splices::new();
    splices.replace(span.start..span.start + node.open_end, Vec::new());
    splices.replace(span.start + node.close_start..span.end, Vec::new());
    for kid in &kids {
        let bytes = match kid.local(group) {
            b"nvGrpSpPr" | b"grpSpPr" | b"extLst" => Vec::new(),
            _ => inherit_declarations(wrapper, placed(&group[kid.span.clone()], &place, &fill)?)?,
        };
        splices.replace(
            span.start + kid.span.start..span.start + kid.span.end,
            bytes,
        );
    }
    splices.apply(xml)
}

/// The names of the elements that a new group is made of.
pub(in crate::opened) struct Wrapper<'a> {
    pub(in crate::opened) presentation: &'a str,
    pub(in crate::opened) drawing: &'a str,
    pub(in crate::opened) id: u32,
    pub(in crate::opened) name: &'a str,
    /// `x`, `y`, width and height of the box around the members.
    pub(in crate::opened) bounds: (i64, i64, i64, i64),
}

/// Put the drawings at `members`, in document order, into a new group that
/// stands where the topmost of them was.
pub(in crate::opened) fn enclose(
    xml: &[u8],
    members: &[Range<usize>],
    wrapper: &Wrapper<'_>,
) -> Result<Vec<u8>> {
    let (Some(first), Some(last)) = (members.first(), members.last()) else {
        return Err(invalid("a group needs members"));
    };
    let scope = litchi_ooxml_common::mce::InScopeNamespaces::at_offset(
        xml,
        first.start,
        &litchi_ooxml_common::mce::Limits::default(),
    )?;
    let declaration = |prefix: &str, uri: &str| {
        if scope.namespace(prefix.as_bytes()) == Some(uri.as_bytes()) {
            String::new()
        } else {
            format!(r#" xmlns:{prefix}="{uri}""#)
        }
    };
    let &Wrapper {
        presentation,
        drawing,
        id,
        name,
        bounds: (x, y, w, h),
    } = wrapper;
    if in_range([x, y, w, h]).is_err() {
        return Err(Error::refused(
            RefusalKind::UnsupportedContent,
            "group_drawings",
            "the box around the members leaves the coordinate range",
        ));
    }
    let head = format!(
        r#"<p:grpSp{}><p:nvGrpSpPr><p:cNvPr id="{id}" name="{}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr{}><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm></p:grpSpPr>"#,
        declaration("p", presentation),
        litchi_drawingml::lexical::escape_attribute(name),
        declaration("a", drawing),
    );
    let mut output = Vec::with_capacity(xml.len() + head.len() + 16);
    let mut cursor = 0;
    for member in members {
        output.extend_from_slice(&xml[cursor..member.start]);
        cursor = member.end;
    }
    output.extend_from_slice(head.as_bytes());
    for member in members {
        output.extend_from_slice(&xml[member.clone()]);
    }
    output.extend_from_slice(b"</p:grpSp>");
    output.extend_from_slice(&xml[last.end..]);
    Ok(output)
}
