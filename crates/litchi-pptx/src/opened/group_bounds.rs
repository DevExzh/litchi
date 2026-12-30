//! Refit the transforms of surviving groups after a child is removed.

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use litchi_core::xml::ReaderOrigin;
use litchi_drawingml::transform::Transform;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

use super::geometry::{Replacement, emit_replacements, is_dml, raw_attribute_value_span};
use crate::shape::{Bounds, Scene, Shape};
use crate::{Error, Result};

fn refusal(message: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedTarget,
        "remove_shape",
        message,
    )
}

#[derive(Clone, Copy)]
struct Rect {
    x: i64,
    y: i64,
    w: i64,
    h: i64,
}
impl From<Bounds> for Rect {
    fn from(b: Bounds) -> Self {
        Self {
            x: b.x(),
            y: b.y(),
            w: b.width(),
            h: b.height(),
        }
    }
}

impl Rect {
    fn center(self) -> (f64, f64) {
        (
            self.x as f64 + self.w as f64 / 2.,
            self.y as f64 + self.h as f64 / 2.,
        )
    }
    fn rotated_bounds(self, angle: i32) -> Self {
        if angle.rem_euclid(10_800_000) == 0 {
            return self;
        }
        let (sin, cos) = rotation(angle);
        let w = cos.abs() * self.w as f64 + sin.abs() * self.h as f64;
        let h = sin.abs() * self.w as f64 + cos.abs() * self.h as f64;
        let (cx, cy) = self.center();
        let x = (cx - w / 2.).floor() as i64;
        let y = (cy - h / 2.).floor() as i64;
        Self {
            x,
            y,
            w: (cx + w / 2.).ceil() as i64 - x,
            h: (cy + h / 2.).ceil() as i64 - y,
        }
    }
    fn union(self, b: Self) -> Self {
        let x = self.x.min(b.x);
        let y = self.y.min(b.y);
        Self {
            x,
            y,
            w: (self.x + self.w).max(b.x + b.w) - x,
            h: (self.y + self.h).max(b.y + b.h) - y,
        }
    }
}

fn rotation(angle: i32) -> (f64, f64) {
    match angle.rem_euclid(21_600_000) {
        0 => (0., 1.),
        5_400_000 => (1., 0.),
        10_800_000 => (0., -1.),
        16_200_000 => (-1., 0.),
        a => (f64::from(a) / 60_000.).to_radians().sin_cos(),
    }
}

#[derive(Clone, Copy)]
struct Fit {
    outer: Rect,
    children: Rect,
    implicit: bool,
}

/// An untransformed subgroup uses its parent's coordinate system. Its
/// visible children supply its extent even when the subgroup was not edited.
fn children_bounds<'a>(
    children: &mut dyn Iterator<Item = Shape<'a>>,
    fitted: &BTreeMap<usize, Fit>,
) -> Result<Option<Rect>> {
    let mut union = None;
    for child in children {
        let transform = child.transform()?;
        let outer = fitted
            .get(&child.common().index())
            .map(|fit| fit.outer)
            .or_else(|| child.bounds().map(Rect::from));
        let bounds = match (outer, child) {
            (Some(bounds), _) => bounds,
            (None, Shape::Group(group)) if transform.is_none() => {
                let Some(bounds) = children_bounds(&mut group.shapes(), fitted)? else {
                    continue;
                };
                bounds
            },
            _ => return Err(refusal("a surviving group child has no resolvable bounds")),
        };
        let bounds = bounds.rotated_bounds(transform.map_or(0, |t| t.rotation().value()));
        union = Some(union.map_or(bounds, |previous: Rect| previous.union(bounds)));
    }
    Ok(union)
}

/// `x`, `y`, width and height of the box around `shapes`, which share one
/// coordinate system. `None` when one of them has no bounds.
pub(super) fn around<'a>(
    shapes: &mut dyn Iterator<Item = Shape<'a>>,
) -> Option<(i64, i64, i64, i64)> {
    let Rect { x, y, w, h } = children_bounds(shapes, &BTreeMap::new()).ok()??;
    Some((x, y, w, h))
}

impl Shape<'_> {
    /// Outer frame and child rectangle of a group rebuilt around its members.
    /// Grouping uses the union of the rotated boxes as its child space.
    /// Refit the outer box to preserve the original mapping into the parent.
    #[doc(hidden)]
    pub fn regrouped_bounds<'a>(
        self,
        members: &mut dyn Iterator<Item = Shape<'a>>,
    ) -> Option<(Bounds, Bounds)> {
        let local = children_bounds(members, &BTreeMap::new()).ok()??;
        let outer = fit(self.bounds(), self.transform().ok()?, local)
            .ok()?
            .outer;
        Some((
            Bounds::new(outer.x, outer.y, outer.w, outer.h),
            Bounds::new(local.x, local.y, local.w, local.h),
        ))
    }
}

fn fit(outer: Option<Bounds>, transform: Option<Transform>, children: Rect) -> Result<Fit> {
    let Some(t) = transform else {
        return Ok(Fit {
            outer: children,
            children,
            implicit: true,
        });
    };
    let incomplete = || refusal("a group must have a complete coordinate transform to resize it");
    let outer = Rect::from(outer.ok_or_else(incomplete)?);
    let off = t.child_offset().ok_or_else(incomplete)?;
    let ext = t.child_extent().ok_or_else(incomplete)?;
    let old = Rect {
        x: off.x().as_emu().ok_or_else(incomplete)?,
        y: off.y().as_emu().ok_or_else(incomplete)?,
        w: ext.width().as_emu(),
        h: ext.height().as_emu(),
    };
    let scale = |extent: i64, child: i64| -> Result<f64> {
        if child > 0 {
            Ok(extent as f64 / child as f64)
        } else if extent == 0 {
            Ok(1.)
        } else {
            Err(incomplete())
        }
    };
    let sx = scale(outer.w, old.w)?;
    let sy = scale(outer.h, old.h)?;
    let (cx, cy) = children.center();
    let (old_x, old_y) = old.center();
    let (px, py) = outer.center();
    let dx = (cx - old_x) * sx * if t.flip_horizontal() { -1. } else { 1. };
    let dy = (cy - old_y) * sy * if t.flip_vertical() { -1. } else { 1. };
    let (sin, cos) = rotation(t.rotation().value());
    let w = (children.w as f64 * sx).round() as i64;
    let h = (children.h as f64 * sy).round() as i64;
    let x = (px + cos * dx - sin * dy - w as f64 / 2.).round() as i64;
    let y = (py + sin * dx + cos * dy - h as f64 / 2.).round() as i64;
    let _ = litchi_drawingml::transform::Point::emu(x, y)?;
    let _ = litchi_drawingml::transform::Size::emu(w, h)?;
    Ok(Fit {
        outer: Rect { x, y, w, h },
        children,
        implicit: false,
    })
}

pub(super) fn remove(
    xml: &[u8],
    scene: &Scene<'_>,
    spans: &[Range<usize>],
    removed: &BTreeSet<u32>,
    limit: usize,
) -> Result<Vec<u8>> {
    remove_from(xml, scene, spans, removed, limit, None)
}

/// A transaction with repeated removals keeps the original coordinate map.
/// Rounding an already rounded group extent would otherwise make its patch
/// depend on the order in which siblings were deleted.
pub(super) fn remove_from(
    xml: &[u8],
    scene: &Scene<'_>,
    spans: &[Range<usize>],
    removed: &BTreeSet<u32>,
    limit: usize,
    reference: Option<(&[u8], crate::shape::Limits)>,
) -> Result<Vec<u8>> {
    refit(xml, scene, spans, removed, limit, reference, None)
}

/// Refit the ancestors of deleted drawings or the group receiving a new child.
pub(super) fn refit(
    xml: &[u8],
    scene: &Scene<'_>,
    spans: &[Range<usize>],
    removed: &BTreeSet<u32>,
    limit: usize,
    reference: Option<(&[u8], crate::shape::Limits)>,
    inserted_into: Option<usize>,
) -> Result<Vec<u8>> {
    let mut edits: Vec<_> = spans
        .iter()
        .map(|span| Replacement {
            span: span.clone(),
            value: Vec::new(),
        })
        .collect();
    let mut ancestors = BTreeSet::new();
    let parents = scene
        .iter()
        .filter(|s| s.id().is_some_and(|id| removed.contains(&id)))
        .filter_map(|s| s.common().parent_index());
    for first in parents.chain(inserted_into) {
        let mut parent = Some(first);
        while let Some(index) = parent {
            let group = scene.at(index)?;
            if group.id().is_some_and(|id| removed.contains(&id)) || !ancestors.insert(index) {
                break;
            }
            parent = group.common().parent_index();
        }
    }
    if !ancestors.is_empty() {
        let reference = reference
            .filter(|(source, _)| !std::ptr::eq(*source, xml))
            .map(|(source, limits)| Scene::read(source, limits))
            .transpose()?;
        let original_groups: BTreeMap<_, _> = reference
            .iter()
            .flat_map(|s| s.iter())
            .filter_map(|shape| {
                if let Shape::Group(group) = shape {
                    Some((shape.id()?, group))
                } else {
                    None
                }
            })
            .collect();
        let mut fitted = BTreeMap::<usize, Fit>::new();
        for index in ancestors.into_iter().rev() {
            let Shape::Group(group) = scene.at(index)? else {
                return Err(refusal("a grouped shape requires a group parent"));
            };
            let children = children_bounds(
                &mut group
                    .shapes()
                    .filter(|c| c.id().is_none_or(|id| !removed.contains(&id))),
                &fitted,
            )?
            .ok_or_else(|| refusal("remove the group to remove its last child"))?;
            let source = group
                .common()
                .id()
                .and_then(|id| original_groups.get(&id).copied())
                .unwrap_or(group);
            let mut adjustment = fit(
                source.common().bounds(),
                source.common().transform()?,
                children,
            )?;
            adjustment.implicit = group.common().transform_span().is_none();
            fitted.insert(index, adjustment);
        }
        let spans = if scene.is_rewritten() {
            Some(super::enclosed_removal::source_spans(scene, xml, true)?)
        } else {
            None
        };
        let mut starts = BTreeMap::new();
        for (index, fit) in fitted {
            let start = if let Some(raw) = &spans {
                raw[index].1.start
            } else {
                scene.at(index)?.common().span()?.range(xml.len())?.start
            };
            starts.insert(start, fit);
        }
        append_edits(xml, &starts, &mut edits)?;
        edits.sort_by_key(|edit| edit.span.start);
    }
    emit_replacements(xml, &edits, limit)
}

#[derive(Clone, Copy)]
enum Scope {
    Other,
    Group(usize, bool),
    Properties(usize),
    Transform(usize),
}

fn implicit_transform(fit: Fit, strict: bool) -> String {
    let ns = if strict {
        "http://purl.oclc.org/ooxml/drawingml/main"
    } else {
        "http://schemas.openxmlformats.org/drawingml/2006/main"
    };
    let Rect { x, y, w, h } = fit.outer;
    format!(
        r#"<a:xfrm xmlns:a="{ns}"><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/><a:chOff x="{x}" y="{y}"/><a:chExt cx="{w}" cy="{h}"/></a:xfrm>"#
    )
}

/// Match only the direct grpSpPr/xfrm of the identified source group.
/// Preserve the original namespace declarations, quoting, and unrelated XML.
fn append_edits(
    xml: &[u8],
    groups: &BTreeMap<usize, Fit>,
    edits: &mut Vec<Replacement>,
) -> Result<()> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut stack = Vec::new();
    let mut edited = BTreeMap::<usize, u8>::new();
    loop {
        let start = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| refusal("group XML offset exceeds usize"))?;
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| Error::Xml(e.to_string()))?;
        let pml = super::xml::is_presentation_namespace(&ns);
        let dml = is_dml(&ns);
        let strict = matches!(
            ns,
            ResolveResult::Bound(Namespace(b"http://purl.oclc.org/ooxml/presentationml/main"))
        );
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let end = origin
                    .offset(reader.buffer_position())
                    .ok_or_else(|| refusal("group XML offset exceeds usize"))?;
                let local = e.local_name();
                let scope = match stack.last().copied().unwrap_or(Scope::Other) {
                    _ if groups.contains_key(&start) && pml && local.as_ref() == b"grpSp" => {
                        Scope::Group(start, strict)
                    },
                    Scope::Group(key, strict) if pml && local.as_ref() == b"grpSpPr" => {
                        if groups[&key].implicit {
                            let mut addition = implicit_transform(groups[&key], strict);
                            let span = if empty {
                                let qualified = e.name();
                                let name = std::str::from_utf8(qualified.as_ref())
                                    .map_err(|_| refusal("invalid group property element name"))?;
                                addition = format!(">{addition}</{name}>");
                                end - 2..end
                            } else {
                                end..end
                            };
                            edits.push(Replacement {
                                span,
                                value: addition.into_bytes(),
                            });
                            edited.insert(key, 15);
                        }
                        Scope::Properties(key)
                    },
                    Scope::Properties(key) if dml && local.as_ref() == b"xfrm" => {
                        Scope::Transform(key)
                    },
                    Scope::Transform(key) if dml => {
                        let fit = groups[&key];
                        let pair = match local.as_ref() {
                            b"off" => Some((
                                1,
                                b"x".as_slice(),
                                fit.outer.x,
                                b"y".as_slice(),
                                fit.outer.y,
                            )),
                            b"ext" => Some((
                                2,
                                b"cx".as_slice(),
                                fit.outer.w,
                                b"cy".as_slice(),
                                fit.outer.h,
                            )),
                            b"chOff" => Some((
                                4,
                                b"x".as_slice(),
                                fit.children.x,
                                b"y".as_slice(),
                                fit.children.y,
                            )),
                            b"chExt" => Some((
                                8,
                                b"cx".as_slice(),
                                fit.children.w,
                                b"cy".as_slice(),
                                fit.children.h,
                            )),
                            _ => None,
                        };
                        if let Some((bit, x, cx, y, cy)) = pair {
                            let flags = edited.entry(key).or_default();
                            if *flags & bit != 0 {
                                return Err(refusal("duplicate group transform coordinate"));
                            }
                            *flags |= bit;
                            for (name, value) in [(x, cx), (y, cy)] {
                                let relative = raw_attribute_value_span(&xml[start..end], name)?;
                                let span = start + relative.start..start + relative.end;
                                let old =
                                    litchi_drawingml::lexical::spanned_string(&xml[span.clone()])?;
                                let value = value.to_string();
                                if !litchi_drawingml::lexical::equivalent(
                                    local.as_ref(),
                                    name,
                                    &old,
                                    &value,
                                ) {
                                    edits.push(Replacement {
                                        span,
                                        value: value.into_bytes(),
                                    });
                                }
                            }
                        }
                        Scope::Other
                    },
                    _ => Scope::Other,
                };
                if !empty {
                    if stack.len() >= super::xml::MAX_XML_DEPTH {
                        return Err(Error::Limit {
                            kind: super::LimitKind::Codec(super::CodecLimitKind::XmlDepth),
                            observed: stack.len() + 1,
                            maximum: super::xml::MAX_XML_DEPTH,
                        });
                    }
                    stack.push(scope);
                }
            },
            Event::End(_) => {
                stack.pop();
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if groups.len() != edited.len() || edited.values().any(|mask| *mask != 15) {
        return Err(refusal("a group's source transform cannot be resized"));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn refits_nested_identity_and_rotated_flipped_scaled_groups() {
        let nv = |id| {
            format!(
                r#"<p:nvGrpSpPr><p:cNvPr id="{id}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"#
            )
        };
        let shape = |id, x| {
            format!(
                r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="50" cy="100"/></a:xfrm></p:spPr></p:sp>"#
            )
        };
        let original = format!(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>{}<p:grpSpPr/><p:grpSp>{}<p:grpSpPr><a:xfrm rot='5400000' flipH='1'><a:off x='100' y='100'/><a:ext cx='200' cy='100'/><a:chOff x='0' y='0'/><a:chExt cx='100' cy='100'/></a:xfrm></p:grpSpPr><p:grpSp>{}<p:grpSpPr/>{}{}</p:grpSp></p:grpSp></p:spTree></p:cSld></p:sld>"#,
            nv(1),
            nv(2),
            nv(3),
            shape(4, 0),
            shape(5, 50)
        );
        // Removing a sibling must also measure an untouched implicit subgroup.
        let with_sibling = original.replace(
            "</p:grpSp></p:grpSp>",
            &format!("</p:grpSp>{}</p:grpSp>", shape(6, 200)),
        );
        let (bytes, _) = super::super::xml::stage_shape_removal_from(
            with_sibling.as_bytes(),
            4usize.into(),
            usize::MAX,
            crate::shape::Limits::DEFAULT,
            None,
        )
        .unwrap();
        assert_eq!(bytes.unwrap(), original.as_bytes());

        let (bytes, _) = super::super::xml::stage_shape_removal_from(
            original.as_bytes(),
            2usize.into(),
            usize::MAX,
            crate::shape::Limits::DEFAULT,
            None,
        )
        .unwrap();
        let bytes = bytes.unwrap();
        let scene = Scene::read(&bytes, crate::shape::Limits::DEFAULT).unwrap();
        assert_eq!(scene.len(), 3);
        for (index, expected) in [(0, [150, 50, 100, 100]), (1, [50, 0, 50, 100])] {
            let t = scene.at(index).unwrap().transform().unwrap().unwrap();
            assert_eq!(
                [
                    t.offset().unwrap().x().as_emu().unwrap(),
                    t.offset().unwrap().y().as_emu().unwrap(),
                    t.extent().unwrap().width().as_emu(),
                    t.extent().unwrap().height().as_emu()
                ],
                expected
            );
            assert_eq!(t.child_offset().unwrap().x().as_emu(), Some(50));
            assert_eq!(t.child_extent().unwrap().width().as_emu(), 50);
        }
        assert_eq!(scene.at(2).unwrap().xml().unwrap(), shape(5, 50).as_bytes());
        assert!(
            std::str::from_utf8(&bytes)
                .unwrap()
                .contains("rot='5400000' flipH='1'")
        );
    }
}
