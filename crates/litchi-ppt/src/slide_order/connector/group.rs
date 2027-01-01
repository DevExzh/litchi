//! Move intact OfficeArt drawing records across a group boundary.
//! Only the enclosing header gets a fresh ID. Solver rules, clicks and
//! animation targets continue to name the original members.
use super::{Frame, fixed};
use crate::odraw::ShapeExt as _;
use crate::odraw::{self, Flags, Shape, prop::Id};
use crate::shapes::{
    GroupTransform,
    shape_enum::{GroupShape, TableShape},
};
use crate::slide_order::{
    DrawingChange, Error, Position, Result, Transaction, add_shape, blank, drawing, records,
    stacking::identity,
};
use crate::{RecordType, record_wire as wire, writer::escher};

pub(super) mod member;
pub(in crate::slide_order) use member::replace_table;

const ROOT: &[u16] = &[RecordType::PPDrawing as u16, 0xf002, 0xf003];

fn ambiguous() -> Error {
    fixed(
        "group members need unique IDs and explicit anchors. Save a fresh copy in PowerPoint first",
    )
}

// A nested group has its anchor in the first shape container, before
// its own children. No descendant has changed coordinate systems.
fn relocate(
    record: &[u8],
    shape: &Shape<'_>,
    anchor: &[u8],
    mirrors: Flags,
    rotation: Option<(i32, Vec<DrawingChange>)>,
    resize: Option<(&TableShape, crate::Anchor, crate::slide_order::table::Scale)>,
) -> Result<Vec<u8>> {
    let group = wire::record_type(record)? == 0xf003;
    let header = if group {
        wire::children(record)?
            .next()
            .transpose()?
            .ok_or_else(ambiguous)?
    } else {
        record
    };
    let mut data = Vec::with_capacity(header.len());
    let mut anchored = false;
    for field in wire::children(header)? {
        let field = field?;
        match wire::record_type(field)? {
            0xf00a => {
                let mut flags = shape.flags() ^ mirrors;
                flags.set(Flags::CHILD, wire::record_type(anchor)? == 0xf00f);
                data.extend_from_slice(&field[..12]);
                data.extend_from_slice(&flags.bits().to_le_bytes());
            },
            0xf00f | 0xf010 => {
                // Older versions of PowerPoint also write compact
                // ClientAnchors in the group's coordinate system.
                if anchored || (rotation.is_none() && wire::record_type(field)? != 0xf010) {
                    return Err(ambiguous());
                }
                anchored = true;
                data.extend_from_slice(anchor);
            },
            _ => data.extend_from_slice(field),
        }
    }
    if !anchored {
        return Err(ambiguous());
    }
    let mut moved = wire::rebuild(header, &data)?;
    if let Some((angle, mut changes)) = rotation {
        changes.retain(
            |c| matches!(c,DrawingChange::Scalar(id,n) if shape.props().get_int(*id)!=Some(*n)),
        );
        if angle != shape.props().get_int(Id::Rotation).unwrap_or_default() {
            changes.push(DrawingChange::Scalar(Id::Rotation, angle));
        }
        if !changes.is_empty() {
            moved = drawing::rewrite(
                &moved,
                &changes,
                odraw::Limits::default(),
                &Default::default(),
                false,
            )?;
        }
    }
    wire::finish_drawing_edit(header, &mut moved, 0)?;
    if let Some((table, after, scale)) = resize {
        moved = crate::slide_order::table::metro::resize_header(&moved, table, after, scale)?;
    }
    if group {
        moved.extend_from_slice(&wire::payload(record)?[header.len()..]);
        moved = wire::rebuild(record, &moved)?;
    }
    Ok(moved)
}

pub(super) fn promote(
    record: &[u8],
    group: &Shape<'_>,
    projected: &GroupShape<'static>,
    lone: Option<Lone>,
    output: &mut Vec<u8>,
) -> Result<()> {
    if !group.interactions()?.is_empty() {
        return Err(fixed(
            "remove the link or action on the group in PowerPoint before ungrouping",
        ));
    }
    let frame = Frame::read(group)?;
    let bounds = group.group_bounds().ok_or_else(ambiguous)?;
    // Each physical record must agree with the projected child ID.
    let mut members = group.children().iter();
    let mut tables = projected
        .children()
        .iter()
        .filter_map(crate::shapes::ShapeEnum::as_table)
        .peekable();
    let mut seen = std::collections::BTreeSet::new();
    if members.len() == 0 {
        return Err(ambiguous());
    }
    for (index, child) in wire::children(record)?.skip(1).enumerate() {
        let child = child?;
        let id = identity(child)?.0;
        if !seen.insert(id) {
            return Err(ambiguous());
        }
        let shape = members
            .next()
            .filter(|s| s.id() == id)
            .ok_or_else(ambiguous)?;
        if lone.is_some_and(|l| l.removed == id) {
            continue;
        }
        let (anchor, angle, flips) = frame.promote(bounds, shape)?;
        let anchor = match lone {
            Some(l) if group.flags().contains(Flags::CHILD) => l.place(shape, angle)?,
            _ => anchor,
        };
        // A scaled table now uses slide coordinates. Match its original
        // child index and ID even when the reader omitted another member.
        let resize = tables
            .next_if(|t| t.source_index() == Some(index) && t.id() == id)
            .filter(|t| {
                i64::from(t.height()) != anchor.height()
                    || (t.embedded_grid.is_some() && i64::from(t.width()) != anchor.width())
            })
            .map(|t| {
                // A member left in an outer group keeps that group's units.
                let scale = match lone {
                    Some(l) if group.flags().contains(Flags::CHILD) => {
                        crate::slide_order::table::scale(l.outer)
                    },
                    _ => [1.; 2],
                };
                (t, anchor, scale)
            });
        let anchor = if lone.is_some() && group.flags().contains(Flags::CHILD) {
            wire::encode(0xf00f, 0, 0, &anchor.data().to_bytes())?
        } else {
            anchor.to_bytes()
        };
        output.extend_from_slice(&relocate(
            child,
            shape,
            &anchor,
            flips,
            Some((angle, DrawingChange::member_adjustments(group, shape)?)),
            resize,
        )?);
    }
    if members.next().is_some() {
        return Err(ambiguous());
    }
    Ok(())
}

/// The member left when all others are gone, and the coordinates of the
/// dissolving group and of its parent.
#[derive(Clone, Copy)]
pub(super) struct Lone {
    removed: u32,
    outer: GroupTransform,
    inner: GroupTransform,
}

impl Lone {
    // Unequal parent scales do not commute with the dissolving group's
    // turn, so go through the member's box on the slide.
    fn place(self, shape: &Shape<'_>, angle: i32) -> Result<crate::Anchor> {
        let a = odraw::logical_anchor(shape)?.ok_or_else(ambiguous)?;
        let before = shape.props().get_int(Id::Rotation).unwrap_or_default();
        let slide = self.inner.project(
            [a.left(), a.top(), a.width(), a.height()].map(f64::from),
            before,
        );
        member::stored(self.outer.local(slide, angle), angle)
    }
}

impl Transaction {
    pub(crate) fn group_drawings(
        &mut self,
        slide: Position,
        positions: &[Position],
        name: Option<String>,
    ) -> Result<u32> {
        if name
            .as_ref()
            .is_some_and(|v| v.is_empty() || v.contains('\0') || v.encode_utf16().count() > 32767)
        {
            return Err(Error::Refused(
                crate::slide_order::Refusal::InvalidElementValue {
                    element: "name",
                    reason: "use a nonempty group name of at most 32767 UTF-16 units without NUL",
                },
            ));
        }
        let (reader, at) = self.located(slide)?;
        let page = reader.slide_at(at)?.ok_or_else(ambiguous)?;
        let shapes = page.shapes()?;
        let art = page.officeart_drawing()?.ok_or_else(ambiguous)?;
        let mut members = Vec::with_capacity(positions.len());
        for p in positions {
            let s = shapes.get(p.get()).ok_or_else(ambiguous)?;
            if s.as_placeholder().is_some() {
                return Err(fixed(
                    "choose drawings other than placeholders for the group",
                ));
            }
            if s.as_table().is_some() {
                return Err(fixed(
                    "PowerPoint moves tables out of groups. Leave the table on the slide and group the other drawings",
                ));
            }
            members.push((crate::text_edit::native_shape_id(s), None));
        }
        members.sort_unstable_by_key(|p| p.0);
        if members.len() < 2 || members.windows(2).any(|w| w[0].0 == w[1].0) {
            return Err(fixed("choose at least two distinct drawings on the slide"));
        }
        const ANIMATED: &str = "PowerPoint cannot play a member's animation or media playback inside a group. Leave the animated drawing outside the group";
        for s in art.shapes() {
            if let Ok(i) = members.binary_search_by_key(&s.id(), |p| p.0) {
                if members[i].1.replace(s).is_some() {
                    return Err(ambiguous());
                }
                if s.animation()?.is_some() {
                    return Err(fixed(ANIMATED));
                }
            }
        }
        let persist = page.persist_id();
        let mut id = 0;
        self.stage_records(Some(slide), true, |view| {
            let source = view.slide.ok_or_else(ambiguous)?.bytes;
            if super::targets_timing(source, &|id| {
                members.binary_search_by_key(&id, |p| p.0).is_ok()
            })? {
                return Err(fixed(ANIMATED));
            }
            let mut remaining = members.len();
            let host = add_shape::Host::read(source, view.snapshot.limits)?;
            blank::validate_shape(view.snapshot, persist, host.drawing)?;
            let (document, next) =
                add_shape::next_id(view.document.ok_or_else(ambiguous)?, host.drawing)?;
            id = next;
            let mut root = Vec::with_capacity(host.group().len());
            let mut children = Vec::new();
            let [mut left, mut top, mut right, mut bottom] =
                [i32::MAX, i32::MAX, i32::MIN, i32::MIN];
            let mut frame = name;
            for record in wire::children(host.group())? {
                let record = record?;
                let Ok(i) = members.binary_search_by_key(&identity(record)?.0, |p| p.0) else {
                    root.extend_from_slice(record);
                    continue;
                };
                let s = members[i].1.take().ok_or_else(ambiguous)?;
                remaining -= 1;
                let a = odraw::anchor(s)?.ok_or_else(ambiguous)?;
                left = left.min(a.left());
                top = top.min(a.top());
                right = right.max(a.right());
                bottom = bottom.max(a.bottom());
                let rect =
                    crate::Anchor::full(a.left(), a.top(), a.right(), a.bottom())?.to_bytes();
                let anchor = wire::encode(0xf00f, 0, 0, wire::payload(&rect)?)?;
                children.extend_from_slice(&relocate(
                    record,
                    s,
                    &anchor,
                    Flags::empty(),
                    None,
                    None,
                )?);
                if remaining == 0 {
                    // A row of horizontal lines can have zero height.
                    // Give its coordinate space one unit on that axis
                    // without moving the members.
                    if left == right {
                        right = right.checked_add(1).ok_or_else(ambiguous)?;
                    }
                    if top == bottom {
                        bottom = bottom.checked_add(1).ok_or_else(ambiguous)?;
                    }
                    // The group replaces the frontmost selected sibling.
                    let mut group = escher::GroupShape::nested(
                        next,
                        escher::ChildAnchor {
                            left,
                            top,
                            right,
                            bottom,
                        },
                        escher::EscherSpgrData {
                            left,
                            top,
                            right,
                            bottom,
                        },
                    );
                    group.frame = frame.take().map(|name| {
                        Box::new(crate::writer::shape_options::GroupFrame {
                            name: Some(name),
                            ..Default::default()
                        })
                    });
                    let header =
                        escher::create_group_member_container(&group).map_err(|_| ambiguous())?;
                    let mut body = wire::payload(&header)?.to_vec();
                    body.append(&mut children);
                    root.extend_from_slice(&wire::rebuild(&header, &body)?);
                }
            }
            if remaining != 0 {
                return Err(ambiguous());
            }
            let counted = host.append(source, &[], 1, next)?;
            Ok(records::Replacement {
                slide: Some(blank::replace_nested(&counted, ROOT, &root)?),
                document: Some(document),
            })
        })?;
        self.set_slide_non_outline_data(slide, true)?;
        Ok(id)
    }
}
