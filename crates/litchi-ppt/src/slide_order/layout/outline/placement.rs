//! Slide-local text slots for the geometries in [MS-PPT] 2.13.25.
use super::{Anchor, Geometry, Result, Slot, Snapshot, unsupported};
use crate::{AtomPlaceholderSize as Size, DocumentDimensions, PlaceholderAtom};

fn rect(l: i32, t: i32, r: i32, b: i32) -> Result<Anchor> {
    if l >= r || t >= b {
        return Err(unsupported("layout"));
    }
    if let (Ok(l), Ok(t), Ok(r), Ok(b)) = (
        i16::try_from(l),
        i16::try_from(t),
        i16::try_from(r),
        i16::try_from(b),
    ) {
        Ok(Anchor::small(l, t, r, b)?)
    } else {
        Ok(Anchor::full(l, t, r, b)?)
    }
}

/// The master can place a new body over the copied slide's title.
/// Clear only boxes covering the first line, regardless of stacking order.
pub(super) fn below_text(area: Anchor, boxes: &mut [Anchor]) -> Result<Anchor> {
    let mut top = area.top();
    boxes.sort_unstable_by_key(|frame| frame.top());
    for frame in boxes {
        if frame.top() > top {
            break;
        }
        if frame.left() < area.right() && frame.right() > area.left() {
            top = top.max(frame.bottom());
        }
    }
    if top > area.top() && (i64::from(area.bottom()) - i64::from(top)) * 2 >= area.height() {
        rect(area.left(), top, area.right(), area.bottom())
    } else {
        Ok(area)
    }
}

fn split(start: i32, end: i32, second: bool) -> (i32, i32) {
    // PowerPoint leaves 96 master units between half-width placeholders.
    let gap = 48.min((i64::from(end) - i64::from(start)) / 8) as i32;
    let mid = start.midpoint(end);
    if second {
        (mid + gap, end)
    } else {
        (start, mid - gap)
    }
}

pub(super) fn place(
    slots: &[Option<Slot>; 2],
    geometry: Geometry,
    ph: &mut PlaceholderAtom,
    centered: Option<DocumentDimensions>,
) -> Result<Anchor> {
    let body = ph.position != 0;
    let a = slots[usize::from(body)]
        .ok_or_else(|| unsupported("layout"))?
        .anchor;
    let (mut l, mut t, mut r, mut b) = (a.left(), a.top(), a.right(), a.bottom());
    match geometry {
        Geometry::TitleSlide if let Some(size) = centered => {
            // The standard centered title and subtitle, scaled to the slide
            // when there is no separate title master.
            let x = |v: i32| (i64::from(v) * i64::from(size.width) / 5760) as i32;
            let y = |v: i32| (i64::from(v) * i64::from(size.height) / 4320) as i32;
            return if body {
                rect(x(864), y(2448), x(4896), y(3552))
            } else {
                rect(x(432), y(1342), x(5328), y(2268))
            };
        },
        Geometry::VerticalTitleBody | Geometry::VerticalTwoRows => {
            // Move the title strip to the right, retaining its thickness
            // and the gutter between the master title and body.
            let title = slots[0].map_or(a, |s| s.anchor);
            let area = slots[1].map_or(a, |s| s.anchor);
            t = title.top();
            b = area.bottom();
            let width = (area.width() / 3).min(title.height()) as i32;
            let gutter = (area.width() / 8)
                .min((i64::from(area.top()) - i64::from(title.bottom())).max(0))
                as i32;
            r = area.right();
            if !body {
                l = r - width;
            } else {
                r -= width + gutter;
                if geometry == Geometry::VerticalTwoRows {
                    // Two columns share this area. Vertical text reads from
                    // right to left, so the body comes first on the right.
                    (l, r) = split(l, r, true);
                    ph.size = Size::Half;
                }
            }
        },
        Geometry::TwoColumns | Geometry::ColumnTwoRows | Geometry::TwoRowsColumn if body => {
            (l, r) = split(l, r, ph.position > 1);
            ph.size = Size::Half;
        },
        Geometry::TwoRows | Geometry::TwoColumnsRow if body => {
            (t, b) = split(t, b, ph.position > 1);
            ph.size = Size::Half;
        },
        _ => return Ok(a),
    }
    rect(l, t, r, b)
}

pub(super) fn centered(snapshot: &Snapshot, title_master: bool) -> Option<DocumentDimensions> {
    if title_master {
        None
    } else {
        DocumentDimensions::from_document(snapshot.document.record())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn moving_an_extra_body_must_leave_at_least_half_its_height() {
        let area = rect(30, 100, 780, 600).unwrap();
        for (bottom, expected) in [(350, 350), (351, 100), (580, 100)] {
            let mut boxes = [rect(60, 80, 490, bottom).unwrap()];
            assert_eq!(below_text(area, &mut boxes).unwrap().top(), expected);
        }
    }
}
