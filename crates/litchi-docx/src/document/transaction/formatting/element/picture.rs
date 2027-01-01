//! Crop and placement edits within the drawing of a selected picture.

mod marks;

use std::ops::Range;

use super::{Conformance, Error, PictureRewrite, Refusal, Result, refusal};
use crate::drawing::{AxisPosition, FloatingPosition};
use crate::picture_spans::{PictureSpan, with_attribute};

pub(super) use marks::{property_children, set_decorative, svg_extension};

fn invalid() -> Error {
    refusal(Refusal::ComplexContent)
}

pub(super) fn namespaces(conformance: Conformance) -> (&'static str, &'static str, &'static str) {
    match conformance {
        Conformance::Strict => (
            "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
            "http://purl.oclc.org/ooxml/drawingml/main",
            "http://purl.oclc.org/ooxml/drawingml/picture",
        ),
        Conformance::Transitional => (
            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://schemas.openxmlformats.org/drawingml/2006/picture",
        ),
    }
}

pub(super) fn crop_tag(
    conformance: Conformance,
    tag: &[u8],
    sides: [Option<i32>; 4],
) -> Result<String> {
    if sides.iter().all(Option::is_none) {
        return Ok(String::new());
    }
    let mut bytes = if tag.is_empty() {
        format!(r#"<a:srcRect xmlns:a="{}"/>"#, namespaces(conformance).1).into_bytes()
    } else {
        tag.to_vec()
    };
    for (key, value) in ["l", "t", "r", "b"].into_iter().zip(sides) {
        if let Some(n) = value {
            let value = match conformance {
                Conformance::Strict => format!("{}%", f64::from(n) / 1000.0),
                Conformance::Transitional => n.to_string(),
            };
            bytes = with_attribute(&bytes, key, &value).ok_or_else(invalid)?;
        }
    }
    String::from_utf8(bytes).map_err(|_| invalid())
}

fn coordinate(axis: &AxisPosition, namespace: &str) -> String {
    if let Some(align) = &axis.alignment {
        format!(r#"<wp:align xmlns:wp="{namespace}">{align}</wp:align>"#)
    } else {
        format!(
            r#"<wp:posOffset xmlns:wp="{namespace}">{}</wp:posOffset>"#,
            axis.offset.unwrap_or_default()
        )
    }
}

fn wrap(mode: &str, namespace: &str) -> String {
    match mode {
        "square" => format!(r#"<wp:wrapSquare xmlns:wp="{namespace}" wrapText="bothSides"/>"#),
        "topAndBottom" => format!(r#"<wp:wrapTopAndBottom xmlns:wp="{namespace}"/>"#),
        "through" | "tight" => {
            let tag = if mode == "through" {
                "wrapThrough"
            } else {
                "wrapTight"
            };
            format!(
                r#"<wp:{tag} xmlns:wp="{namespace}" wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:{tag}>"#
            )
        },
        _ => format!(r#"<wp:wrapNone xmlns:wp="{namespace}"/>"#),
    }
}

/// The stacking position of a new object: the requested one, or one above
/// every object of the story.
pub(super) fn height(pos: &FloatingPosition, story: &[u8]) -> u32 {
    if let Some(height) = pos.relative_height {
        return height;
    }
    let top = std::str::from_utf8(story)
        .unwrap_or_default()
        .split("relativeHeight=")
        .skip(1)
        .filter_map(|value| {
            let value = value.get(1..)?;
            let end = value.find(|c: char| !c.is_ascii_digit())?;
            value[..end].parse::<u32>().ok()
        })
        .fold(crate::drawing::BOTTOM_HEIGHT, u32::max);
    top.saturating_add(crate::drawing::HEIGHT_STEP)
}

/// The placement-specific parts before and after the extent.
pub(super) fn anchor(pos: &FloatingPosition, height: u32, namespace: &str) -> (String, String) {
    let behind = u8::from(pos.behind_text.unwrap_or_default());
    let mut start = format!(
        r#" simplePos="0" relativeHeight="{height}" behindDoc="{behind}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>"#
    );
    for (name, axis, default) in [
        ("positionH", &pos.horizontal, "column"),
        ("positionV", &pos.vertical, "paragraph"),
    ] {
        let origin = axis.relative.as_deref().unwrap_or(default);
        let value = coordinate(axis, namespace);
        start.push_str(&format!(
            r#"<wp:{name} relativeFrom="{origin}">{value}</wp:{name}>"#
        ));
    }
    (start, wrap(pos.wrap.unwrap_or("none"), namespace))
}

pub(super) fn rewrite(
    before: &[u8],
    span: &PictureSpan,
    change: &PictureRewrite<'_>,
    conformance: Conformance,
    edits: &mut Vec<(Range<usize>, Vec<u8>)>,
) -> Result<()> {
    if change.floating.is_none() && change.crop.iter().all(Option::is_none) {
        return Ok(());
    }
    let base = span.drawing.start;
    // Locate the selected blip by its original offset, even if an extension
    // or another drawing uses the same local names or relationship.
    let tree = crate::part_scan::scan(&before[span.drawing.clone()], 6).map_err(Error::Document)?;
    let elements = &tree.elements;
    let start = span.blip.as_ref().ok_or_else(invalid)?.start;
    let blip = elements
        .iter()
        .find(|e| base + e.start == start)
        .ok_or_else(invalid)?;
    let parent = blip.parent.ok_or_else(invalid)?;
    let mut anchor = parent;
    for name in ["blipFill", "pic", "graphicData", "graphic"] {
        let e = &elements[anchor];
        if !e.is(name.as_bytes()) {
            return Err(invalid());
        }
        anchor = e.parent.ok_or_else(invalid)?;
    }
    if change.crop.iter().any(Option::is_some) {
        // Insert after the complete blip, including any SVG or effect extensions.
        let at = base + blip.end;
        let range = tree.child(parent, b"srcRect").map_or(at..at, |i| {
            let e = &elements[i];
            base + e.start..base + e.tag_end
        });
        let tag = crop_tag(conformance, &before[range.clone()], change.crop)?;
        edits.push((range, tag.into_bytes()));
    }
    let Some(pos) = change.floating else {
        return Ok(());
    };
    placement(before, &tree, (base, anchor), pos, conformance, edits).map(|_| ())
}

pub(super) fn placement(
    before: &[u8],
    tree: &crate::part_scan::Tree,
    (base, anchor): (usize, usize),
    pos: &FloatingPosition,
    conformance: Conformance,
    edits: &mut Vec<(Range<usize>, Vec<u8>)>,
) -> Result<FloatingPosition> {
    let mut applied = FloatingPosition::default();
    let elements = &tree.elements;
    if !elements[anchor].is(b"anchor") {
        return Err(invalid());
    }
    let namespace = namespaces(conformance).0;
    let frame = &elements[anchor];
    if pos.behind_text.is_some() || pos.relative_height.is_some() {
        let range = base + frame.start..base + frame.tag_end;
        let mut tag = before[range.clone()].to_vec();
        if let Some(behind) = pos.behind_text
            && frame
                .attribute(b"behindDoc")
                .and_then(litchi_drawingml::lexical::on_off)
                != Some(behind)
        {
            applied.behind_text = Some(behind);
            tag = with_attribute(&tag, "behindDoc", if behind { "1" } else { "0" })
                .ok_or_else(invalid)?;
        }
        if let Some(height) = pos.relative_height
            && frame
                .attribute(b"relativeHeight")
                .and_then(|s| s.parse().ok())
                != Some(height)
        {
            applied.relative_height = Some(height);
            tag =
                with_attribute(&tag, "relativeHeight", &height.to_string()).ok_or_else(invalid)?;
        }
        edits.push((range, tag));
    }
    for (name, axis, changed) in [
        (b"positionH", &pos.horizontal, &mut applied.horizontal),
        (b"positionV", &pos.vertical, &mut applied.vertical),
    ] {
        if axis == &AxisPosition::default() {
            continue;
        }
        // In simple positioning mode Word ignores both axis elements.
        if matches!(frame.attribute(b"simplePos"), Some("1" | "true" | "on")) {
            return Err(invalid());
        }
        let parent = tree.child(anchor, name).ok_or_else(invalid)?;
        if let Some(origin) = &axis.relative
            && elements[parent].attribute(b"relativeFrom") != Some(origin)
        {
            changed.relative = Some(origin.clone());
            let e = &elements[parent];
            let range = base + e.start..base + e.tag_end;
            let tag = with_attribute(&before[range.clone()], "relativeFrom", origin)
                .ok_or_else(invalid)?;
            edits.push((range, tag));
        }
        if axis.offset.is_some() || axis.alignment.is_some() {
            let i = tree
                .children(parent)
                .find(|&i| elements[i].is(b"align") || elements[i].is(b"posOffset"))
                .ok_or_else(|| {
                    if tree.children(parent).any(|i| {
                        matches!(
                            elements[i].local.as_ref(),
                            b"pctPosHOffset" | b"pctPosVOffset"
                        )
                    }) {
                        refusal(Refusal::DrawingPercentagePosition)
                    } else {
                        invalid()
                    }
                })?;
            let e = &elements[i];
            let current = before[base + e.tag_end..base + e.close].trim_ascii();
            if e.is(b"align")
                && axis
                    .alignment
                    .as_ref()
                    .is_some_and(|v| v.as_bytes() == current)
            {
                continue;
            }
            if let Some(n) = axis.offset
                && axis.alignment.is_none()
                && e.is(b"posOffset")
                && !e.empty
            {
                if std::str::from_utf8(current)
                    .ok()
                    .and_then(|s| s.parse().ok())
                    != Some(n)
                {
                    changed.offset = Some(n);
                    edits.push((base + e.tag_end..base + e.close, n.to_string().into_bytes()));
                }
            } else {
                changed.offset = axis.offset;
                changed.alignment.clone_from(&axis.alignment);
                edits.push((
                    base + e.start..base + e.end,
                    coordinate(axis, namespace).into_bytes(),
                ));
            }
        }
    }
    if let Some(mode) = pos.wrap {
        let current = tree
            .children(anchor)
            .map(|i| &elements[i])
            .find(|e| {
                matches!(
                    &*e.local,
                    b"wrapNone"
                        | b"wrapSquare"
                        | b"wrapTight"
                        | b"wrapThrough"
                        | b"wrapTopAndBottom"
                )
            })
            .ok_or_else(invalid)?;
        if !current.local[4..].eq_ignore_ascii_case(mode.as_bytes()) {
            applied.wrap = Some(mode);
            edits.push((
                base + current.start..base + current.end,
                wrap(mode, namespace).into_bytes(),
            ));
        }
    }
    Ok(applied)
}

impl super::Edit {
    /// Locate the image after any earlier changes to the same paragraph.
    pub(crate) fn picture_source(
        &self,
        paragraph: &super::ElementPath,
        ordinal: litchi_core::Position,
    ) -> Result<(std::sync::Arc<Vec<u8>>, litchi_ooxml_common::picture::Blip)> {
        let located = super::locate(&self.projected, paragraph.steps())?;
        let start = located.start;
        let before = self.element_bytes(located)?;
        let spans = crate::chart::inline::active_pictures(
            self.projected.xml_bytes(),
            located.start,
            &before,
        )
        .map_err(Error::Document)?;
        let span = spans
            .get(ordinal.get())
            .ok_or_else(|| refusal(Refusal::RunNotFound))?;
        let at = span
            .blip
            .as_ref()
            .ok_or_else(|| refusal(Refusal::UnmodelledProperty))?
            .start;
        let source = litchi_ooxml_common::picture::Blip::read_in(self.main_xml(), start, at)
            .ok_or_else(|| refusal(Refusal::UnmodelledProperty))?;
        Ok((before, source))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_new_object_goes_above_the_highest_one() {
        let any = FloatingPosition::default();
        assert_eq!(height(&any, b"<w:document/>"), 251_659_264);
        let story =
            br#"<a relativeHeight="7"/><b relativeHeight='251700000'/><c relativeHeight="x"/>"#;
        assert_eq!(height(&any, story), 251_701_024);
        let top = br#"<a relativeHeight="4294967295"/>"#;
        assert_eq!(height(&any, top), u32::MAX);
        let asked = FloatingPosition {
            relative_height: Some(5),
            ..any
        };
        assert_eq!(height(&asked, story), 5);
    }
}
