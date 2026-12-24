//! Placement and removal of embedded charts in worksheet drawing frames.
use super::{DRAW, OFFICE, SVG, Splice, TABLE, XLINK, drawing::insert_drawing, scan, select_sheet};
use crate::{
    advanced::{Span, descendants, invalid_error, is_element, resolved_attribute},
    charts::codec::content_inline,
};
use litchi_core::{Error, Result, xml::escape_xml};
use litchi_odf_common::package::resolve_package_path;

/// A serialized chart with a page-relative rectangle in centimetres.
#[derive(Debug)]
pub struct Frame {
    /// Standalone chart content.
    pub xml: String,
    /// The name of the drawing frame, if any.
    pub name: Option<String>,
    /// The sheet range which triggers chart refresh, if any.
    pub range: Option<String>,
    /// Horizontal position, vertical position, width and height.
    pub bounds: [f64; 4],
}

#[cold]
pub(crate) fn append(xml: &str, sheet: &str, frames: &[Frame], paths: &[String]) -> Result<Splice> {
    let spans = scan(xml)?;
    let table = select_sheet(xml, &spans, sheet)?;
    let mut markup = String::new();
    for (i, frame) in frames.iter().enumerate() {
        let [x, y, w, h] = frame.bounds;
        if !frame.bounds.iter().all(|n| n.is_finite() && *n >= 0.) || w == 0. || h == 0. {
            return Err(invalid_error("invalid chart bounds"));
        }
        let name = frame.name.as_deref().map_or_else(String::new, |name| {
            format!(r#" draw:name="{}""#, escape_xml(name))
        });
        markup.push_str(&format!(r#"<draw:frame xmlns:draw="{DRAW}" xmlns:svg="{SVG}" xmlns:xlink="{XLINK}"{name} svg:x="{x}cm" svg:y="{y}cm" svg:width="{w}cm" svg:height="{h}cm"><draw:object"#));
        if let Some(range) = &frame.range {
            markup.push_str(&format!(
                r#" draw:notify-on-update-of-ranges="{}""#,
                escape_xml(range)
            ));
        }
        if let Some(path) = paths.get(i) {
            markup.push_str(&format!(r#" xlink:href="./{path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>"#));
        } else {
            markup.push('>');
            markup.push_str(&content_inline(
                frame
                    .xml
                    .split_once("?>")
                    .map_or(frame.xml.as_str(), |(_, doc)| doc),
            )?);
            markup.push_str("</draw:object>");
        }
        markup.push_str("</draw:frame>");
    }
    insert_drawing(xml, &spans, table, markup)
}

// A frame is removable only if it represents just the selected object.
#[cold]
pub(crate) fn remove(
    xml: &str,
    sheet: &str,
    path: Option<&str>,
    mut occurrence: usize,
) -> Result<(Splice, Option<String>)> {
    let spans = scan(xml)?;
    let table = select_sheet(xml, &spans, sheet)?;
    for obj in descendants(&spans, table, DRAW, "object") {
        if let Some(path) = path {
            let link = resolved_attribute(xml, &spans, obj, XLINK, "href")?
                .and_then(|href| resolve_package_path(&href).ok());
            if link.as_deref() != path.strip_suffix("/content.xml") {
                continue;
            }
        } else if !super::children(&spans, obj, OFFICE, "document")
            .iter()
            .any(|&doc| {
                resolved_attribute(xml, &spans, doc, OFFICE, "mimetype")
                    .ok()
                    .flatten()
                    .is_some_and(|m| crate::worksheet::codec::objects::is_chart(&m))
            })
        {
            continue;
        }
        if occurrence > 0 {
            occurrence -= 1;
            continue;
        }
        let frame = spans[obj]
            .parent
            .ok_or_else(|| invalid_error("chart has no frame"))?;
        let mut image = None;
        for (i, child) in spans
            .iter()
            .enumerate()
            .filter(|(_, s)| s.parent == Some(frame))
        {
            if i == obj || is_element(child, SVG, "title") || is_element(child, SVG, "desc") {
                continue;
            }
            if is_element(child, DRAW, "image") && image.is_none() {
                image = resolved_attribute(xml, &spans, i, XLINK, "href")?;
            } else {
                return Err(Error::Unsupported(
                    "chart frame contains other objects".into(),
                ));
            }
        }
        let frame = &spans[frame];
        if !is_element(frame, DRAW, "frame") {
            return Err(Error::Unsupported("chart is not in a frame".into()));
        }
        // Drop a plain container created for this frame when removing it.
        // Keep producer attributes, siblings and whitespace byte-for-byte.
        let bound = format!(r#"<table:shapes xmlns:table="{TABLE}">"#);
        let owner = frame
            .parent
            .map(|i| &spans[i])
            .filter(|s| {
                let tag = &xml[s.start..s.tag_end];
                s.tag_end == frame.start
                    && s.close_start == frame.end
                    && (tag == "<table:shapes>" || tag == bound)
            })
            .unwrap_or(frame);
        return Ok(((owner.start..owner.end, Vec::new()), image));
    }
    Err(invalid_error("missing worksheet chart"))
}

/// The package objects of the frames on one sheet, each with its preview.
pub(in crate::advanced) fn objects(
    xml: &str,
    spans: &[Span],
    table: usize,
) -> Result<Vec<(String, Option<String>)>> {
    let link = |index| -> Result<Option<String>> {
        Ok(resolved_attribute(xml, spans, index, XLINK, "href")?
            .and_then(|href| resolve_package_path(&href).ok()))
    };
    let mut found = Vec::new();
    for object in descendants(spans, table, DRAW, "object") {
        let Some(path) = link(object)? else { continue };
        let image = spans[object].parent.and_then(|frame| {
            super::children(spans, frame, DRAW, "image")
                .first()
                .copied()
        });
        found.push((path, image.map(link).transpose()?.flatten()));
    }
    Ok(found)
}
