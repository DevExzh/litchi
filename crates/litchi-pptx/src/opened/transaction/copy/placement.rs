//! Move only the copied root, including both representations of a compatible
//! drawing. The local coordinate system of group members stays unchanged.
use crate::opened::geometry::{self, Replacement};
use crate::{Error, Result};
use quick_xml::events::Event;
use quick_xml::reader::NsReader;

pub(in crate::opened::transaction) fn place(
    xml: Vec<u8>,
    same_slide: bool,
    axes: [Option<i64>; 4],
    inherited: Option<crate::shape::Bounds>,
    maximum: usize,
) -> Result<Vec<u8>> {
    if inherited.is_none() && !same_slide && axes.iter().all(Option::is_none) {
        return Ok(xml);
    }
    let mut reader = NsReader::from_reader(xml.as_slice());
    let mut edits = Vec::new();
    let mut placed = [false; 4];
    let mut nesting = 0;
    loop {
        let start = reader.buffer_position() as usize;
        let (namespace, event) = reader.read_resolved_event()?;
        let drawing = geometry::is_dml(&namespace);
        let empty = matches!(event, Event::Empty(_));
        let (Event::Start(tag) | Event::Empty(tag)) = event else {
            if let Event::End(tag) = event {
                if is_shape(tag.local_name().as_ref()) {
                    nesting -= 1;
                }
            } else if matches!(event, Event::Eof) {
                break;
            }
            continue;
        };
        let local = tag.local_name();
        let kind = local.as_ref();
        if is_shape(kind) && nesting == 0 && !empty {
            nesting += 1;
            continue;
        }
        if kind == b"spPr"
            && nesting == 1
            && let Some(bounds) = inherited
        {
            let strict = matches!(
                namespace,
                quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                    crate::namespace::STRICT_PRESENTATIONML_NAMESPACE
                ))
            );
            let ns = if strict {
                litchi_ooxml_common::xml::STRICT_DRAWINGML_NAMESPACE
            } else {
                litchi_ooxml_common::xml::DRAWINGML_NAMESPACE
            };
            let ns = std::str::from_utf8(ns).expect("DrawingML namespace");
            let delta = if same_slide { 152_400 } else { 0 };
            let x = axes[0].unwrap_or(bounds.x() + delta);
            let y = axes[1].unwrap_or(bounds.y() + delta);
            let w = axes[2].unwrap_or(bounds.width());
            let h = axes[3].unwrap_or(bounds.height());
            geometry::validate_bounds_domain((x, y, w, h), true)?;
            let mut value = format!(
                r#"<a:xfrm xmlns:a="{ns}"><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>"#
            );
            let end = reader.buffer_position() as usize;
            let at = if empty {
                value.insert(0, '>');
                value.push_str("</");
                value.push_str(std::str::from_utf8(tag.name().as_ref()).map_err(|_| refusal(0))?);
                value.push('>');
                end - 2
            } else {
                end
            };
            edits.push(Replacement {
                span: at..end,
                value: value.into_bytes(),
            });
            placed.fill(true);
        }
        if kind == b"xfrm" && inherited.is_some() {
            return Err(refusal(0));
        }
        if matches!(
            kind,
            b"AlternateContent" | b"Choice" | b"Fallback" | b"spPr" | b"grpSpPr" | b"xfrm"
        ) {
            continue;
        }
        // Skip entire non-geometry children, notably graphicData, body text,
        // extension payloads and the drawings inside a copied group.
        if nesting == 1 && drawing && matches!(kind, b"off" | b"ext") {
            let attrs = if kind == b"off" {
                [(0, b"x".as_slice()), (1, b"y".as_slice())]
            } else {
                [(2, b"cx".as_slice()), (3, b"cy".as_slice())]
            };
            for (i, key) in attrs {
                let Some(old) = litchi_ooxml_common::xml::unqualified_attribute_value(
                    &tag,
                    key,
                    reader.decoder(),
                )?
                else {
                    continue;
                };
                let value = match axes[i] {
                    Some(value) => value,
                    None if i < 2 && same_slide => old
                        .trim()
                        .parse::<i64>()
                        .ok()
                        .and_then(|x| x.checked_add(152_400))
                        .ok_or_else(|| refusal(i))?,
                    None => continue,
                };
                if i < 2 && litchi_drawingml::coordinate::Coordinate::emu(value).is_err() {
                    return Err(refusal(i));
                }
                let range = geometry::raw_attribute_value_span(&xml[start..], key)?;
                edits.push(Replacement {
                    span: start + range.start..start + range.end,
                    value: value.to_string().into_bytes(),
                });
                placed[i] = true;
            }
        }
        if !empty {
            reader.read_to_end(tag.name())?;
        }
    }
    for (i, axis) in axes.iter().enumerate() {
        if axis.is_some() && !placed[i] {
            return Err(refusal(i));
        }
    }
    edits.sort_unstable_by_key(|edit| edit.span.start);
    geometry::emit_replacements(&xml, &edits, maximum)
}

fn is_shape(name: &[u8]) -> bool {
    matches!(name, b"sp" | b"grpSp" | b"pic" | b"cxnSp" | b"graphicFrame")
}

fn refusal(axis: usize) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        ["x", "y", "width", "height"][axis],
        "the copied drawing has no editable coordinate in range",
    )
}
