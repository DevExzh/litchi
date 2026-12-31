//! Carry producer markup from a pattern or gradient onto its replacement.

use super::{
    ByteEdit, Document, GradientProjection, Result, allocation, apply_edits, expand_empty_pattern,
    invalid, new_gradient_stop_markup, qname_prefix, raw_attributes, rewrite_fill_color_opening,
};

/// Only the generated start tag is searched for delimiters. Its values are
/// tokens and numbers. The source may use arbitrary quotes and namespaces.
pub(super) fn preserve(
    input: &[u8],
    document: &Document,
    child: usize,
    generated: Vec<u8>,
    retained_stops: Option<Vec<u8>>,
    limit: usize,
) -> Result<Vec<u8>> {
    let old = &document.elements[child];
    let opening = &input[old.start..old.open_end];
    let pattern = old.local.as_ref() == b"patternFill";
    let mut attributes = Vec::new();
    attributes
        .try_reserve(opening.len())
        .map_err(|e| allocation("fill extension attributes", e))?;
    for attr in raw_attributes(opening)? {
        let known = if pattern {
            attr.name == b"patternType"
        } else {
            matches!(
                attr.name.as_slice(),
                b"type" | b"degree" | b"left" | b"right" | b"top" | b"bottom"
            )
        };
        if !known {
            attributes.push(b' ');
            attributes.extend_from_slice(&opening[attr.start..attr.end]);
        }
    }

    // Preserve comments and unrecognized children between modeled colors.
    let end = old.close_start.unwrap_or(old.end);
    let retained = retained_stops.is_some();
    let extra = if let Some(stops) = retained_stops {
        stops
    } else {
        let mut extra = Vec::new();
        extra
            .try_reserve(end - old.open_end)
            .map_err(|e| allocation("fill extension children", e))?;
        let mut cursor = old.open_end;
        for item in &document.elements[child + 1..] {
            if item.start >= end {
                break;
            }
            if item.parent == Some(child)
                && item.spreadsheetml
                && matches!(
                    (pattern, item.local.as_ref()),
                    (true, b"fgColor" | b"bgColor") | (false, b"stop")
                )
            {
                extra.extend_from_slice(&input[cursor..item.start]);
                cursor = item.end;
            }
        }
        extra.extend_from_slice(&input[cursor..end]);
        extra
    };
    let close = generated
        .iter()
        .position(|&c| c == b'>')
        .ok_or_else(|| invalid("missing fill start tag"))?;
    let empty = generated.ends_with(b"/>");
    let offset = close - usize::from(empty);
    let mut edits = vec![ByteEdit {
        start: offset,
        end: offset,
        replacement: attributes,
    }];
    if empty {
        let opening = apply_edits(&generated, edits, limit)?;
        return if extra.is_empty() {
            Ok(opening)
        } else {
            expand_empty_pattern(&opening, &[extra], limit)
        };
    }
    let offset = generated
        .iter()
        .rposition(|&c| c == b'<')
        .ok_or_else(|| invalid("missing fill end tag"))?;
    edits.push(ByteEdit {
        start: if retained { close + 1 } else { offset },
        end: offset,
        replacement: extra,
    });
    apply_edits(&generated, edits, limit)
}

/// Merge the requested stops into the original markup by position. Only a
/// surviving stop can inherit the original color's attributes and children.
pub(super) fn stops(
    input: &[u8],
    document: &Document,
    child: usize,
    source: &GradientProjection,
    gradient: &crate::style::cell_format::GradientFill,
    limit: usize,
) -> Result<Vec<u8>> {
    let old = &document.elements[child];
    let end = old
        .close_start
        .ok_or_else(|| invalid("missing gradient end tag"))?;
    let prefix = qname_prefix(&old.qname);
    let mut edits = Vec::new();
    edits
        .try_reserve_exact(source.stops.len() + gradient.stops().len())
        .map_err(|e| allocation("gradient stop edits", e))?;
    let insert = |stop, at| -> Result<ByteEdit> {
        Ok(ByteEdit {
            start: at,
            end: at,
            replacement: new_gradient_stop_markup(prefix, stop, limit)?,
        })
    };
    let mut requested = gradient.stops().iter().peekable();
    let mut tail = 0;
    for from in &source.stops {
        let color = &document.elements[from.color_element];
        let stop = &document.elements[color
            .parent
            .ok_or_else(|| invalid("missing gradient stop"))?];
        let start = stop.start - old.open_end;
        tail = stop.end - old.open_end;
        while let Some(to) = requested.next_if(|to| to.position() < from.position) {
            edits.push(insert(to, start)?);
        }
        let Some(to) = requested.next_if(|to| to.position() == from.position) else {
            edits.push(ByteEdit {
                start,
                end: tail,
                replacement: Vec::new(),
            });
            continue;
        };
        if from.color != to.color() {
            edits.push(ByteEdit {
                start: color.start - old.open_end,
                end: color.open_end - old.open_end,
                replacement: rewrite_fill_color_opening(
                    &input[color.start..color.open_end],
                    to.color(),
                    limit,
                )?,
            });
        }
    }
    for to in requested {
        edits.push(insert(to, tail)?);
    }
    apply_edits(&input[old.open_end..end], edits, limit)
}
