//! Carry producer markup from a pattern or gradient onto its replacement.

use super::{
    ByteEdit, Document, Error, Fill, GradientProjection, Result, allocation, apply_edits,
    expand_empty_pattern, invalid, raw_attributes, rewrite_fill_color_opening,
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

pub(super) fn removed_color() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        "replace_fill",
        "a fill color or gradient stop contains extension data. Keep the fill kind and stop positions",
    )
}

/// When the stops have their own extensions, edit the source colors at
/// their original positions. A replacement must leave each stop in place.
pub(super) fn stops(
    input: &[u8],
    document: &Document,
    child: Option<usize>,
    source: &GradientProjection,
    replacement: &Fill,
    limit: usize,
) -> Result<Vec<u8>> {
    let Fill::Gradient(gradient) = replacement else {
        return Err(removed_color());
    };
    if source.stops.len() != gradient.stops().len()
        || !source
            .stops
            .iter()
            .zip(gradient.stops())
            .all(|(old, new)| old.position == new.position())
    {
        return Err(removed_color());
    }
    let index = child.ok_or_else(|| invalid("missing gradient element"))?;
    let old = &document.elements[index];
    let end = old
        .close_start
        .ok_or_else(|| invalid("missing gradient end tag"))?;
    let mut edits = Vec::new();
    edits
        .try_reserve_exact(source.stops.len())
        .map_err(|e| allocation("gradient color edits", e))?;
    for (from, to) in source.stops.iter().zip(gradient.stops()) {
        if from.color != to.color() {
            let item = &document.elements[from.color_element];
            edits.push(ByteEdit {
                start: item.start - old.open_end,
                end: item.open_end - old.open_end,
                replacement: rewrite_fill_color_opening(
                    &input[item.start..item.open_end],
                    to.color(),
                    limit,
                )?,
            });
        }
    }
    apply_edits(&input[old.open_end..end], edits, limit)
}
