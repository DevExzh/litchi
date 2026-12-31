//! Excel stores chart titles after worksheets and before defined names.

use super::{
    InsertHeadingPair, InsertVector, Replacement, Result, Span, invalid, scan_insert_metadata,
    unsupported,
};
use std::borrow::Cow;

/// Prepare Excel's grouped titles for worksheet insertion and tab removal.
///
/// Returns `None` for a single catalog. A chart-only workbook has no
/// worksheet heading, so supply an empty one for the title editor.
///
/// # Errors
///
/// Returns an error if the chart and worksheet counts disagree with the catalog.
pub fn chart_title_groups(
    content: &[u8],
    worksheets: usize,
    charts: usize,
) -> Result<Option<Cow<'_, [u8]>>> {
    if !content
        .windows(b"HeadingPairs".len())
        .any(|s| s == b"HeadingPairs")
    {
        return Ok(None);
    }
    let Some(metadata) = scan_insert_metadata(content)? else {
        return Ok(None);
    };
    let pairs = &metadata.heading_pairs;
    if let Some((sheets, plots)) = split(pairs)
        && (sheets.count, plots.count) == (worksheets, charts)
    {
        return Ok(Some(Cow::Borrowed(content)));
    }
    if worksheets == 0
        && let Some(plots) = pairs.first()
        && plots.label.trim() == "Charts"
        && plots.count == charts
    {
        let vector = metadata.heading_vector;
        let (size, span) = vector.size.ok_or_else(|| unsupported(false))?;
        if size != metadata.heading_variant_count {
            return Err(unsupported(false));
        }
        let start = plots.separate_label.unwrap_or(plots.variant).start;
        let prefix = vector
            .name
            .strip_suffix(b"vector")
            .ok_or_else(|| unsupported(false))?;
        let p = std::str::from_utf8(prefix).map_err(|_| unsupported(false))?;
        let bytes = format!("<{p}variant><{p}lpstr>Worksheets</{p}lpstr></{p}variant><{p}variant><{p}i4>0</{p}i4></{p}variant>").into_bytes();
        let edits = vec![
            count(span, size + 2),
            Replacement {
                span: Span { start, end: start },
                bytes,
            },
        ];
        return Ok(
            super::apply_replacements(content, edits, "worksheet title heading")?.map(Cow::Owned),
        );
    }
    if pairs.iter().any(|pair| pair.label.trim() == "Charts") {
        return Err(unsupported(false));
    }
    Ok(None)
}

pub(super) fn split(
    pairs: &[InsertHeadingPair],
) -> Option<(&InsertHeadingPair, &InsertHeadingPair)> {
    match pairs {
        [sheets, charts, ..]
            if sheets.label.trim() == "Worksheets"
                && charts.label.trim() == "Charts"
                && charts.count > 0 =>
        {
            Some((sheets, charts))
        },
        _ => None,
    }
}

pub(super) fn remove(
    pairs: &[InsertHeadingPair],
    vector: &InsertVector,
    positions: &[usize],
    dropped_names: usize,
    replacements: &mut Vec<Replacement>,
) -> Result<()> {
    let grouped = split(pairs).is_some();
    let n = if grouped {
        positions.partition_point(|&i| i < pairs[0].count)
    } else {
        positions.len()
    };
    let (size, span) = vector.size.ok_or_else(|| invalid("missing heading size"))?;
    let mut remaining = size;
    for group in pairs {
        let removed = match group.label.trim() {
            "Charts" => positions.len() - n,
            "Worksheets" | "Sheet" => n,
            _ => dropped_names,
        };
        if grouped && group.count == removed {
            // Each variant has its own source span. Keep comments or other
            // producer content between a label and its count.
            for span in [group.separate_label, Some(group.variant)]
                .into_iter()
                .flatten()
            {
                remaining -= 1;
                replacements.push(Replacement {
                    span,
                    bytes: Vec::new(),
                });
            }
        } else if removed != 0 {
            replacements.push(count(group.span, group.count - removed));
        }
    }
    if remaining != size {
        replacements.push(count(span, remaining));
    }
    Ok(())
}

fn count(span: Span, value: usize) -> Replacement {
    Replacement {
        span,
        bytes: value.to_string().into_bytes(),
    }
}
