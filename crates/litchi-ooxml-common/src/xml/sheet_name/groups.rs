//! Excel stores chart titles after worksheets and before defined names.

use super::{
    InsertHeadingPair, InsertVector, Replacement, Result, Span, invalid, scan_insert_metadata,
    unsupported,
};

/// Check whether Excel grouped the titles by kind instead of using tab order.
///
/// # Errors
///
/// Returns an error if the chart and worksheet counts disagree with the catalog.
pub fn has_chart_titles(content: &[u8], worksheets: usize, charts: usize) -> Result<bool> {
    if !content
        .windows(b"HeadingPairs".len())
        .any(|s| s == b"HeadingPairs")
    {
        return Ok(false);
    }
    let Some(metadata) = scan_insert_metadata(content)? else {
        return Ok(false);
    };
    let pairs = &metadata.heading_pairs;
    if !pairs.iter().any(|pair| pair.label.trim() == "Charts") {
        return Ok(false);
    }
    let [sheets, plots, ..] = pairs.as_slice() else {
        return Err(unsupported(false));
    };
    if sheets.label.trim() != "Worksheets"
        || sheets.count != worksheets
        || plots.label.trim() != "Charts"
        || plots.count != charts
    {
        return Err(unsupported(false));
    }
    Ok(true)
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
    replacements: &mut Vec<Replacement>,
) -> Result<()> {
    let Some((sheets, charts)) = split(pairs) else {
        let sheets = pairs
            .first()
            .ok_or_else(|| invalid("missing sheet heading"))?;
        replacements.push(count(sheets.span, sheets.count - positions.len()));
        return Ok(());
    };
    let n = positions.partition_point(|&i| i < sheets.count);
    for (group, removed) in [(sheets, n), (charts, positions.len() - n)] {
        if removed == 0 {
            continue;
        }
        if group.count == removed {
            let (size, span) = vector.size.ok_or_else(|| invalid("missing heading size"))?;
            replacements.push(count(span, size - group.variants));
            replacements.push(Replacement {
                span: group.whole,
                bytes: Vec::new(),
            });
        } else {
            replacements.push(count(group.span, group.count - removed));
        }
    }
    Ok(())
}

fn count(span: Span, value: usize) -> Replacement {
    Replacement {
        span,
        bytes: value.to_string().into_bytes(),
    }
}
