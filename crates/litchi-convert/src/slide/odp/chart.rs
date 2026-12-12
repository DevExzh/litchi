//! Classic chart families whose series refer to the embedded local table.

use crate::shared::odf::read::Node;
use crate::shared::odf::read::{Expansion, child, document, paragraph};
use crate::{FileFormat, Result};
use litchi_odf_common::namespace::*;
use litchi_pptx::authoring::chart::{Kind, Series, Spec, Variant};

pub(super) fn read(
    xml: &str,
    expansion: &Expansion,
    rec: &mut crate::report::Recorder<'_>,
) -> Result<Option<Spec>> {
    let doc = document(xml, FileFormat::Odp)?;
    let Some(chart) = doc
        .descendants()
        .find(|n| n.has_tag_name((CHARTNS, "chart")))
    else {
        return Ok(None);
    };
    chart.consumed();
    let Some(table) = child(chart, TABLENS, "table") else {
        return Ok(None);
    };
    let kind = match chart
        .copied((CHARTNS, "class"))
        .and_then(|s| s.rsplit(':').next())
    {
        Some("bar") => Kind::Column,
        Some("line") => Kind::Line,
        Some("area") => Kind::Area,
        Some("circle") => Kind::Pie,
        Some("ring") => Kind::Doughnut,
        Some("radar") => Kind::Radar,
        _ => return Ok(None),
    };
    let mut rows = Vec::new();
    for r in table
        .descendants()
        .filter(|n| n.has_tag_name((TABLENS, "table-row")))
    {
        r.consumed();
        if r.attribute((TABLENS, "number-rows-repeated")).is_some() {
            return Ok(None);
        }
        let mut row = Vec::new();
        for c in r
            .children()
            .filter(|n| n.has_tag_name((TABLENS, "table-cell")))
        {
            if c.attribute((TABLENS, "number-columns-repeated")).is_some() {
                return Ok(None);
            }
            row.push(c);
        }
        rows.push(row);
    }
    let table_name = table.copied((TABLENS, "name")).unwrap_or("local-table");
    let cells = |addr: &str| -> Option<Vec<Node<'_, '_>>> {
        let (a, b) = addr
            .split_once(':')
            .map_or((addr, None), |(a, b)| (a, Some(b)));
        let coord = |s: &str| {
            let (name, cell) = s.rsplit_once('.')?;
            if !name.is_empty() && name.trim_start_matches('$').trim_matches('\'') != table_name {
                return None;
            }
            let cell = cell.replace('$', "");
            let i = cell.find(|c: char| c.is_ascii_digit())?;
            let mut col = 0usize;
            for c in cell[..i].bytes() {
                let d = c
                    .to_ascii_uppercase()
                    .checked_sub(b'A')
                    .filter(|v| *v < 26)?;
                col = col.checked_mul(26)?.checked_add(usize::from(d) + 1)?;
            }
            Some((
                cell[i..].parse::<usize>().ok()?.checked_sub(1)?,
                col.checked_sub(1)?,
            ))
        };
        let (r, c) = coord(a)?;
        let (rr, cc) = b.map(coord).unwrap_or(Some((r, c)))?;
        if r > rr || c > cc || (c != cc && r != rr) {
            return None;
        }
        let mut result = Vec::new();
        for row in rows.get(r..=rr)? {
            result.extend_from_slice(row.get(c..=cc)?);
        }
        Some(result)
    };
    let text = |n: Node<'_, '_>| {
        child(n.consumed(), TEXTNS, "p")
            .map(|p| paragraph(p, expansion, FileFormat::Odp))
            .transpose()
            .map(Option::unwrap_or_default)
    };
    let mut spec = Spec::new(Variant::new(kind));
    if let Some(title) = child(chart, CHARTNS, "title") {
        spec = spec.with_title(text(title)?);
    }
    let categories = chart
        .descendants()
        .find(|n| n.has_tag_name((CHARTNS, "categories")))
        .and_then(|n| {
            n.consumed()
                .map_attribute((TABLENS, "cell-range-address"), cells)
        });
    if let Some(cats) = categories {
        spec = spec.with_categories(cats.into_iter().map(text).collect::<Result<Vec<_>>>()?);
    }
    for series in chart
        .descendants()
        .filter(|n| n.has_tag_name((CHARTNS, "series")))
    {
        series.consumed();
        let name = series
            .map_attribute((CHARTNS, "label-cell-address"), |address| {
                let cells = cells(address)?;
                match cells.as_slice() {
                    [label] => Some(*label),
                    _ => None,
                }
            })
            .map(text)
            .transpose()?
            .unwrap_or_default();
        let Some(data) = series.map_attribute((CHARTNS, "values-cell-range-address"), |addr| {
            cells(addr)?
                .into_iter()
                .map(|cell| {
                    cell.consumed().map_attribute((OFFICENS, "value"), |s| {
                        s.parse::<f64>().ok().filter(|v| v.is_finite())
                    })
                })
                .collect::<Option<Vec<_>>>()
        }) else {
            doc.finish("embedded content.xml", FileFormat::Odp, None, rec)?;
            return Ok(None);
        };
        spec = spec.with_series(Series::new(name, data));
    }
    doc.finish("embedded content.xml", FileFormat::Odp, None, rec)?;
    if spec.validate().is_err() {
        return Ok(None);
    }
    Ok(Some(spec))
}
