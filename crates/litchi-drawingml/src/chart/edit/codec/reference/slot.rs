//! Keep a selected series separate while the host edits the data plots.
use super::super::{apply_ranges, parse_u32};
use super::{
    C, Chart, Document, ReferenceLine, Result, TypeGroup, insert_at, remove_node, unsupported,
};
use std::ops::Range;

/// The exact source plot and series selected before any data edits.
#[derive(Clone, Debug)]
pub struct ReferenceSlot {
    group: usize,
    series: usize,
    index: u32,
    order: u32,
    separate: bool,
    follows_data: bool,
}

/// The original plot (or a single series in a combined line plot).
pub struct SavedLine<'a> {
    source: &'a [u8],
    slot: ReferenceSlot,
    index: Range<usize>,
    order: Range<usize>,
    axes: Vec<Range<usize>>,
    points: Vec<Range<usize>>,
    count: Option<Range<usize>>,
    prefix: Vec<u8>,
}

fn marked(s: &crate::chart::Series) -> Result<bool> {
    use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};
    let Some(ext) = &s.extension_list else {
        return Ok(false);
    };
    let xml = ext.as_xml();
    if !xml
        .windows(ReferenceLine::ID.len())
        .any(|s| s == ReferenceLine::ID.as_bytes())
    {
        return Ok(false);
    }
    let mut reader = NsReader::from_reader(xml);
    let mut found = false;
    loop {
        match reader.read_resolved_event().map_err(|_| unsupported())? {
            (ResolveResult::Bound(ns), Event::Start(e) | Event::Empty(e))
                if e.local_name().as_ref() == b"uniqueId"
                    && ns.as_ref() == b"http://schemas.microsoft.com/office/drawing/2014/chart" =>
            {
                if found
                    || e.try_get_attribute("val")
                        .map_err(|_| unsupported())?
                        .is_none_or(|a| a.value.as_ref() != ReferenceLine::ID.as_bytes())
                {
                    return Err(unsupported());
                }
                found = true;
            },
            (_, Event::Eof) => return found.then_some(true).ok_or_else(unsupported),
            _ => {},
        }
    }
}

// OfficeCLI writes an unbound series with no categories, a hidden
// marker, an explicit dash and a literal value repeated across the plot.
fn office_line(s: &crate::chart::Series, plot: &crate::chart::plot_area::LineTypeGroup) -> bool {
    use crate::chart::edit::formatting::{child, fragment};
    let hidden = match s.marker_symbol {
        Some(symbol) => symbol == crate::chart::types::MarkerStyle::None,
        None => !plot.marker,
    };
    if s.categories.is_some() || !hidden {
        return false;
    }
    let Some(data) = s.values.as_ref() else {
        return false;
    };
    if data.source_ref.is_some()
        || data.values.len() < 2
        || !data.values.iter().all(|&v| v == data.values[0])
    {
        return false;
    }
    let Some(mut reader) = s
        .shape_properties
        .as_ref()
        .and_then(|sp| fragment(sp.as_xml()))
    else {
        return false;
    };
    child(&mut reader, &[b"ln"]).is_some() && child(&mut reader, &[b"prstDash"]).is_some()
}

impl ReferenceSlot {
    /// Find one auxiliary series in the unedited source model.
    ///
    /// # Errors
    /// Ambiguous or damaged identities cannot be edited.
    pub fn find(chart: &Chart) -> Result<Option<Self>> {
        let groups = &chart.plot_area.type_groups;
        let mut result = None;
        for (group, g) in groups.iter().enumerate() {
            let TypeGroup::Line(plot) = g else { continue };
            for (series, s) in plot.common.series.iter().enumerate() {
                if marked(s)? {
                    let data = s.values.as_ref().ok_or_else(unsupported)?;
                    if data.source_ref.is_some()
                        || data.values.is_empty()
                        || !data.values.iter().all(|&v| v == data.values[0])
                    {
                        return Err(unsupported());
                    }
                } else if (groups.len() == 1 && plot.common.series.len() == 1)
                    || !office_line(s, plot)
                {
                    continue;
                }
                let separate = plot.common.series.len() == 1;
                let slot = Self {
                    group,
                    series,
                    index: s.index,
                    order: s.order,
                    separate,
                    follows_data: separate
                        && group + 1 == groups.len()
                        && s.index == s.order
                        && groups[..group]
                            .iter()
                            .map(|g| g.common().series.len())
                            .sum::<usize>()
                            == s.index as usize,
                };
                if (separate && groups.len() == 1) || result.replace(slot).is_some() {
                    return Err(unsupported());
                }
            }
        }
        Ok(result)
    }

    /// The location in the source model.
    #[must_use]
    pub fn position(&self) -> (usize, usize) {
        (self.group, self.series)
    }

    /// Lift this series out of its source, retaining Office's spelling.
    ///
    /// # Errors
    /// Returns an error if the XML no longer describes the selected series.
    pub fn split<'a>(&self, xml: &'a [u8]) -> Result<(Vec<u8>, SavedLine<'a>)> {
        let doc = Document::parse(xml)?;
        let group = plots(&doc, doc.plot_area()?)
            .nth(self.group)
            .ok_or_else(unsupported)?;
        let members = doc.children(group, b"ser", C);
        let ser = *members.get(self.series).ok_or_else(unsupported)?;
        if doc.node(group).local != b"lineChart" || self.separate != (members.len() == 1) {
            return Err(unsupported());
        }
        let owner = if self.separate { group } else { ser };
        let node = doc.node(owner);
        let range = |id| -> Result<Range<usize>> {
            let r = doc
                .find_attribute(xml, id, b"val")?
                .ok_or_else(unsupported)?
                .value_range;
            Ok(r.start - node.start..r.end - node.start)
        };
        let id = |name: &[u8], expected| {
            let n = doc.child(ser, name, C)?.ok_or_else(unsupported)?;
            if parse_u32(
                &doc.attribute_from(xml, n, b"val")?
                    .ok_or_else(unsupported)?,
            )? != expected
            {
                return Err(unsupported());
            }
            range(n)
        };
        let mut axes = Vec::new();
        if self.separate {
            for axis in doc.children(group, b"axId", C) {
                axes.push(range(axis)?);
            }
        }
        let values = doc.child(ser, b"val", C)?.ok_or_else(unsupported)?;
        let literal = doc.child(values, b"numLit", C)?.ok_or_else(unsupported)?;
        let count = doc.child(literal, b"ptCount", C)?.map(range).transpose()?;
        let points = doc
            .direct(literal)
            .map(|i| doc.node(i))
            .filter(|n| n.local == b"pt" && doc.matches_namespace(n, C))
            .map(|n| n.start - node.start..n.end - node.start)
            .collect();
        let saved = SavedLine {
            source: &xml[node.start..node.end],
            slot: self.clone(),
            index: id(b"idx", self.index)?,
            order: id(b"order", self.order)?,
            axes,
            points,
            count,
            prefix: doc.prefix(literal),
        };
        Ok((remove_node(xml, &doc, owner)?, saved))
    }
}

fn plots(doc: &Document, plot: usize) -> impl Iterator<Item = usize> + '_ {
    doc.direct(plot).filter(|&i| {
        let n = doc.node(i);
        n.local.ends_with(b"Chart") && doc.matches_namespace(n, C)
    })
}

impl SavedLine<'_> {
    /// Put the original XML back, updating only identifiers and length when necessary.
    ///
    /// # Errors
    /// The edited chart must still admit the line and have enough points.
    pub fn restore(self, xml: &[u8], chart: &Chart, value: f64) -> Result<Vec<u8>> {
        let doc = Document::parse(xml)?;
        let plot = doc.plot_area()?;
        let (next, size) = super::layout(xml, chart, &doc)?;
        let mut patches = Vec::new();
        let index = self.slot.index;
        let collides = chart
            .plot_area
            .type_groups
            .iter()
            .flat_map(|g| &g.common().series)
            .any(|s| s.index == index || s.order == self.slot.order);
        // A target at the end of a dense sequence keeps that position
        // after either adding or removing data series. Otherwise keep
        // Office's original identifiers unless another series took them.
        if collides || (self.slot.follows_data && index != next) {
            patches.push((self.index, next.to_string()));
            patches.push((self.order, next.to_string()));
        }
        let at = if self.slot.separate {
            let [x, y] = super::axis_ids(xml, &doc)?;
            if self.axes.len() != 2 {
                return Err(unsupported());
            }
            for (r, id) in self.axes.into_iter().zip([x, y]) {
                if self.source[r.clone()] != id {
                    patches.push((r, String::from_utf8(id).map_err(|_| unsupported())?));
                }
            }
            if !self.slot.follows_data
                && let Some(next) = plots(&doc, plot).nth(self.slot.group)
            {
                doc.node(next).start
            } else {
                doc.node(plots(&doc, plot).last().ok_or_else(unsupported)?)
                    .end
            }
        } else {
            let group = plots(&doc, plot)
                .nth(self.slot.group)
                .ok_or_else(unsupported)?;
            if doc.node(group).local != b"lineChart" {
                return Err(unsupported());
            }
            let members = doc.children(group, b"ser", C);
            if let Some(&next) = members.get(self.slot.series) {
                doc.node(next).start
            } else {
                doc.node(*members.last().ok_or_else(unsupported)?).end
            }
        };
        if size != self.points.len() {
            // Keep surviving points, including their individual format codes.
            if let Some(count) = self.count {
                patches.push((count, size.to_string()));
            }
            if size < self.points.len() {
                for r in self.points.into_iter().skip(size) {
                    patches.push((r, String::new()));
                }
            } else {
                use std::fmt::Write;
                let at = self.points.last().ok_or_else(unsupported)?.end;
                let pt = super::super::qname(&self.prefix, "pt");
                let v = super::super::qname(&self.prefix, "v");
                let mut extra = String::new();
                for i in self.points.len()..size {
                    write!(extra, r#"<{pt} idx="{i}"><{v}>{value}</{v}></{pt}>"#)
                        .map_err(|_| unsupported())?;
                    if extra.len() > super::validation::MAX_XML_BYTES {
                        return Err(unsupported());
                    }
                }
                patches.push((at..at, extra));
            }
        }
        let part = if patches.is_empty() {
            None
        } else {
            Some(apply_ranges(self.source, patches)?)
        };
        insert_at(xml, at, part.as_deref().unwrap_or(self.source))
    }
}
