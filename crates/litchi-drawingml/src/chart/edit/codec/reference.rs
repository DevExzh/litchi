//! A constant series sharing the primary category and value axes.
//! An Office series identifier distinguishes it from a user's constant data.
use super::{Document, NamespaceKind::Chart as C, insert_at, remove_node, validation};
use crate::chart::data::{NumericData, TitleText};
use crate::chart::plot_area::{LineTypeGroup, TypeGroup};
use crate::chart::types::{BarDirection, BarGrouping, MarkerStyle};
use crate::chart::{Chart, ExtensionList, Limits, Series, ShapeProperties};
use crate::color::Argb;
use crate::line::PresetDash;
use crate::{Error, Result};

/// An independent, constant line across a category chart.
#[derive(Debug, Clone, PartialEq)]
pub struct ReferenceLine {
    /// The ordinate in the units of the first value axis.
    pub value: f64,
    /// Literal legend entry.
    pub label: String,
    /// Stroke color, including optional opacity.
    pub color: Argb,
    /// Stroke width in English metric units.
    pub width: u32,
    /// Stroke pattern.
    pub dash: PresetDash,
}

fn unsupported() -> Error {
    Error::Invalid("the chart cannot hold a separate reference line on its primary axes".into())
}

// Cache entries omit blanks. Count the positions of the data and category
// ranges only, excluding titles, error bars and extension payloads.
fn positions(xml: &[u8], doc: &Document) -> Result<usize> {
    let mut size = 0;
    let plot = doc.plot_area()?;
    for (id, node) in doc.nodes.iter().enumerate() {
        if node.local != b"ptCount" || !doc.matches_namespace(node, C) {
            continue;
        }
        let mut parent = node.parent;
        while let Some(i) = parent {
            let n = doc.node(i);
            if !doc.matches_namespace(n, C) {
                break;
            }
            match n.local.as_slice() {
                b"numLit" | b"strLit" | b"numCache" | b"strCache" | b"numRef" | b"strRef"
                | b"multiLvlStrRef" | b"multiLvlStrCache" => parent = n.parent,
                b"cat" | b"val" => {
                    if let Some(series) = n.parent
                        && doc.node(series).local == b"ser"
                        && doc
                            .node(series)
                            .parent
                            .is_some_and(|g| doc.node(g).parent == Some(plot))
                    {
                        let value = doc
                            .attribute_from(xml, id, b"val")?
                            .ok_or_else(unsupported)?;
                        size = size.max(super::parse_u32(value.trim_ascii())? as usize);
                    }
                    break;
                },
                _ => break,
            }
        }
    }
    Ok(size)
}

fn axis_ids(xml: &[u8], doc: &Document) -> Result<[Vec<u8>; 2]> {
    let plot = doc.plot_area()?;
    let source = doc
        .direct(plot)
        .find(|&i| {
            let n = doc.node(i);
            n.local.ends_with(b"Chart") && doc.matches_namespace(n, C)
        })
        .ok_or_else(unsupported)?;
    let axes = doc.children(source, b"axId", C);
    let [a, b] = axes.as_slice() else {
        return Err(unsupported());
    };
    let read = |&id: &usize| {
        let raw = doc
            .attribute_from(xml, id, b"val")?
            .ok_or_else(unsupported)?;
        let digits = raw.trim_ascii();
        if !digits
            .strip_prefix(b"-")
            .unwrap_or(digits)
            .iter()
            .all(u8::is_ascii_digit)
        {
            return Err(unsupported());
        }
        Ok(digits.to_vec())
    };
    Ok([read(a)?, read(b)?])
}

impl ReferenceLine {
    /// Series identity reserved for the auxiliary line.
    pub const ID: &'static str = "{4C495443-4849-4000-8000-5245464C494E}";

    fn group(&self, xml: &[u8], chart: &Chart, doc: &Document, room: usize) -> Result<Vec<u8>> {
        validation::validate_text(&self.label, "reference label")?;
        let groups = &chart.plot_area.type_groups;
        let first = groups.first().ok_or_else(unsupported)?;
        if !(1..=1_270_000).contains(&self.width)
            || !self.value.is_finite()
            || !groups.iter().all(|g| match g {
                TypeGroup::Area(_) | TypeGroup::Line(_) => true,
                TypeGroup::Bar(b) => b.direction == BarDirection::Column,
                _ => false,
            })
        {
            return Err(unsupported());
        }
        let mut next = 0;
        let mut count = 0;
        let mut size = 0;
        for s in groups.iter().flat_map(|g| &g.common().series) {
            next = next.max(s.index).max(s.order);
            size = size
                .max(s.categories.as_ref().map_or(0, |c| c.values.len()))
                .max(s.values.as_ref().map_or(0, |v| v.values.len()));
            for source in [
                s.categories.as_ref().and_then(|v| v.source_ref.as_ref()),
                s.values.as_ref().and_then(|v| v.source_ref.as_ref()),
            ]
            .into_iter()
            .flatten()
            {
                // A simple range also determines the size when the cell cache is absent.
                if let Some(n) = super::range_points(&source.formula) {
                    size = size.max(n);
                }
            }
            count += 1;
        }
        size = size.max(positions(xml, doc)?);
        if !(2..=Limits::DEFAULT.max_points).contains(&size)
            || count >= Limits::DEFAULT.max_series
            || first.common().axis_ids.len() != 2
        {
            return Err(unsupported());
        }
        let mut target = Series::new(next.checked_add(1).ok_or_else(unsupported)?);
        target.title = Some(TitleText::from_string(self.label.clone()));
        target.marker_symbol = Some(MarkerStyle::None);
        target.values = Some(NumericData::from_values(vec![self.value; size]));
        // Each inserted fragment binds its own prefixes, including on charts
        // whose root uses a default namespace or a different prefix.
        let strict = doc.namespace_uri(&doc.node(doc.root).qname) == Some(super::CHART_STRICT);
        let uri = |s| std::str::from_utf8(s).map_err(|_| unsupported());
        let chart_ns = uri(if strict {
            super::CHART_STRICT
        } else {
            super::CHART_TRANSITIONAL
        })?;
        let drawing_ns = uri(if strict {
            super::DRAWING_STRICT
        } else {
            super::DRAWING_TRANSITIONAL
        })?;
        let rgb = crate::chart::authoring::srgb(&self.color);
        let dash = self.dash.as_str();
        target.shape_properties = Some(ShapeProperties::from_xml(format!(
            r#"<c:spPr xmlns:c="{chart_ns}" xmlns:a="{drawing_ns}"><a:ln w="{}"><a:solidFill>{rgb}</a:solidFill><a:prstDash val="{dash}"/></a:ln></c:spPr>"#, self.width
        ).into_bytes())?);
        target.extension_list = Some(ExtensionList::from_xml(format!(
            r#"<c:extLst xmlns:c="{chart_ns}"><c:ext uri="{{C3380CC4-5D6E-409C-BE32-E72D297353CC}}"><c16:uniqueId xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" val="{}"/></c:ext></c:extLst>"#, Self::ID
        ).into_bytes())?);
        let mut line = LineTypeGroup::new(BarGrouping::Standard);
        line.marker = false;
        line.common.axis_ids.clone_from(&first.common().axis_ids);
        line.common.add_series(target);
        let mut bytes = Vec::new();
        let binding = format!(r#" xmlns:c="{chart_ns}""#);
        crate::chart::writer::write_line_chart(
            &mut bytes,
            &line,
            room.saturating_sub(binding.len()),
        )?;
        let open = b"<c:lineChart".len();
        bytes.splice(open..open, binding.bytes());
        // The model stores axis identifiers as u32, but Office also compares
        // their spelling. A negative identifier must stay negative here.
        let axis = axis_ids(xml, doc)?;
        if axis.iter().any(|v| v.starts_with(b"-")) {
            let mut text = String::from_utf8(bytes).map_err(|_| unsupported())?;
            for (id, raw) in first.common().axis_ids.iter().zip(axis) {
                let signed = std::str::from_utf8(&raw).map_err(|_| unsupported())?;
                if signed.starts_with('-') {
                    text = text.replace(
                        &format!(r#"<c:axId val="{id}"/>"#),
                        &format!(r#"<c:axId val="{signed}"/>"#),
                    );
                }
            }
            bytes = text.into_bytes();
            if bytes.len() > room {
                return Err(Error::limit(
                    crate::LimitKind::OutputBytes,
                    bytes.len(),
                    room,
                ));
            }
        }
        Ok(bytes)
    }

    /// Insert the auxiliary group immediately after the data plots.
    ///
    /// # Errors
    /// Returns an error for an incompatible chart, missing axes or malformed part.
    pub fn attach(&self, xml: &[u8], chart: &Chart) -> Result<Vec<u8>> {
        self.attach_with_limit(xml, chart, Limits::DEFAULT.max_output_bytes)
    }

    pub(crate) fn attach_with_limit(
        &self,
        xml: &[u8],
        chart: &Chart,
        maximum: usize,
    ) -> Result<Vec<u8>> {
        let doc = Document::parse(xml)?;
        let plot = doc.plot_area()?;
        let last = doc
            .direct(plot)
            .filter(|&i| {
                let n = doc.node(i);
                n.local.ends_with(b"Chart") && doc.matches_namespace(n, C)
            })
            .last()
            .ok_or_else(unsupported)?;
        insert_at(
            xml,
            doc.node(last).end,
            &self.group(xml, chart, &doc, maximum.saturating_sub(xml.len()))?,
        )
    }

    /// Remove a previously identified line. If Office merged it into a
    /// data plot, keep that plot and its other series.
    ///
    /// # Errors
    /// Returns an error when the series identity or parent is ambiguous.
    pub fn detach(xml: &[u8]) -> Result<Vec<u8>> {
        let doc = Document::parse(xml)?;
        let mut target = None;
        // Office can reuse c:idx between plot groups. Only the extension
        // on the direct series child identifies the requested line.
        let plot = doc.plot_area()?;
        for (id, node) in doc.nodes.iter().enumerate() {
            if node.local != b"uniqueId"
                || doc.attribute_from(xml, id, b"val")?.as_deref() != Some(Self::ID.as_bytes())
                || !doc.in_scope(
                    xml,
                    id,
                    b"http://schemas.microsoft.com/office/drawing/2014/chart",
                )?
            {
                continue;
            }
            let parent = |i| doc.node(i).parent.ok_or_else(unsupported);
            let ext = parent(id)?;
            let list = parent(ext)?;
            let series = parent(list)?;
            let group = parent(series)?;
            for (i, name) in [
                (ext, "ext"),
                (list, "extLst"),
                (series, "ser"),
                (group, "lineChart"),
            ] {
                let n = doc.node(i);
                if n.local != name.as_bytes() || !doc.matches_namespace(n, C) {
                    return Err(unsupported());
                }
            }
            if parent(group)? != plot || target.replace((group, series)).is_some() {
                return Err(unsupported());
            }
        }
        let (group, series) = target.ok_or_else(unsupported)?;
        let remove = if doc.children(group, b"ser", C).len() == 1 {
            group
        } else {
            series
        };
        remove_node(xml, &doc, remove)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::chart::authoring::{Kind, Series, Spec, Variant};

    #[test]
    fn the_target_uses_the_remaining_output_budget() {
        let spec = Spec::new(Variant::new(Kind::Column))
            .with_series(Series::new("Sales", vec![3., 7.]))
            .with_reference_line(ReferenceLine {
                value: 5.,
                label: "Goal".into(),
                color: Argb::parse("FF8800").unwrap(),
                width: 19_050,
                dash: PresetDash::Dash,
            });
        let xml = spec.to_xml(None).unwrap();
        let mut limits = Limits::DEFAULT;
        limits.max_output_bytes = xml.len();
        assert_eq!(spec.to_xml_with_policy(None, &limits).unwrap(), xml);
        limits.max_output_bytes -= 1;
        assert!(matches!(
            spec.to_xml_with_policy(None, &limits),
            Err(Error::Limit {
                kind: crate::LimitKind::OutputBytes,
                ..
            })
        ));
    }
}
