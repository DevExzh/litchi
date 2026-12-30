//! A constant series sharing the primary category and value axes.
//! An Office series identifier distinguishes it from a user's constant data.
mod slot;
use super::{Document, NamespaceKind::Chart as C, insert_at, remove_node, validation};
use crate::chart::data::{NumericData, TitleText};
use crate::chart::plot_area::{LineTypeGroup, TypeGroup};
use crate::chart::types::{BarDirection, BarGrouping, MarkerStyle};
use crate::chart::{Chart, ExtensionList, Limits, Series, ShapeProperties};
use crate::color::Argb;
use crate::line::PresetDash;
use crate::{Error, Result};
pub use slot::{ReferenceSlot, SavedLine};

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

fn layout(xml: &[u8], chart: &Chart, doc: &Document) -> Result<(u32, usize)> {
    let groups = &chart.plot_area.type_groups;
    let first = groups.first().ok_or_else(unsupported)?;
    if !groups.iter().all(|g| match g {
        TypeGroup::Area(_) | TypeGroup::Line(_) => true,
        TypeGroup::Bar(b) => b.direction == BarDirection::Column,
        _ => false,
    }) {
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
    Ok((next.checked_add(1).ok_or_else(unsupported)?, size))
}

impl ReferenceLine {
    /// Series identity reserved for the auxiliary line.
    pub const ID: &'static str = "{4C495443-4849-4000-8000-5245464C494E}";

    fn group(&self, xml: &[u8], chart: &Chart, doc: &Document, room: usize) -> Result<Vec<u8>> {
        validation::validate_text(&self.label, "reference label")?;
        if !(1..=1_270_000).contains(&self.width) || !self.value.is_finite() {
            return Err(unsupported());
        }
        let (next, size) = layout(xml, chart, doc)?;
        let first = chart
            .plot_area
            .type_groups
            .first()
            .ok_or_else(unsupported)?;
        let mut target = Series::new(next);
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
        // The editor resolves names against the root of the source part.
        // Keep its prefixes, and preserve the lexical axis IDs Office uses
        // even when their unsigned model values have different spellings.
        let chart = doc.prefix(doc.root);
        let drawing = doc.namespace_prefix(super::NamespaceKind::Drawing);
        let axes = axis_ids(xml, doc)?;
        let standard = chart == b"c" && drawing.as_deref().is_none_or(|p| p == b"a");
        if standard
            && !axes
                .iter()
                .any(|v| v.starts_with(b"-") || v.starts_with(b"0"))
        {
            return Ok(bytes);
        }
        let mut out = Vec::with_capacity(bytes.len());
        let mut axes = axes.iter();
        // Only the freshly serialized fragment is rewritten. '<' in a
        // literal label is always escaped by the writer.
        for tag in bytes.split(|&b| b == b'<').skip(1) {
            out.push(b'<');
            let tag = if let Some(end) = tag.strip_prefix(b"/") {
                out.push(b'/');
                end
            } else {
                tag
            };
            let (prefix, body) = if let Some(body) = tag.strip_prefix(b"c:") {
                (chart.as_slice(), body)
            } else if let Some(body) = tag.strip_prefix(b"a:") {
                (drawing.as_deref().unwrap_or(b"a"), body)
            } else {
                out.extend_from_slice(tag);
                continue;
            };
            if !prefix.is_empty() {
                out.extend_from_slice(prefix);
                out.push(b':');
            }
            if body.starts_with(b"axId ") {
                out.extend_from_slice(b"axId val=\"");
                out.extend_from_slice(axes.next().ok_or_else(unsupported)?);
                out.extend_from_slice(b"\"/>");
            } else if !standard
                && drawing.is_some()
                && (body.starts_with(b"spPr ")
                    || body.starts_with(b"extLst ")
                    || body.starts_with(b"lineChart "))
            {
                let name = body.split(|&b| b == b' ').next().ok_or_else(unsupported)?;
                out.extend_from_slice(name);
                out.push(b'>');
            } else {
                out.extend_from_slice(body);
            }
            if out.len() > room {
                return Err(Error::limit(crate::LimitKind::OutputBytes, out.len(), room));
            }
        }
        Ok(out)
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
