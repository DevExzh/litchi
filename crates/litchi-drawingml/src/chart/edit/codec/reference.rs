//! A constant series sharing the primary category and value axes.
//! An Office series identifier distinguishes it from a user's constant data.
mod slot;
use super::{Document, NamespaceKind::Chart as C, insert_at, read, remove_node, validation};
use crate::chart::plot_area::TypeGroup;
use crate::chart::types::BarDirection;
use crate::chart::{Chart, Limits};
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
    let source = slot::plots(doc, plot).next().ok_or_else(unsupported)?;
    let axes = doc.children(source, b"axId", C);
    if axes.len() != 2 {
        return Err(unsupported());
    }
    // The model reader has already accepted both identifiers as numbers.
    let mut ids = [Vec::new(), Vec::new()];
    for (id, axis) in ids.iter_mut().zip(axes) {
        *id = doc
            .attribute_from(xml, axis, b"val")?
            .ok_or_else(unsupported)?
            .trim_ascii()
            .to_vec();
    }
    Ok(ids)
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
        let strict = doc.namespace_uri(&doc.node(doc.root).qname) == Some(super::CHART_STRICT);
        let (chart_uri, drawing_uri) = if strict {
            (super::CHART_STRICT, super::DRAWING_STRICT)
        } else {
            (super::CHART_TRANSITIONAL, super::DRAWING_TRANSITIONAL)
        };
        let bind = |name, uri| format!(r#" xmlns:{name}="{}""#, String::from_utf8_lossy(uri));
        let mut chart_ns = bind("c", chart_uri);
        let mut drawing_ns = bind("a", drawing_uri);
        // The editor resolves names against the root of the source part, so
        // a part with other prefixes keeps them. Otherwise the fragment binds
        // its own, because the root need not declare the drawing prefix.
        let c = doc.prefix(doc.root);
        let a = doc.namespace_prefix(super::NamespaceKind::Drawing);
        let standard = c == b"c" && a.as_deref().is_none_or(|p| p == b"a");
        if !standard && a.is_some() {
            chart_ns.clear();
            drawing_ns.clear();
        }
        // Preserve the lexical axis IDs Office uses even when their unsigned
        // model values have different spellings.
        let [x, y] = axis_ids(xml, doc)?.map(|id| String::from_utf8_lossy(&id).into_owned());
        let mut points = String::new();
        for i in 0..size {
            use std::fmt::Write;
            write!(
                points,
                r#"<c:pt idx="{i}"><c:v>{}</c:v></c:pt>"#,
                self.value
            )
            .map_err(|_| unsupported())?;
            if points.len() > room {
                return Err(Error::limit(
                    crate::LimitKind::OutputBytes,
                    points.len(),
                    room,
                ));
            }
        }
        let mut out = format!(
            concat!(
                r#"<c:lineChart{0}><c:grouping val="standard"/><c:varyColors val="0"/><c:ser>"#,
                r#"<c:idx val="{2}"/><c:order val="{2}"/><c:tx><c:v>{3}</c:v></c:tx>"#,
                r#"<c:spPr{0}{1}><></c:spPr>"#,
                r#"<c:marker><c:symbol val="none"/></c:marker><c:val><c:numLit>"#,
                r#"<c:formatCode>General</c:formatCode><c:ptCount val="{4}"/>{5}"#,
                r#"</c:numLit></c:val><c:smooth val="0"/><c:extLst{0}>"#,
                r#"<c:ext uri="{{C3380CC4-5D6E-409C-BE32-E72D297353CC}}">"#,
                r#"<c16:uniqueId xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" val="{6}"/>"#,
                r#"</c:ext></c:extLst></c:ser><c:dLbls><c:showLegendKey val="0"/>"#,
                r#"<c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/>"#,
                r#"<c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>"#,
                r#"<c:marker val="0"/><c:smooth val="0"/>"#,
                r#"<c:axId val="{7}"/><c:axId val="{8}"/></c:lineChart>"#,
            ),
            chart_ns,
            drawing_ns,
            next,
            crate::chart::writer::escaped_text(&self.label),
            size,
            points,
            Self::ID,
            x,
            y,
        );
        let mut line = format!(
            r#"<a:ln w="{}"><a:solidFill>{}</a:solidFill><a:prstDash val="{}"/></a:ln>"#,
            self.width,
            crate::chart::authoring::srgb(&self.color),
            self.dash.as_str(),
        );
        if !standard {
            // '<' in the literal label is always escaped above.
            let rename = |text: String, from, to: &[u8]| {
                text.replace(
                    format!("<{from}:").as_str(),
                    &format!("<{}", super::qname(to, "")),
                )
                .replace(
                    format!("</{from}:").as_str(),
                    &format!("</{}", super::qname(to, "")),
                )
            };
            out = rename(out, "c", &c);
            line = rename(line, "a", a.as_deref().unwrap_or(b"a"));
        }
        // Join the parts last, so that swapped prefixes cannot meet.
        let (head, tail) = out.split_once("<>").ok_or_else(unsupported)?;
        let out = [head, line.as_str(), tail].concat();
        if out.len() > room {
            return Err(Error::limit(crate::LimitKind::OutputBytes, out.len(), room));
        }
        Ok(out.into_bytes())
    }

    /// Insert the auxiliary group immediately after the data plots.
    ///
    /// # Errors
    /// Returns an error for an incompatible chart, missing axes or malformed part.
    pub fn attach(&self, xml: &[u8]) -> Result<Vec<u8>> {
        let chart = read(xml)?;
        let xml = self.attach_with_limit(xml, &chart, Limits::DEFAULT.max_output_bytes)?;
        read(&xml)?;
        Ok(xml)
    }

    pub(crate) fn attach_with_limit(
        &self,
        xml: &[u8],
        chart: &Chart,
        maximum: usize,
    ) -> Result<Vec<u8>> {
        let doc = Document::parse(xml)?;
        let plot = doc.plot_area()?;
        let last = slot::plots(&doc, plot).last().ok_or_else(unsupported)?;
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
