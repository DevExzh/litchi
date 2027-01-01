//! Keep only the chart labels and counts that the node exposes.
use crate::node::Value;
use litchi_odf_common::chart::{self, Element, Kind, axis::Dimension, legend::Position};

#[derive(Default)]
pub(super) struct Summary {
    class: Option<String>,
    title: Option<String>,
    legend: Option<&'static str>,
    category: Option<String>,
    axis: Option<String>,
    series: Option<i64>,
}

fn title(element: &Element) -> Option<String> {
    element
        .children_of_kind(Kind::Title)
        .next()
        .map(Element::all_text)
}

impl Summary {
    pub(super) fn read(
        xml: &str,
        limits: litchi_odf_common::XmlStreamLimits,
    ) -> crate::Result<Self> {
        let (root, swapped) = chart::reader::read_with_orientation(xml, limits)?;
        let mut summary = Self {
            class: root.chart_class().ok().and_then(|class| {
                if class.kind() == chart::ChartClassKind::Bar {
                    return Some(if swapped? { "bar" } else { "column" }.to_owned());
                }
                let lexical = class.lexical();
                Some(
                    match lexical.rsplit(':').next().unwrap_or(lexical) {
                        "circle" => "pie",
                        "ring" => "doughnut",
                        other => other,
                    }
                    .to_owned(),
                )
            }),
            title: title(&root),
            legend: match root.legend().map(|l| l.position()) {
                None => Some("none"),
                Some(Ok(Position::End)) => Some("right"),
                Some(Ok(Position::Start)) => Some("left"),
                Some(Ok(Position::Bottom)) => Some("bottom"),
                Some(Ok(Position::Top)) => Some("top"),
                Some(Ok(Position::TopEnd)) => Some("topRight"),
                _ => None,
            },
            ..Self::default()
        };
        if let Some(plot) = root.plot_area() {
            summary.series = i64::try_from(plot.series().count()).ok();
            for axis in plot.axes() {
                match axis.dimension() {
                    Ok(Dimension::X) if summary.category.is_none() => {
                        summary.category = title(axis.element())
                    },
                    Ok(Dimension::Y) if summary.axis.is_none() => {
                        summary.axis = title(axis.element())
                    },
                    _ => {},
                }
            }
        }
        Ok(summary)
    }

    pub(super) fn value(&self, i: usize) -> Option<Value<'_>> {
        Some(match i {
            3 => Value::Text(self.class.as_deref()?.into()),
            4 => Value::Text(self.title.as_deref()?.into()),
            5 => Value::Text(self.legend?.into()),
            6 => Value::Text(self.category.as_deref()?.into()),
            7 => Value::Text(self.axis.as_deref()?.into()),
            8 => Value::Int(self.series?),
            _ => return None,
        })
    }
}
