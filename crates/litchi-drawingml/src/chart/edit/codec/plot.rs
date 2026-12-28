//! Classic chart plot settings. Only direct children of compatible groups change.

use super::{NamespaceKind::Chart as C, apply_ranges, element, order::Patch};
use crate::chart::edit::formatting::{Color, Fill, PlotChange};
use crate::{Error, Result};

impl Patch {
    pub(super) fn plot_change(&mut self, plot: usize, change: PlotChange) -> Result<()> {
        use PlotChange as P;
        let flag = |v| if v { "1" } else { "0" };
        let targets: &[&[u8]] = match change {
            P::Blanks(v) => return self.val(self.doc.chart()?, "dispBlanksAs", v.xml_value()),
            P::VisibleOnly(v) => return self.val(self.doc.chart()?, "plotVisOnly", flag(v)),
            P::DataTable(false) => return self.remove(plot, "dTable"),
            P::DataTable(true) => {
                let prefix = self.doc.prefix(plot);
                let mut body = String::new();
                for name in [
                    "showHorzBorder",
                    "showVertBorder",
                    "showOutline",
                    "showKeys",
                ] {
                    body.push_str(&element(&prefix, name, r#" val="1""#, ""));
                }
                self.child_with_body(plot, "dTable", &body)?;
                return Ok(());
            },
            P::GapDepth(501..) | P::UpDownBars(Some(Some((501.., _, _)))) => {
                return Err(Error::Invalid("chart gap must be in 0 to 500".into()));
            },
            P::DropLines(_) => &[
                b"areaChart",
                b"area3DChart",
                b"lineChart",
                b"line3DChart",
                b"stockChart",
            ],
            P::HighLowLines(_) | P::UpDownBars(_) => &[b"lineChart", b"stockChart"],
            P::SeriesLines(_) => &[b"barChart", b"ofPieChart"],
            P::LeaderLines(_) => &[b"pieChart", b"pie3DChart", b"ofPieChart", b"doughnutChart"],
            P::GapDepth(_) => &[b"bar3DChart", b"line3DChart", b"area3DChart"],
            P::Shape(_) => &[b"bar3DChart"],
            P::BubbleScale(_) | P::ShowNegative(_) | P::Size(_) => &[b"bubbleChart"],
        };
        let groups: Vec<_> = self
            .doc
            .direct(plot)
            .filter(|&i| {
                let n = self.doc.node(i);
                targets.contains(&n.local.as_slice()) && self.doc.matches_namespace(n, C)
            })
            .collect();
        if groups.is_empty() {
            return Err(Error::Invalid(
                "no compatible chart group for this plot setting".into(),
            ));
        }
        for group in groups.into_iter().rev() {
            match change {
                P::DropLines(line) | P::HighLowLines(line) => {
                    let name = if matches!(change, P::DropLines(_)) {
                        "dropLines"
                    } else {
                        "hiLowLines"
                    };
                    let Some(style) = line else {
                        self.remove(group, name)?;
                        continue;
                    };
                    let i = self.child(group, name)?;
                    if let Some(b) = style {
                        self.drawing()?;
                        let sp = self.child(i, "spPr")?;
                        self.line(sp, Fill::Solid(b.color), Some(b.width), b.dash)?;
                    }
                },
                P::UpDownBars(None) => self.remove(group, "upDownBars")?,
                P::UpDownBars(Some(style)) => {
                    let bars = self.child(group, "upDownBars")?;
                    if let Some((gap, up, down)) = style {
                        self.drawing()?;
                        self.val(bars, "gapWidth", &gap.to_string())?;
                        for (name, color) in [("upBars", up), ("downBars", down)] {
                            let bar = self.child(bars, name)?;
                            let sp = self.child(bar, "spPr")?;
                            self.fill(sp, &Fill::Solid(Color::Rgb(color)))?;
                        }
                    }
                },
                P::SeriesLines(v) => {
                    let lines = self.doc.children(group, b"serLines", C);
                    if !v && !lines.is_empty() {
                        let ranges = lines
                            .into_iter()
                            .map(|i| {
                                let node = self.doc.node(i);
                                (node.start..node.end, String::new())
                            })
                            .collect();
                        self.replace(apply_ranges(&self.xml, ranges)?)?;
                    } else if v && lines.is_empty() {
                        self.child(group, "serLines")?;
                    }
                },
                P::LeaderLines(v) => self.group_and_series(group, "showLeaderLines", flag(v))?,
                P::GapDepth(v) => self.val(group, "gapDepth", &v.to_string())?,
                P::Shape(v) => self.group_and_series(group, "shape", v.xml_value())?,
                P::BubbleScale(v) => self.val(group, "bubbleScale", &v.get().to_string())?,
                P::ShowNegative(v) => self.val(group, "showNegBubbles", flag(v))?,
                P::Size(v) => self.val(group, "sizeRepresents", v.xml_value())?,
                _ => unreachable!("chart and plot area settings handled above"),
            }
        }
        Ok(())
    }

    // Series override their group. Collect the replacements against one
    // index so an insertion cannot shift the remaining series.
    fn group_and_series(&mut self, group: usize, name: &str, value: &str) -> Result<()> {
        let update = self.update();
        let mut edits = Vec::new();
        let series = self.doc.direct(group).filter(|&i| {
            let node = self.doc.node(i);
            node.local == b"ser" && self.doc.matches_namespace(node, C)
        });
        for parent in std::iter::once(group).chain(series) {
            let target = if name == "showLeaderLines" {
                let Some(labels) = update.find(parent, "dLbls", C) else {
                    continue;
                };
                if update.find(labels, "delete", C).is_some() {
                    continue;
                }
                labels
            } else {
                parent
            };
            if let Some(i) = update.find(target, name, C) {
                let patch = update.attribute(i, "val", value, true)?;
                if patch.0.end != 0 {
                    edits.push(patch);
                }
            } else if (name == "shape" && parent == group && value != "box")
                || name == "showLeaderLines"
            {
                let leaf = update.leaf(
                    &self.doc.prefix(target),
                    name,
                    &format!(r#" val="{value}""#),
                );
                edits.push(update.insert_ordered(target, name, C, leaf)?);
            }
        }
        if !edits.is_empty() {
            self.replace(apply_ranges(&self.xml, edits)?)?;
        }
        Ok(())
    }
}

pub(in crate::chart::edit) fn group_style(
    xml: &[u8],
    gap: Option<u32>,
    labels: Option<crate::chart::authoring::Labels>,
    vary: Option<bool>,
) -> Result<Vec<u8>> {
    if gap.is_some_and(|n| n > 500) {
        return Err(Error::Invalid("chart gap must be in 0 to 500".into()));
    }
    let mut p = Patch {
        doc: super::Document::parse(xml)?,
        xml: xml.to_vec(),
        worksheet: false,
    };
    let plot = p.doc.plot_area()?;
    let groups: Vec<_> = p
        .doc
        .direct(plot)
        .filter(|&g| {
            let node = p.doc.node(g);
            p.doc.matches_namespace(node, C) && node.local.ends_with(b"Chart")
        })
        .collect();
    for group in groups.into_iter().rev() {
        if let Some(gap) = gap
            && matches!(
                p.doc.node(group).local.as_slice(),
                b"barChart" | b"bar3DChart"
            )
        {
            p.val(group, "gapWidth", &gap.to_string())?;
        }
        if let Some(vary) = vary {
            p.val(group, "varyColors", if vary { "1" } else { "0" })?;
        }
        if let Some(labels) = labels {
            let group_labels = p.child(group, "dLbls")?;
            let mut targets = Vec::new();
            for i in p.doc.direct(group) {
                let node = p.doc.node(i);
                if i == group_labels {
                    targets.push(i);
                } else if node.local == b"ser"
                    && p.doc.matches_namespace(node, C)
                    && let Some(id) = p.doc.child(i, b"dLbls", C)?
                {
                    targets.push(id);
                }
            }
            // Work backwards because inserting a leaf shifts later siblings.
            for id in targets.into_iter().rev() {
                if !(labels.value || labels.category || labels.series || labels.percent)
                    && p.doc.child(id, b"delete", C)?.is_some()
                {
                    // An explicit deletion must not turn into an empty label container.
                    p.val(id, "delete", "1")?;
                    continue;
                }
                p.remove(id, "delete")?;
                if let Some(pos) = labels.position {
                    p.val(id, "dLblPos", pos.xml_value())?;
                }
                for (name, on) in [
                    ("showVal", labels.value),
                    ("showCatName", labels.category),
                    ("showSerName", labels.series),
                    ("showPercent", labels.percent),
                ] {
                    p.val(id, name, if on { "1" } else { "0" })?;
                }
            }
        }
    }
    Ok(p.xml)
}
