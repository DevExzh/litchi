//! A chart depends on its final paragraph or slide. Append charts after
//! the body, story imports and drawing edits, so omitting any suffix cannot
//! change an address or reduce the room available to those edits.
use super::{Code, ElementKind, Error, FileFormat, Out, trial};
use crate::format::chart::dump::Embedded;

#[derive(Default)]
pub(super) struct Charts {
    pending: Vec<(String, Embedded)>,
    #[cfg(feature = "docx")]
    pub(super) unseen: Vec<(usize, &'static str, usize)>,
    #[cfg(feature = "docx")]
    block: usize,
}

impl Charts {
    pub(super) fn record(&mut self, parent: &str, chart: Embedded) {
        self.pending.push((parent.to_owned(), chart));
    }
}

#[cfg(feature = "docx")]
pub(super) fn paragraph(out: &mut Out, node: &super::Node<'_>, path: &str) {
    if out.embedded.block < out.embedded.unseen.len()
        && let Some(p) = node.as_docx()
    {
        p.dump_charts(&mut |chart, moved, unit, ordinal| {
            if moved {
                let message = format!("dump moved the chart to the end of {path}");
                out.warnings
                    .push(Error::new(Code::UnsupportedProperty, message));
            }
            // The source block identifies the warning even when a
            // preceding block travelled in the final story import.
            let charts = &mut out.embedded;
            while let Some((left, name, index)) = charts.unseen.get_mut(charts.block) {
                if *name == unit && *index == ordinal {
                    *left = left.saturating_sub(1);
                    charts.block += usize::from(*left == 0);
                    break;
                }
                charts.block += 1;
            }
            // Story imports restore the original positions of the
            // paragraphs they carry before the charts are added.
            if out.docx_stories.is_some() {
                out.embedded
                    .record(&node.positional_path().to_string(), chart);
            } else {
                out.embedded.record(path, chart);
            }
        });
    }
}

pub(super) fn finish(out: &mut Out) {
    let charts = std::mem::take(&mut out.embedded);
    #[cfg(feature = "docx")]
    if let Some(&(_, unit, index)) = charts.unseen.iter().find(|c| c.0 != 0) {
        let count: usize = charts.unseen.iter().map(|c| c.0).sum();
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped {count} of the DOCX charts, starting at /body/{unit}[{index}]"),
        ));
    }
    if charts.pending.is_empty() {
        return;
    }
    #[cfg(feature = "docx")]
    if out.format == FileFormat::Docx && out.docx_prefix_full {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump skipped charts because the document already exceeds the replay history limit",
        ));
        return;
    }
    let start = out.items.len();
    let mut ranks = vec![0; start];
    let mut extra = 0usize;
    let mut large = false;
    for (i, (path, chart)) in charts.pending.into_iter().enumerate() {
        if let Some(omitted) = chart.omitted {
            let message = format!(
                "dump uses cached chart data at {path} and omits source links, custom styles and unrecognized chart markup{omitted}"
            );
            out.warnings
                .push(Error::new(Code::UnsupportedProperty, message));
        }
        // The host estimate counts the growing parent part. Add the new
        // chart and embedded sheet, style parts, relationships, repeated
        // content types and the frame carried by later parent snapshots.
        extra = extra.saturating_add(128 * 1024 + 8 * chart.bytes + 1024 * i);
        large |= chart.bytes > 512 * 1024;
        out.add(&path, ElementKind::Chart, chart.props);
        ranks.push((i + 1) as u32);
    }
    let near: trial::Uncertain = match out.format {
        _ if large => true.into(),
        #[cfg(feature = "docx")]
        FileFormat::Docx => super::docx::tail_near(&out.items, start, extra),
        #[cfg(feature = "pptx")]
        FileFormat::Pptx => {
            super::presentation::near(&out.items, extra, out.items.len() - start).into()
        },
        _ => return,
    };
    let total = out.items.len();
    trial::settle(
        out.format,
        &mut out.items,
        &mut ranks,
        near,
        &|items, _| items.count(),
        &mut |_, _, _| {},
    );
    if out.items.len() < total {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!(
                "dump skipped {} charts to stay within replay limits",
                total - out.items.len()
            ),
        ));
    }
}

#[cfg(all(test, feature = "pptx"))]
#[test]
fn chart_budget_counts_slide_parts_not_text_commands() {
    use crate::Props;
    let mut out = Out::new(FileFormat::Pptx);
    out.add(
        "/",
        ElementKind::Slide,
        Props::from_wire([("layout", "Blank")]),
    );
    for _ in 0..700 {
        out.add(
            "/slide[1]",
            ElementKind::Shape,
            Props::from_wire([("text", "Sales"), ("width", "2cm"), ("height", "1cm")]),
        );
    }
    out.embedded.record(
        "/slide[1]",
        Embedded {
            props: Props::from_wire([("data", "A:1,2")]),
            omitted: None,
            bytes: 4_000,
        },
    );
    trial::REPLAYS.set(0);
    finish(&mut out);
    assert_eq!(trial::REPLAYS.get(), 0);
    assert_eq!(out.items.last().unwrap().kind.as_deref(), Some("chart"));
}
