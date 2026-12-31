//! Warnings for omitted workbook charts and worksheet drawings.
use super::{Code, Error, Node, Out};

/// Keep positions from the original drawing, including gaps left by
/// frames that cannot be replayed. Chart names need not be unique.
#[cfg(any(feature = "xlsb", feature = "xlsx"))]
struct Group {
    sheet: usize,
    total: usize,
    commands: Vec<(usize, crate::Props<'static>)>,
}

#[cfg(any(feature = "xlsb", feature = "xlsx"))]
#[derive(Default)]
pub(super) struct Charts {
    groups: Vec<Group>,
    markup: usize,
    #[cfg(feature = "xlsx")]
    ordinary: usize,
    #[cfg(feature = "xlsx")]
    pub(super) modes: Option<super::trial::Modes>,
}

#[cfg(any(feature = "xlsb", feature = "xlsx"))]
impl Charts {
    fn collect(&mut self, sheet: usize, visit: &mut Visit<'_>) -> crate::Result<bool> {
        let mut commands = Vec::new();
        let before = self.markup;
        let total = visit(&mut self.markup, &mut |i, props| commands.push((i, props)))?;
        if total > 0 && before == 0 && self.markup == 0 && commands.is_empty() {
            // Only ordinary frames on a worksheet where none can be emitted.
            return Ok(true);
        }
        self.groups.push(Group {
            sheet,
            total,
            commands,
        });
        Ok(false)
    }

    #[cfg(feature = "xlsx")]
    pub(super) fn has_commands(&self) -> bool {
        self.groups.iter().any(|group| !group.commands.is_empty())
    }

    /// Charts follow all cell assignments. A failed trial can only
    /// shorten the sequence of charts, never the workbook they belong to.
    pub(super) fn emit(mut self, out: &mut Out, reserved: usize) {
        if self.groups.is_empty() {
            return;
        }
        let base = out.items.len();
        let limit = crate::transaction::SemanticLimits::default()
            .max_operations()
            .saturating_sub(reserved);
        self.append(out, limit);
        #[cfg(feature = "xlsx")]
        if out.format == super::FileFormat::Xlsx && out.items.len() > base {
            let all_fit = self.groups.iter().map(|g| g.commands.len()).sum::<usize>()
                == out.items.len() - base;
            if self.ordinary == 0 || self.markup == 0 {
                self.extend(out, base);
            } else if !all_fit
                || self.markup + self.ordinary > litchi_xlsx::chart::MAX_MARKUP
                || !super::xlsx::history_fits(&out.items)
            {
                // Restore the original ChartEx plan before trimming its prefix.
                let mut appended = out.items.drain(base..);
                for group in &mut self.groups {
                    group.commands.retain_mut(|(_, props)| {
                        // Reaching the operation limit left the remaining props in place.
                        if let Some(item) = appended.next() {
                            *props = item.props.unwrap_or_default();
                        }
                        !props.iter().any(|(k, _)| {
                            crate::format::chart::layout::is_layout_key(k.as_str())
                                || matches!(k.as_str(), "referenceline" | "colorrule")
                                || k.as_str().starts_with("point")
                                || k.as_str().ends_with(".marker")
                        })
                    });
                }
                drop(appended);
                self.append(out, limit);
                self.extend(out, base);
            }
        }
        let mut room = out.items.len() - base;
        for Group {
            sheet,
            total,
            commands,
        } in self.groups
        {
            let kept = room.min(commands.len());
            room -= kept;
            if kept < total {
                let first = commands[..kept]
                    .iter()
                    .enumerate()
                    .take_while(|(i, entry)| entry.0 == i + 1)
                    .count()
                    + 1;
                let count = total - kept;
                out.warnings.push(Error::new(Code::UnsupportedElement,
                    format!("dump skipped charts on /sheet[{sheet}] ({count}, first at /sheet[{sheet}]/chart[{first}])")));
            }
        }
    }

    fn append(&mut self, out: &mut Out, limit: usize) {
        for group in &mut self.groups {
            let parent = format!("/sheet[{}]", group.sheet);
            for (_, props) in &mut group.commands {
                if out.items.len() >= limit {
                    return;
                }
                out.add(&parent, crate::ElementKind::Chart, std::mem::take(props));
            }
        }
    }

    #[cfg(feature = "xlsx")]
    fn extend(&self, out: &mut Out, base: usize) {
        let keep = out.items.len() - base;
        if keep == 0
            || out.items.len() <= crate::transaction::SemanticLimits::default().max_operations()
                && super::xlsx::history_fits(&out.items)
        {
            return;
        }
        let modes = self.modes.unwrap_or(super::trial::Modes::Both);
        Self::try_prefix(out, base, &mut |plan| {
            (self.modes.is_none()
                && plan.items.len() < base + keep
                && super::xlsx::history_fits(&plan.items))
                || modes.accepts(plan.format, &plan.items)
        });
    }

    #[cfg(feature = "xlsx")]
    fn try_prefix(out: &mut Out, base: usize, accepts: &mut dyn FnMut(&Out) -> bool) {
        let mut keep = out.items.len() - base;
        for attempt in 0..4 {
            if keep == 0 || accepts(out) {
                break;
            }
            keep = if attempt == 3 { 0 } else { keep / 2 };
            out.items.truncate(base + keep);
        }
    }
}

/// XLSX image links suffice for a warning even when a drawing is damaged.
/// Only open chart parts of families that the dump can replay.
pub(super) fn warn_skipped(out: &mut Out, sheet: &Node<'_>, index: usize) {
    match sheet {
        #[cfg(feature = "ods")]
        Node::Ods(node) => {
            if node.dump_omits_charts().unwrap_or(false) {
                omitted_charts(out, index);
            }
        },
        #[cfg(feature = "xlsx")]
        Node::Xlsx(node) => {
            if out.xlsx_core {
                return;
            }
            let links = node.dump_drawing_links();
            let (pictures, objects, attachments) =
                out.xlsx_drawings
                    .collect(node, index, links, &mut out.warnings);
            if attachments != Some(0) {
                let message = match attachments {
                    Some(1) => format!("dump skipped 1 embedded object on /sheet[{index}]"),
                    Some(n) => format!("dump skipped {n} embedded objects on /sheet[{index}]"),
                    None => format!("dump could not read the embedded objects on /sheet[{index}]"),
                };
                out.warnings
                    .push(Error::new(Code::UnsupportedElement, message));
            }
            warn_objects(out, index, pictures, objects);
            if !links.charts {
                return;
            }
            let mut ordinary = out.charts.ordinary;
            if out
                .charts
                .collect(index, &mut |spent, visit| {
                    node.dump_charts(spent, &mut ordinary, visit)
                })
                .unwrap_or(true)
            {
                omitted_charts(out, index);
            }
            out.charts.ordinary = ordinary;
        },
        #[cfg(feature = "xlsb")]
        Node::Xlsb(node) => {
            let links = node.dump_drawing_links();
            warn_objects(
                out,
                index,
                links.images,
                links.present && !links.charts && !links.images,
            );
            if !links.charts {
                return;
            }
            if out
                .charts
                .collect(index, &mut |spent, visit| node.dump_charts(spent, visit))
                .unwrap_or(true)
            {
                omitted_charts(out, index);
            }
        },
        _ => {},
    }
}

fn omitted_charts(out: &mut Out, index: usize) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped charts on /sheet[{index}]"),
    ));
}

#[cfg(any(feature = "xlsb", feature = "xlsx"))]
type Visit<'a> = dyn FnMut(&mut usize, &mut dyn FnMut(usize, crate::Props<'static>)) -> crate::Result<usize>
    + 'a;

#[cfg(any(feature = "xlsb", feature = "xlsx"))]
fn warn_objects(out: &mut Out, index: usize, images: bool, drawing: bool) {
    if images {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped pictures on /sheet[{index}]"),
        ));
    }
    if drawing {
        let what = if out.format == litchi_core::FileFormat::Xlsx {
            "shapes"
        } else {
            "the drawing"
        };
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped {what} on /sheet[{index}]"),
        ));
    }
}

#[cfg(all(test, feature = "xlsb"))]
#[test]
fn a_full_binary_workbook_has_no_room_for_charts() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsb);
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    out.items
        .resize_with(limit, || crate::BatchItem::new("set"));
    let mut charts = Charts::default();
    charts.groups.push(Group {
        sheet: 2,
        total: 1,
        commands: vec![(
            1,
            crate::Props::new().with(crate::Key::wire("name"), "Same"),
        )],
    });
    charts.emit(&mut out, 0);
    assert_eq!(out.items.len(), limit);
    assert!(out.warnings[0].message().contains("/sheet[2]/chart[1]"));
}

#[cfg(all(test, feature = "xlsx"))]
#[test]
fn charts_cannot_displace_validations() {
    use crate::{ElementKind, Props};
    for (charts, room, kept, attempts) in [(1, 0, 0, 1), (8, 3, 2, 3), (16, 0, 0, 4)] {
        let mut out = Out::new(litchi_core::FileFormat::Xlsx);
        for cell in ["D1", "D2", "D3"] {
            out.add(
                "/sheet[1]",
                ElementKind::DataValidation,
                Props::from_wire([("ref", cell), ("type", "whole")]),
            );
        }
        let required = out.items.clone();
        let limit = required.len() + room;
        for _ in 0..charts {
            out.add(
                "/sheet[1]",
                ElementKind::Chart,
                Props::from_wire([("chartType", "funnel"), ("data", "A:3,2,1")]),
            );
        }
        let mut tried = 0;
        Charts::try_prefix(&mut out, required.len(), &mut |plan| {
            tried += 1;
            assert!(plan.items.starts_with(&required));
            plan.items.len() <= limit
        });
        assert_eq!(tried, attempts);
        assert!(out.items.starts_with(&required));
        assert_eq!(out.items.len(), required.len() + kept);
    }
}

#[cfg(all(test, feature = "xlsx"))]
#[test]
fn layouts_leave_room_for_existing_chart_commands() {
    use crate::{Key, Props};
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    for (ordinary, reserved) in [(1, limit - 1), (litchi_xlsx::chart::MAX_MARKUP, 0)] {
        let mut out = Out::new(litchi_core::FileFormat::Xlsx);
        let mut charts = Charts {
            markup: 1,
            ordinary,
            ..Default::default()
        };
        charts.groups.push(Group {
            sheet: 1,
            total: 2,
            commands: vec![
                (
                    1,
                    Props::from_wire([("data", "A:1,2"), ("title", "Sales"), ("title.x", "0.2")]),
                ),
                (
                    2,
                    Props::from_wire([("chartType", "funnel"), ("data", "B:3,2,1")]),
                ),
            ],
        });
        charts.emit(&mut out, reserved);
        assert_eq!(out.items.len(), 1);
        assert_eq!(
            out.items[0]
                .props
                .as_ref()
                .unwrap()
                .get(Key::wire("data"))
                .unwrap()
                .as_text(),
            Some("B:3,2,1")
        );
        assert!(out.warnings[0].message().contains("/sheet[1]/chart[1]"));
    }
}

#[cfg(all(test, feature = "xlsx"))]
#[test]
fn a_shortened_series_list_does_not_retry_the_workbook() {
    use super::trial;
    use crate::{ElementKind, Key, Props};
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    let chart = Props::from_wire([
        ("chartType", "boxWhisker"),
        ("series1.name", "A"),
        ("series1.values", "1,2,3"),
        ("series2.name", "B"),
        ("series2.values", "7,8,9"),
    ]);
    out.add("/sheet[1]", ElementKind::Chart, chart.clone());
    out.add(
        "/sheet[1]",
        ElementKind::Chart,
        chart.with(Key::wire("unknown"), "x".repeat(3 << 20)),
    );
    trial::REPLAYS.set(0);
    Charts::default().extend(&mut out, 0);
    assert_eq!(out.items.len(), 1);
    assert_eq!(trial::REPLAYS.get(), 1);
    assert!(trial::accepts(out.format, &out.items));
}

#[cfg(all(test, feature = "xlsx"))]
#[test]
fn a_reference_line_beside_formatted_cells_needs_no_trial() {
    use super::trial;
    use crate::{Key, Props};
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=100 {
        for col in 'A'..='P' {
            out.set(
                &format!("/sheet[1]/{col}{row}"),
                Props::new()
                    .with(Key::wire("font.bold"), true)
                    .with(Key::wire("value"), row),
            );
        }
    }
    let mut charts = Charts {
        ordinary: 1,
        ..Default::default()
    };
    charts.groups.push(Group {
        sheet: 1,
        total: 1,
        commands: vec![(
            1,
            Props::from_wire([
                ("series1.name", "A"),
                ("series1.values", "1,2,3"),
                ("referenceline", "2:FF0000:Target:dash"),
            ]),
        )],
    });
    trial::REPLAYS.set(0);
    charts.emit(&mut out, 0);
    assert_eq!(out.items.len(), 1601);
    assert_eq!(trial::REPLAYS.get(), 0);
}
