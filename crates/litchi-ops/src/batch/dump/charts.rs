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
}

#[cfg(any(feature = "xlsb", feature = "xlsx"))]
impl Charts {
    fn collect(&mut self, sheet: usize, visit: &mut Visit<'_>) -> crate::Result<bool> {
        let mut commands = Vec::new();
        let before = self.markup;
        let total = visit(&mut self.markup, &mut |i, props| commands.push((i, props)))?;
        if total > 0 && before == 0 && self.markup == 0 {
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
        for group in &mut self.groups {
            let parent = format!("/sheet[{}]", group.sheet);
            for (_, props) in &mut group.commands {
                if out.items.len() >= limit {
                    break;
                }
                out.add(&parent, crate::ElementKind::Chart, std::mem::take(props));
            }
        }
        #[cfg(feature = "xlsx")]
        if out.format == super::FileFormat::Xlsx {
            Self::extend(out, base);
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

    #[cfg(feature = "xlsx")]
    fn extend(out: &mut Out, base: usize) {
        let mut keep = out.items.len() - base;
        if keep == 0
            || out.items.len() <= crate::transaction::SemanticLimits::default().max_operations()
                && super::xlsx::history_fits(&out.items)
        {
            return;
        }
        for attempt in 0..4 {
            if keep == 0 || super::trial::accepts(out.format, &out.items) {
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
            if links.present {
                let (pictures, objects) = out.xlsx_drawings.collect(node, index, links.images);
                warn_objects(out, index, pictures, objects);
            }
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
