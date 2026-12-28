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
    pub(super) fn emit(mut self, out: &mut Out) {
        let base = out.items.len();
        for group in &mut self.groups {
            let parent = format!("/sheet[{}]", group.sheet);
            for (_, props) in &mut group.commands {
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
        let mut keep = (out.items.len() - base).min(
            crate::transaction::SemanticLimits::default()
                .max_operations()
                .saturating_sub(base),
        );
        out.items.truncate(base + keep);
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
            let links = node.dump_drawing_links();
            warn_objects(out, index, links.images, links.present && !links.charts);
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
            warn_objects(out, index, links.images, links.present && !links.charts);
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
    } else if drawing {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            format!("dump skipped the drawing on /sheet[{index}]"),
        ));
    }
}
