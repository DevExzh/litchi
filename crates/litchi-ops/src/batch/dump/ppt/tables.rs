//! Plain tables are independent additions after all the original drawing
//! commands. Omitting one cannot move a path used by another command.
use super::{
    ElementKind, FileFormat, History, Loss, Losses, Out, Props, SemanticLimits, push, shown,
};
use crate::batch::dump::trial;
use crate::format::ppt::{node::length, write::add_table::fits};
use litchi_ppt::shapes::shape_enum::TableShape;

#[derive(Default)]
pub(super) struct Tables(
    Vec<(usize, Props<'static>, usize)>,
    Vec<(usize, usize, usize)>,
);

impl Tables {
    pub(super) fn collect(
        &mut self,
        slide: usize,
        table: &TableShape,
        losses: &mut Losses,
    ) -> bool {
        if let Some((props, extra)) = grid(table) {
            self.0.push((slide, props, extra));
            losses.add(Loss::Tables);
            true
        } else {
            losses.add(Loss::Shapes);
            false
        }
    }

    /// The front of the replay stack holds the newly added tables.
    /// Move them back among the collapsed groups before placing pictures.
    pub(super) fn place(&mut self, slide: usize, front: &mut [Option<usize>], count: usize) {
        let tables = front[..count].to_vec();
        let mut next = count;
        let mut dest = 0;
        for (i, table) in tables.into_iter().enumerate() {
            while next < front.len() && front[next] > table {
                front[dest] = front[next];
                dest += 1;
                next += 1;
            }
            if dest != i {
                self.1.push((slide, count - i, front.len() - dest));
            }
            front[dest] = table;
            dest += 1;
        }
    }

    pub(super) fn write(
        self,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        complete: bool,
    ) -> bool {
        if self.0.is_empty() {
            return true;
        }
        let required = out.items.len();
        let planned = self.0.len();
        let mut weights = vec![history.retained()];
        for (slide, props, extra) in self.0 {
            if !history.revision(&[slide], extra, Some(64 + extra / 1024)) {
                losses.add(Loss::Shapes);
                continue;
            }
            weights.push(history.retained());
            out.add(&format!("/slide[{slide}]"), ElementKind::Table, props);
        }
        let mut ranks = vec![0; required];
        ranks.extend(1..weights.len() as u32);
        let near = history.retained() > SemanticLimits::default().max_snapshot_bytes() / 2;
        trial::settle(
            FileFormat::Ppt,
            &mut out.items,
            &mut ranks,
            near,
            &|items, _| weights[items.count().saturating_sub(required)],
            &mut |_, _, _| losses.add(Loss::Shapes),
        );
        if out.items.len() - required != planned {
            return false;
        }
        for (slide, ordinal, z) in self.1.into_iter().rev() {
            if !complete || !super::stack(out, history, slide, "table", ordinal, z) {
                losses.add(Loss::Tables);
                return false;
            }
        }
        true
    }
}

fn grid(table: &TableShape) -> Option<(Props<'static>, usize)> {
    let cells = table.rows().checked_mul(table.columns())?;
    if cells == 0
        || cells > SemanticLimits::default().max_expanded_targets()
        || table.rows().max(table.columns()) > litchi_ppt::writer::MAX_TABLE_DIMENSION
    {
        return None;
    }
    let mut props = Props::new();
    for (key, start, count, sizes) in [
        (
            "colWidths",
            table.left(),
            table.columns(),
            table.column_widths(),
        ),
        ("rowHeights", table.top(), table.rows(), table.row_heights()),
    ] {
        let mut edge = i16::try_from(start).ok()?;
        if sizes.len() != count {
            return None;
        }
        let mut list = String::new();
        for n in sizes {
            if n <= 0 {
                return None;
            }
            edge = i16::try_from(i32::from(edge).checked_add(n)?).ok()?;
            if !list.is_empty() {
                list.push(',');
            }
            list.push_str(&shown(length(n)));
        }
        push(&mut props, key, list.into());
    }
    push(&mut props, "x", shown(length(table.left())).into());
    push(&mut props, "y", shown(length(table.top())).into());
    let mut data = String::new();
    for row in 0..table.rows() {
        for col in 0..table.columns() {
            if table.cell_span(row, col)? != (1, 1) {
                return None;
            }
            let text = table.cell(row, col)?;
            if text.contains([',', ';', '\0']) || !fits(text) {
                return None;
            }
            if col > 0 {
                data.push(',');
            } else if row > 0 {
                data.push(';');
            }
            data.push_str(text);
        }
    }
    // The group, its row heights, a rectangle and textbox per cell, and
    // the largest possible text atom for the cell contents.
    let extra = 512 + cells * 256 + data.len() * 2;
    if extra + 64 * 1024 > SemanticLimits::default().max_staged_bytes() {
        return None;
    }
    push(&mut props, "data", data.into());
    Some((props, extra))
}

#[test]
fn a_table_beside_a_long_body_needs_no_trial_replay() {
    use crate::{Key, NewNode};
    let slide = NewNode::wire("slide").prop(Key::wire("text"), "Body\n".repeat(700) + "End");
    let file = crate::create(FileFormat::Ppt)
        .unwrap()
        .add("/", slide)
        .unwrap()
        .file;
    let table = NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d");
    let source = file.add("/slide[1]", table).unwrap().file;
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("table"))
    );
}
