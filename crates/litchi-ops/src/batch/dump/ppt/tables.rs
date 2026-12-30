//! Restore plain tables first so an optional merge never displaces them.
use super::{
    ElementKind, FileFormat, History, Loss, Losses, Out, Props, SemanticLimits, push, shown,
};
use crate::batch::dump::trial;
use crate::format::ppt::{node::length, write::add_table::fits};
use litchi_ppt::shapes::shape_enum::TableShape;

#[derive(Default)]
pub(super) struct Tables {
    plain: Vec<Grid>,
    merged: Vec<Grid>,
    numbers: Vec<usize>,
}

struct Grid {
    slide: usize,
    props: Props<'static>,
    extra: usize,
    merges: Vec<[usize; 4]>,
}

impl Tables {
    // Only plain grids participate in picture placement. Merged grids
    // come after pictures so neither competes with an existing command.
    pub(super) fn collect(
        &mut self,
        slide: usize,
        table: &TableShape,
        losses: &mut Losses,
    ) -> bool {
        let Some(grid) = grid(slide, table) else {
            losses.add(Loss::Shapes);
            return false;
        };
        losses.add(Loss::Tables);
        if grid.merges.is_empty() {
            self.plain.push(grid);
            true
        } else {
            self.merged.push(grid);
            false
        }
    }

    // Structural edits cannot run on a slide with connector rules.
    pub(super) fn connected(&mut self, slide: usize, losses: &mut Losses) {
        let first = self.merged.partition_point(|grid| grid.slide < slide);
        for grid in self.merged[first..]
            .iter_mut()
            .take_while(|grid| grid.slide == slide)
        {
            grid.merges.clear();
            losses.add(Loss::Merges);
        }
    }

    pub(super) fn write_plain(
        &mut self,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
    ) -> bool {
        self.numbers
            .resize(self.merged.last().map_or(0, |g| g.slide), 0);
        let plain = std::mem::take(&mut self.plain);
        let planned = plain.len();
        let start = out.items.len();
        self.write(plain, out, history, losses);
        if out.items.len() - start != planned {
            // A cut can change the ordinal of every later table on the slide.
            self.merged.clear();
            return false;
        }
        true
    }

    pub(super) fn has_merged(&self) -> bool {
        !self.merged.is_empty()
    }

    pub(super) fn write_merged(
        mut self,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
    ) {
        if let Some(item) = out.items.last()
            && item.path.as_deref() == Some("/metadata")
            && let Some(props) = &item.props
        {
            // A property set adds two streams with UTF-16 strings, property
            // directories and sector padding. Charge the added bytes to
            // the document so each following revision includes them.
            let mut bytes = 8192;
            for (key, value) in props.iter() {
                let text = match value {
                    crate::PropValue::List(items) => items.iter().map(|s| s.len() + 4).sum(),
                    _ => value.as_text().map_or(0, str::len),
                };
                bytes += 256 + 4 * (key.as_str().len() + text);
            }
            if !history.revision(&[], 0, Some(bytes)) {
                losses.add(Loss::Shapes);
                return;
            }
        }
        let merged = std::mem::take(&mut self.merged);
        self.write(merged, out, history, losses);
    }

    fn write(
        &mut self,
        grids: Vec<Grid>,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
    ) {
        if grids.is_empty() {
            return;
        }
        let required = out.items.len();
        let mut weights = vec![history.retained()];
        for Grid {
            slide,
            props,
            extra,
            merges,
        } in grids
        {
            if !history.revision(&[slide], extra, Some(64 + extra / 1024)) {
                losses.add(Loss::Shapes);
                continue;
            }
            weights.push(history.retained());
            out.add(&format!("/slide[{slide}]"), ElementKind::Table, props);
            let Some(number) = self.numbers.get_mut(slide - 1) else {
                continue;
            };
            *number += 1;
            for [r, c, w, h] in merges {
                if !history.revision(&[slide], 0, Some(0)) {
                    losses.add(Loss::Merges);
                    break;
                }
                let mut span = Props::new();
                push(&mut span, "rowspan", h.to_string().into());
                push(&mut span, "colspan", w.to_string().into());
                out.set(
                    &format!("/slide[{slide}]/table[{number}]/tr[{r}]/tc[{c}]"),
                    span,
                );
                weights.push(history.retained());
            }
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
            &mut |_, _, item| {
                losses.add(if item.path.is_some() {
                    Loss::Merges
                } else {
                    Loss::Shapes
                })
            },
        );
    }
}

fn grid(slide: usize, table: &TableShape) -> Option<Grid> {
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
    let mut merges = Vec::new();
    let mut covered = Vec::new();
    let mut data = String::new();
    for row in 0..table.rows() {
        for col in 0..table.columns() {
            let i = row * table.columns() + col;
            if covered.get(i) == Some(&true) {
                if table.cell_shape_id(row, col).is_some() {
                    return None;
                }
            } else {
                let (w, h) = table.cell_span(row, col)?;
                if (w, h) != (1, 1) {
                    if cells > 1023 {
                        return None;
                    }
                    covered.resize(cells, false);
                    for r in row..row + h {
                        for c in col..col + w {
                            if std::mem::replace(&mut covered[r * table.columns() + c], true) {
                                return None;
                            }
                        }
                    }
                    merges.push([row + 1, col + 1, w, h]);
                }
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
    Some(Grid {
        slide,
        props,
        extra,
        merges,
    })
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

#[test]
fn separated_merges_restore_after_plain_tables_without_a_trial() {
    use crate::{Key, NewNode, props};
    let slide = NewNode::wire("slide").prop(Key::wire("text"), "Body\n".repeat(700) + "End");
    let mut source = crate::create(FileFormat::Ppt)
        .unwrap()
        .add("/", slide)
        .unwrap()
        .file;
    let src = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/equations/x-squared.png"
    );
    source = source
        .add(
            "/slide[1]",
            NewNode::wire("picture").prop(Key::wire("src"), src),
        )
        .unwrap()
        .file;
    for data in ["top,,c;d,e,f;g,bottom,", "plain"] {
        let table = NewNode::wire("table").prop(Key::wire("data"), data);
        source = source.add("/slide[1]", table).unwrap().file;
    }
    for path in [
        "/slide[1]/table[1]/tr[1]/tc[1]",
        "/slide[1]/table[1]/tr[3]/tc[2]",
    ] {
        source = source
            .set(path, props! {Key::wire("colspan") => 2})
            .unwrap();
    }
    source = source
        .set(
            "/",
            props! { Key::wire("title") => "Stock", Key::wire("print.what") => "notes" },
        )
        .unwrap();
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    let stack = dump
        .items()
        .iter()
        .filter_map(|item| item.kind.as_deref())
        .filter(|kind| matches!(*kind, "table" | "picture"))
        .collect::<Vec<_>>();
    assert_eq!(stack, ["table", "picture", "table"]);
    let picture_order = |file: &crate::File| {
        let picture = file.get("/slide[1]/picture[1]").unwrap();
        picture
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "zorder")
            .unwrap()
            .to_string()
    };
    for mode in [crate::BatchMode::Atomic, crate::BatchMode::BestEffort] {
        let saved = crate::create(FileFormat::Ppt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(picture_order(saved.file()), picture_order(&source));
        let root = saved.file().get("/").unwrap();
        assert_eq!(
            root.view()
                .format()
                .unwrap()
                .find(|p| p.key() == "print.what")
                .unwrap()
                .to_string(),
            "notes"
        );
        let metadata = saved.file().get("/metadata").unwrap();
        assert_eq!(
            metadata
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "title")
                .unwrap()
                .to_string(),
            "Stock"
        );
        for path in [
            "/slide[1]/table[2]/tr[1]/tc[1]",
            "/slide[1]/table[2]/tr[3]/tc[2]",
        ] {
            let cell = saved.file().get(path).unwrap();
            let mut values = cell.view().format().unwrap();
            assert_eq!(
                values.find(|p| p.key() == "colspan").unwrap().to_string(),
                "2"
            );
        }
    }
}

#[test]
fn a_free_connector_does_not_block_merged_cell_replay() {
    use crate::{Key, NewNode, props};
    let deck = crate::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "A,,C;,,D;E,F,G"),
        )
        .unwrap()
        .file;
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    let merged = deck
        .set(
            cell,
            props! {Key::wire("colspan")=>2,Key::wire("rowspan")=>2},
        )
        .unwrap();
    let connector = NewNode::wire("connector")
        .prop(Key::wire("x"), "2pt")
        .prop(Key::wire("y"), "4pt")
        .prop(Key::wire("width"), "20pt")
        .prop(Key::wire("height"), "30pt");
    let deck = merged.add("/slide[1]", connector).unwrap().file;
    let dump = deck.dump().unwrap();
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.message().contains("leaves out table merges"))
    );
    for mode in [crate::BatchMode::Atomic, crate::BatchMode::BestEffort] {
        let saved = crate::create(FileFormat::Ppt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let corner = saved.file().get(cell).unwrap();
        assert_eq!(
            corner
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "rowspan")
                .unwrap()
                .to_string(),
            "2"
        );
        assert_eq!(saved.file().query("connector").unwrap().count(), 1);
    }
}
