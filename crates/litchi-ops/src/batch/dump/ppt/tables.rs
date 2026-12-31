//! Restore plain tables first so an optional merge never displaces them.
use super::{
    ElementKind, FileFormat, History, Loss, Losses, Out, Props, SemanticLimits, push, shown,
};
use crate::batch::dump::trial;
use crate::format::ppt::{node::length, write::add_table::fits};
use litchi_ppt::shapes::shape_enum::TableShape;

// The replay writer's empty cell consists of a container header, shape,
// child anchor, two OfficeArt options and an empty text box.
const EMPTY_CELL: usize = 8 + 16 + 24 + 20 + 54;

#[derive(Default)]
pub(super) struct Tables {
    plain: Vec<Grid>,
    merged: Vec<Grid>,
    numbers: Vec<usize>,
    /// The slide, table number and stacking position of plain tables
    /// that belong below a group.
    positions: Vec<(usize, usize, usize)>,
}

struct Grid {
    slide: usize,
    props: Props<'static>,
    extra: usize,
    merges: Vec<[usize; 4]>,
    hidden_edges: bool,
}

impl Grid {
    // A table alone on a blank slide has no other variable records. Bound
    // both sides of the cutoff, so an uncertain last merge still goes to
    // the shared trial. The bound is only needed for long sequences.
    fn simple_limit(&self) -> Option<usize> {
        if self.hidden_edges {
            return None;
        }
        let limit = SemanticLimits::default().max_snapshot_bytes();
        if self.extra.saturating_mul((self.merges.len() + 2).pow(2)) < limit / 2 {
            return None;
        }
        let data = self.props.get(crate::Key::wire("data"))?.as_text()?;
        if data.contains("\r\n") {
            return None;
        }
        let text: usize = data
            .split([',', ';'])
            .map(|s| {
                let s = s.trim();
                if s.is_ascii() {
                    s.len()
                } else {
                    2 * s.encode_utf16().count()
                }
            })
            .sum();
        let mut grid = self.extra - 2 * data.len() + text;
        // One published merge rewrites a slide and the document container,
        // then adds the full persist directory and user edit atom. A blank
        // slide contributes 248 bytes, document 739, directory 24, edit 36.
        const DIRECTORY_AND_EDIT: usize = 24 + 36;
        const REVISION: usize = 248 + 739 + DIRECTORY_AND_EDIT;
        // The new presentation's stream, a blank slide, the table and
        // the document-only update of slide flags.
        let mut stream = 3361 + 2 * REVISION + grid + 739 + DIRECTORY_AND_EDIT;
        // The initial slide and table cost their two endpoints. The
        // wrapper charge is at most one KiB per revision.
        let mut low = 0;
        let mut high = 65536;
        let mut before = 0;
        let mut fits = 0;
        for (i, removed) in std::iter::once(0)
            .chain(
                self.merges
                    .iter()
                    .map(|[_, _, w, h]| (w * h - 1) * EMPTY_CELL),
            )
            .enumerate()
        {
            if i != 0 {
                grid = grid.checked_sub(removed)?;
                stream += grid + REVISION;
            }
            // A 512-byte FAT sector covers 127 other sectors and itself.
            // Below the first DIFAT extension, allow 16 sectors on top
            // for the header, directory, other streams and sector padding.
            let sectors = stream.div_ceil(512);
            if sectors > 127 * 108 {
                return None;
            }
            let after = 512 * (sectors + sectors.div_ceil(127));
            low += before + after;
            high += before + after + 2 * 16 * 512 + 1024;
            if low > limit {
                return (i > 0).then_some(fits);
            }
            if high > limit {
                return None;
            }
            before = after;
            fits = i;
        }
        Some(fits)
    }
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
        if grid.merges.is_empty() {
            losses.add(Loss::Tables);
            self.plain.push(grid);
            true
        } else {
            self.merged.push(grid);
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
                self.positions.push((slide, count - i, front.len() - dest));
            }
            front[dest] = table;
            dest += 1;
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
            losses.add(Loss::ConnectedMerges);
        }
    }

    pub(super) fn write_plain(
        &mut self,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        complete: bool,
    ) -> bool {
        self.numbers
            .resize(self.merged.last().map_or(0, |g| g.slide), 0);
        let plain = std::mem::take(&mut self.plain);
        let planned = plain.len();
        let start = out.items.len();
        self.write(plain, out, history, losses, None);
        if out.items.len() - start != planned {
            // A cut can change the ordinal of every later table on the slide.
            losses.limited = true;
            self.merged.clear();
            return false;
        }
        for (slide, ordinal, z) in std::mem::take(&mut self.positions).into_iter().rev() {
            if !complete || !super::stack(out, history, slide, "table", ordinal, z) {
                losses.limited = true;
                losses.add(Loss::Tables);
                return false;
            }
        }
        true
    }

    pub(super) fn restacks(&self) -> bool {
        !self.positions.is_empty()
    }

    pub(super) fn has_merged(&self) -> bool {
        !self.merged.is_empty()
    }

    pub(super) fn write_merged(
        mut self,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        near: bool,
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
                losses.uncertain = true;
                if self.merged.is_empty() {
                    return;
                }
                losses.limited = true;
                losses.add(Loss::Shapes);
                return;
            }
        }
        let merged = std::mem::take(&mut self.merged);
        self.write(merged, out, history, losses, Some(near));
    }

    fn write(
        &mut self,
        grids: Vec<Grid>,
        out: &mut Out,
        history: &mut History,
        losses: &mut Losses,
        // For merged grids, whether the replay is already near its limit.
        merged: Option<bool>,
    ) {
        if grids.is_empty() {
            return;
        }
        let required = out.items.len();
        let mut weights = vec![history.retained()];
        let mut single = None;
        if merged.is_some()
            && let [grid] = grids.as_slice()
            && let [_, slide] = out.items.as_slice()
            && slide.kind.as_deref() == Some("slide")
            && let Some(props) = &slide.props
            && props.len() == 1
            && props
                .get(crate::Key::wire("layout"))
                .and_then(|v| v.as_text())
                == Some("Blank")
        {
            single = grid.simple_limit();
        }
        let mut uncertain = false;
        let limit = SemanticLimits::default().max_snapshot_bytes();
        for Grid {
            slide,
            props,
            extra,
            merges,
            ..
        } in grids
        {
            if !uncertain && !history.revision(&[slide], extra, Some(64 + extra / 1024)) {
                if merged.is_none() {
                    losses.add(Loss::Shapes);
                    continue;
                }
                uncertain = true;
            }
            if merged.is_none() {
                weights.push(history.retained());
            }
            out.add(&format!("/slide[{slide}]"), ElementKind::Table, props);
            let Some(number) = self.numbers.get_mut(slide - 1) else {
                continue;
            };
            *number += 1;
            for [r, c, w, h] in merges {
                if !uncertain {
                    uncertain = !history.merge(slide, (w * h - 1) * EMPTY_CELL);
                }
                let mut span = Props::new();
                push(&mut span, "rowspan", h.to_string().into());
                push(&mut span, "colspan", w.to_string().into());
                out.set(
                    &format!("/slide[{slide}]/table[{number}]/tr[{r}]/tc[{c}]"),
                    span,
                );
            }
        }
        // Merged grids form an independent suffix. Both batch modes
        // publish each table edit as its own revision. Leave headroom
        // for compound-file sector and allocation-table rounding.
        if let Some(near) = merged {
            losses.uncertain |= uncertain;
            let near = near || uncertain || history.retained() > limit - limit / 8;
            let keep = single.map_or_else(
                || trial::settle_prefix(FileFormat::Ppt, &out.items, required, near),
                |n| required + 1 + n,
            );
            if keep > required {
                losses.add(Loss::MergedTables);
            }
            losses.limited |= keep < out.items.len();
            for item in out.items.drain(keep..) {
                losses.add(if item.path.is_some() {
                    Loss::Merges
                } else {
                    Loss::Shapes
                });
            }
            return;
        }
        let mut ranks = vec![0; required];
        ranks.extend(1..weights.len() as u32);
        let near = history.retained() > limit / 2;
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
    // The staging limit above charges work, while the history retains
    // serialized bytes. A plain table has a 98-byte group and one
    // four-byte height per row. UTF-16 needs at most twice the UTF-8 size.
    let extra = if merges.is_empty() {
        extra
    } else {
        98 + 4 * table.rows() + cells * EMPTY_CELL + 2 * data.len()
    };
    // A wholly hidden edge requires a DrawingML copy from the first
    // such merge onward. Charge it in every revision, before compression.
    let hidden_edges = !merges.is_empty() && table.has_hidden_edges();
    let extra = if hidden_edges {
        extra + 4096 + cells * 256 + data.len() * 48
    } else {
        extra
    };
    push(&mut props, "data", data.into());
    Some(Grid {
        slide,
        props,
        extra,
        merges,
        hidden_edges,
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
    let attachment = NewNode::wire("ole").prop(Key::wire("src"), "data:text/plain;base64,TGl0Y2hp");
    source = source.add("/slide[1]", attachment).unwrap().file;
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
        .filter(|kind| matches!(*kind, "table" | "picture" | "ole"))
        .collect::<Vec<_>>();
    assert_eq!(stack, ["table", "picture", "ole", "table"]);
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
        let object = saved.file().get("/slide[1]/ole[1]").unwrap();
        assert_eq!(
            object
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "progId")
                .unwrap()
                .to_string(),
            "Package"
        );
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

#[test]
fn shrinking_grids_retain_every_merge_within_the_replay_budget() {
    use litchi_ppt::writer::{Builder, Table};
    for (n, count) in [(20, 36), (20, 55), (30, 35), (20, 120), (20, 80)] {
        let mut writer = Builder::new();
        let page = writer.add_slide().unwrap();
        if count == 80 {
            writer.add_textbox(page, 10, 20, 120, 16, "Stock").unwrap();
        }
        let mut t = Table::new(n, n).unwrap();
        for i in 0..n {
            t.set_column_width(i, 22).unwrap();
            t.set_row_height(i, 20).unwrap();
        }
        for i in 0..n * n {
            if i < 2 * count {
                if i % 2 == 1 {
                    continue;
                }
                t.merge_cells(i / n, i % n, 1, 2).unwrap();
            }
            t.set_cell_text(i / n, i % n, "M").unwrap();
        }
        writer.add_table(page, 3, 3, t).unwrap();
        let bytes = writer.build().unwrap().to_bytes().unwrap();
        let file = crate::open_bytes(bytes).unwrap();
        trial::REPLAYS.set(0);
        let dump = file.dump().unwrap();
        let retained = dump
            .items()
            .iter()
            .filter(|i| i.path.as_deref().is_some_and(|p| p.contains("/tc[")))
            .count();
        let trials = trial::REPLAYS.get();
        if count < 80 {
            assert_eq!(retained, count, "{n} by {n}");
            assert_eq!(trials, 0, "{n} by {n}, {count} merges");
        } else if count == 80 {
            assert_eq!(trials, 1, "an additional drawing needs a trial");
            assert!((70..80).contains(&retained));
        } else {
            assert_eq!(trials, 0, "a single grid can be sized before replay");
            assert_eq!(retained, 73, "{retained} merges");
        }
        for mode in [crate::BatchMode::Atomic, crate::BatchMode::BestEffort] {
            if count == 120 {
                // The first omitted pair must actually exceed history.
                let mut longer = dump.items().to_vec();
                let mut next = longer.last().unwrap().clone();
                let slot = 2 * retained;
                next.path = Some(
                    format!(
                        "/slide[1]/table[1]/tr[{}]/tc[{}]",
                        slot / n + 1,
                        slot % n + 1
                    )
                    .into(),
                );
                longer.push(next);
                let err = crate::create(FileFormat::Ppt)
                    .unwrap()
                    .batch(&longer, mode)
                    .unwrap_err();
                assert_eq!(err.code(), crate::Code::LimitExceeded);
            }
            let saved = crate::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert!(
                saved
                    .value()
                    .iter()
                    .all(|r| matches!(r, crate::ItemResult::Applied(_)))
            );
        }
    }
}

#[test]
fn the_table_warning_names_the_remaining_losses() {
    use crate::{Key, NewNode, props};
    let file = crate::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "A,;B,C"),
        )
        .unwrap()
        .file
        .set(
            "/slide[1]/table[1]/tr[1]/tc[1]",
            props! {Key::wire("colspan")=>2},
        )
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings().iter().any(
            |w| w.message().contains("merged tables") && w.message().contains("stacking order")
        )
    );
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.message().contains("plain table grids"))
    );
}
