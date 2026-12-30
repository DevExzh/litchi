//! Add the rectangular grid, then replay cell formats and merge anchors.
//! Omissions are tracked by source path, independent of replay ordinals.
use super::{Command, ElementKind, FileFormat, Node, Out, Props, Result, children, history};
use crate::batch::dump::{BatchItem, trial};
use crate::format::pptx::{TextLoss, fits_attribute, has_least_height, paragraph_props};
use crate::{BatchMode, Key};
use litchi_ooxml_common::mce::InScopeNamespaces;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use std::cmp::Reverse;
use std::collections::HashSet;

mod budget;

#[derive(Default)]
pub(super) struct Tables(Vec<Entry>, Vec<PlainGrid>);

/// A previous, unformatted frame. Repeated slides can share the
/// projection, but inherited namespace bindings must agree as well.
struct PlainGrid {
    xml: Vec<u8>,
    scope: InScopeNamespaces,
    props: Props<'static>,
}

struct Entry {
    path: String,
    /// The item that adds the table, if the dump can.
    add: Option<usize>,
    kept: bool,
    preceding: Option<usize>,
    /// Items format its cells.
    formatted: bool,
    loss: Loss,
}

#[derive(Default)]
struct Loss {
    text: TextLoss,
    /// Only the texts are written, although the cells have more.
    plain: bool,
    style: bool,
    alt: bool,
    frame: bool,
}

impl Tables {
    /// Write a table at its place on the slide: its number, how many of the
    /// placeholders it follows if others are above it, and its `zorder`.
    pub(super) fn push(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        slide: &str,
        (index, preceding, order): (usize, Option<usize>, Option<i64>),
        full: bool,
        dropped: &HashSet<String>,
    ) -> bool {
        let start = out.items.len();
        let mut entry = Entry {
            path: node.positional_path().to_string(),
            add: None,
            kept: false,
            preceding,
            formatted: false,
            loss: Loss::default(),
        };
        if !dropped.contains(&entry.path) {
            // A table whose formatting cannot be written still has its texts.
            for full in [true, false].into_iter().skip(usize::from(!full)) {
                entry.loss = Loss::default();
                entry.kept = write(out, node, slide, index, full, &mut entry.loss, &mut self.1)
                    .unwrap_or(false);
                if entry.kept {
                    break;
                }
                out.items.truncate(start);
            }
        }
        if entry.kept {
            entry.add = Some(start);
            entry.formatted = out.items[start + 1..].iter().any(|i| !is_description(i));
            if let Some(order) = order
                && let Some(props) = &mut out.items[start].props
            {
                props.push(Key::wire("zorder"), order);
            }
        }
        self.0.push(entry);
        self.0.last().is_some_and(|entry| entry.kept)
    }

    pub(super) fn formatted(&self) -> bool {
        self.0.iter().any(|entry| entry.formatted)
    }

    /// Only later slides reuse the grid XML. Release it before any trials
    /// or a second walk of the deck with different formatting choices.
    pub(super) fn clear_cache(&mut self) {
        self.1.clear();
    }

    /// Number the tables and leave out those that a replay does not take.
    pub(super) fn finish(&mut self, out: &mut Out) {
        // Even without grids a long sequence of blank slides (add and
        // name per slide) can exhaust history. The first 600 fit easily.
        if self.0.is_empty() && out.items.len() < 2 * 600 {
            return;
        }
        let mode = BatchMode::BestEffort;
        let stopped = true;
        let all = history::weigh(&mut out.items.iter(), trial::Replay { mode, stopped });
        let near = history::near(all) && !history::paired_tables_fit(&out.items);
        let (mut ranks, by_rank) = self.rank(out, near);
        number(&mut out.items, &self.0);
        let mut known = out.items.len();
        let mut left = 0;
        let mut omit = |items: &mut Vec<BatchItem<'static>>, rank: u32, _| {
            if left == 0 {
                left = known - items.len();
                known = items.len();
            }
            match by_rank[rank as usize - 1] {
                (entry, false) => self.0[entry].kept = false,
                (entry, true) => self.0[entry].loss.alt = true,
            }
            left -= 1;
            if left == 0 {
                number(items, &self.0);
            }
        };
        if near
            && out.items.len() <= crate::transaction::SemanticLimits::default().max_operations()
            && let Some((kept, join, skipped)) = budget::prefix(&out.items, &ranks, by_rank.len())
        {
            trial::cut(&mut out.items, &mut ranks, kept, &mut omit);
            if join {
                budget::join_names(&mut out.items);
            }
            if skipped > 0 {
                let slides = || {
                    out.items
                        .iter()
                        .enumerate()
                        .filter(|(_, item)| item.kind.as_deref() == Some("slide"))
                };
                let last = slides().count();
                let first = last + 1 - skipped;
                let (end, _) = slides().nth(first - 1).expect("first omitted slide");
                out.items.truncate(end);
                let range = if skipped == 1 {
                    format!("slide at /slide[{first}]")
                } else {
                    format!("slides from /slide[{first}] to /slide[{last}]")
                };
                super::warn(
                    out,
                    FileFormat::Pptx,
                    Some("slide"),
                    format!("dump omitted {skipped} {range} at the replay history limit"),
                );
            }
        } else {
            trial::settle(
                FileFormat::Pptx,
                &mut out.items,
                &mut ranks,
                near,
                &history::weigh,
                &mut omit,
            );
        }
        self.warn(out);
    }

    /// Rank the tables, each before its description. The table that fills its
    /// slide the most is the least important one, so that a large table does
    /// not displace the others. Returns the rank of each item, and the table
    /// of each rank with whether it is the description.
    fn rank(&mut self, out: &mut Out, near: bool) -> (Vec<u32>, Vec<(usize, bool)>) {
        // The strings of each slide without tables, and of each table.
        let mut slides = vec![0];
        let mut tables = Vec::new();
        let mut before = history::Before::default();
        for item in &out.items {
            let size = history::size(item, &mut before).strings;
            match item.kind.as_deref() {
                Some("slide") => slides.push(size),
                Some("table") => tables.push((slides.len() - 1, size)),
                Some("animation") => {},
                _ => {
                    if let Some(slide) = slides.last_mut() {
                        *slide += size;
                    }
                },
            }
        }
        let mut order: Vec<_> = (0..self.0.len())
            .filter(|&i| self.0[i].add.is_some())
            .zip(tables)
            .collect();
        // Each drawing behind a table retains it once more.
        order.sort_by_key(|(entry, (_, size))| (*size, Reverse(*entry)));
        // A table that no slide takes tells nothing about the others.
        let small = order.partition_point(|(_, (_, size))| !near || !history::large(*size));
        let taken = taken(order.len() - small, &mut |at| {
            alone(&out.items, self.0[order[small + at].0].add)
        });
        let beyond = order.split_off(small + taken);
        let mut lost: Vec<_> = beyond.iter().filter_map(|t| self.0[t.0].add).collect();
        for (entry, (slide, size)) in &mut order {
            self.0[*entry].kept = true;
            slides[*slide] += *size;
            *size = slides[*slide];
        }
        order.sort_by_key(|(_, (_, size))| *size);
        let mut ranks = vec![0; out.items.len()];
        let mut by_rank = Vec::with_capacity(order.len());
        for (entry, _) in order {
            let Some(at) = self.0[entry].add else {
                continue;
            };
            by_rank.push((entry, false));
            ranks[at] = by_rank.len() as u32;
            if out.items.get(at + 1).is_some_and(is_description) {
                by_rank.push((entry, true));
                ranks[at + 1] = by_rank.len() as u32;
            }
        }
        lost.sort_unstable();
        for at in lost.into_iter().rev() {
            let end = at + 1 + usize::from(out.items.get(at + 1).is_some_and(is_description));
            out.items.drain(at..end);
            ranks.drain(at..end);
        }
        (ranks, by_rank)
    }

    /// The tables that did not fit, by their source paths.
    pub(super) fn dropped(&self) -> HashSet<String> {
        self.0
            .iter()
            .filter(|e| e.add.is_some() && !e.kept)
            .map(|e| e.path.clone())
            .collect()
    }

    /// Positions among tables actually written, before the history trials.
    pub(super) fn removed(&self) -> Vec<usize> {
        self.0
            .iter()
            .filter(|entry| entry.add.is_some())
            .enumerate()
            .filter_map(|(n, entry)| (!entry.kept).then_some(n))
            .collect()
    }

    pub(super) fn warn(&self, out: &mut Out) {
        let mut warn = |what: &str, lost: &dyn Fn(&Entry) -> bool| {
            let mut affected = self.0.iter().filter(|entry| lost(entry));
            let Some(Entry { path: first, .. }) = affected.next() else {
                return;
            };
            let count = 1 + affected.count();
            let plural = if count == 1 { "" } else { "s" };
            super::warn(
                out,
                FileFormat::Pptx,
                Some("table"),
                format!("dump omitted {what}{count} table{plural}, first at {first}"),
            );
        };
        warn("", &|entry| !entry.kept);
        let reasons: [(_, fn(&Loss) -> bool); 6] = [
            ("cell formatting in ", |loss| loss.text.formatting),
            ("theme or system text colors in ", |loss| loss.text.colors),
            ("cell formatting, merges or row heights in ", |loss| {
                loss.plain
            }),
            ("a custom style in ", |loss| loss.style),
            ("alternative text in ", |loss| loss.alt),
            ("frame properties in ", |loss| loss.frame),
        ];
        for (what, lost) in reasons {
            warn(what, &|entry| entry.kept && lost(&entry.loss));
        }
    }
}

/// How many of `count` tables, the smallest first, are not too large. The
/// largest one mostly answers for all.
fn taken(count: usize, fits: &mut dyn FnMut(usize) -> bool) -> usize {
    if count == 0 || fits(count - 1) {
        return count;
    }
    let (mut low, mut high) = (0, count - 1);
    while low < high {
        let middle = low.midpoint(high);
        if fits(middle) {
            low = middle + 1;
        } else {
            high = middle;
        }
    }
    low
}

/// Whether a new slide takes this table alone.
#[cold]
fn alone(items: &[BatchItem<'static>], add: Option<usize>) -> bool {
    let Some(at) = add else { return false };
    let mut slide = BatchItem::new("add");
    slide.parent = Some("/".into());
    slide.kind = Some("slide".into());
    slide.props = Some(Props::new().with(Key::wire("layout"), "Blank"));
    let mut table = items[at].clone();
    table.parent = Some("/slide[1]".into());
    trial::fits(FileFormat::Pptx, &[slide, table])
}

/// The items that do not belong to a table.
pub(super) fn others<'a>(
    items: &'a [BatchItem<'static>],
) -> impl Iterator<Item = &'a BatchItem<'static>> {
    let part = |path: &Option<std::borrow::Cow<'_, str>>| {
        path.as_deref().is_some_and(|path| path.contains("/table["))
    };
    items.iter().filter(move |item| {
        item.kind.as_deref() != Some("table") && !part(&item.path) && !part(&item.parent)
    })
}

/// Without formatting, a table has one more item only for its description.
fn is_description(item: &BatchItem<'_>) -> bool {
    let path = item.path.as_deref();
    item.kind.is_none()
        && path.is_some_and(|path| {
            path.rsplit_once('/')
                .is_some_and(|(_, step)| step.starts_with("table[") && step.ends_with(']'))
        })
}

/// Give the kept tables their places on the slides. A table or layout that
/// is left out shifts those behind it.
fn number(items: &mut [BatchItem<'static>], entries: &[Entry]) {
    let mut kept = entries.iter().filter(|entry| entry.kept);
    let (mut slide, mut table) = (0, 0);
    for item in items {
        match item.kind.as_deref() {
            Some("slide") => {
                slide += 1;
                table = 0;
            },
            Some("table") => {
                table += 1;
                if let Some(before) = kept.next().and_then(|entry| entry.preceding)
                    && let Some(props) = &mut item.props
                {
                    props.retain(&mut |key, _| key != "zorder");
                    props.push(Key::wire("zorder"), (before + table) as i64);
                }
            },
            None if is_description(item) => {
                item.path = Some(format!("/slide[{slide}]/table[{table}]").into());
            },
            _ => {},
        }
    }
}

fn one(key: &'static str, value: String) -> Props<'static> {
    Props::new().with(Key::wire(key), value)
}

fn write(
    out: &mut Out,
    node: &Node<'_>,
    slide: &str,
    index: usize,
    full: bool,
    flags: &mut Loss,
    previous: &mut Vec<PlainGrid>,
) -> Result<bool> {
    let Some(table) = node.as_pptx() else {
        return Ok(false);
    };
    // Bound both the cached bytes and the walk to the frame. A later
    // table must never scan all preceding shapes just to test for reuse.
    let source = table.shape().and_then(|shape| {
        let frame = shape.view();
        let xml = frame.xml().ok()?;
        if !(32 * 1024..=1024 * 1024).contains(&xml.len()) {
            return None;
        }
        let scene = shape.scene();
        // Direct children inherit the shape tree's bindings, even when
        // the first frame spans most of the slide. A group can rebind them.
        let offset = if shape.parent().is_none() {
            scene.roots().next()?.view().span().ok()?.start()
        } else {
            frame.span().ok()?.start()
        } as usize;
        if offset > 64 * 1024 {
            return None;
        }
        let owner = litchi_pptx::shape::owned::raw::xml(&scene);
        let scope = InScopeNamespaces::at_offset(owner, offset, &Default::default()).ok()?;
        Some((xml, scope))
    });
    if let Some((xml, scope)) = source.as_ref()
        && let Some(last) = previous
            .iter()
            .find(|last| last.xml == *xml && last.scope == *scope)
    {
        out.add(slide, ElementKind::Table, last.props.clone());
        return Ok(true);
    }
    let warnings = out.warnings.len();
    let mut add = out.props(
        node,
        ElementKind::Table,
        Command::Add,
        &[
            "zorder",
            "border.all",
            "border.horizontal",
            "border.vertical",
            "border.top",
            "border.bottom",
            "border.left",
            "border.right",
        ],
    )?;
    let Some((rows, cols)) = table.replay_table(&mut add, full, &mut flags.style) else {
        return Ok(false);
    };
    let mut data = String::new();
    let Some(grid) = table.dump_table_index() else {
        return Ok(false);
    };
    let plain = flags.inspect(grid.frame_reader()?, &mut data, cols);
    let loss = &mut flags.text;
    if let Some(shape) = table.shape() {
        let frame = shape.view();
        flags.frame |= frame.name().is_none_or(str::is_empty)
            || frame.transform()?.is_some_and(|t| {
                t.flip_horizontal() || t.flip_vertical() || t.rotation().value() != 0
            });
        if frame.name().is_some_and(|name| !fits_attribute(name)) {
            flags.frame = true;
            add.retain(&mut |key, _| key != "name");
        }
    }
    let uniform = add.get(Key::wire("rowHeight")).is_some();
    let path = format!("{slide}/table[{index}]");

    let max_items = crate::transaction::SemanticLimits::default().max_operations();
    let mut formats = Vec::new();
    let mut merges = Vec::new();
    let start = out.items.len();
    if let Some(shape) = table.shape()
        && let Some(alt) = shape.view().description()?
        && !alt.is_empty()
    {
        if fits_attribute(&alt) {
            out.set(&path, one("alt", alt.into_owned()));
        } else {
            flags.alt = true;
        }
    }
    let exact = uniform && plain.is_some();
    if !full && !exact {
        let Some(text) = table.table_text() else {
            return Ok(false);
        };
        data = text;
        *loss = TextLoss::default();
    }
    flags.plain = !(full || exact && plain == Some(false));
    if exact || !full {
        if full && plain == Some(true) {
            // The frame scan proved the same single run properties in every
            // cell. Admit them once and scope the assignment to this grid.
            let Some(cell) = table.replay_cell(0, 0, &mut String::new(), loss)? else {
                return Ok(false);
            };
            out.set(&format!("{path} > tr > tc"), cell.props);
        }
        add.push(Key::wire("data"), data);
        if exact
            && plain == Some(false)
            && let Some((xml, scope)) = source
            && out.items.len() == start
            && warnings == out.warnings.len()
            && !flags.frame
            && !flags.alt
            && !flags.style
        {
            // Multiple frames and alternating grids recur across slides.
            if previous.len() == 3 {
                previous.remove(0);
            }
            previous.push(PlainGrid {
                xml: xml.to_vec(),
                scope,
                props: add.clone(),
            });
        }
        out.add(slide, ElementKind::Table, add);
        out.items[start..].rotate_right(1);
        return Ok(true);
    }
    // Even an empty grid needs a text body in each cell. Do not project
    // rich cells for a frame whose minimum markup exceeds the replay limit.
    if rows.saturating_mul(cols) > litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes / 100
    {
        return Ok(false);
    }
    data.clear();
    let mut covered_until = vec![0; cols];
    for (r, row) in children(node).enumerate() {
        let row = row?;
        let tr = format!("{path}/tr[{}]", r + 1);
        if !uniform {
            // The text alone gives such a row its height. The writer needs
            // one, and the text exceeds the least.
            let props = if has_least_height(grid, r) {
                one("height", "1emu".to_owned())
            } else {
                out.props(&row, ElementKind::Tr, Command::Set, &[])?
            };
            out.set(&tr, props);
        }
        for c in 0..cols {
            let tc = format!("{tr}/tc[{}]", c + 1);
            if c > 0 {
                data.push(',');
            } else if r > 0 {
                data.push(';');
            }
            let Some(cell) = table.replay_cell(r, c, &mut data, loss)? else {
                return Ok(false);
            };
            if data.len() > litchi_pptx::opened::Limits::DEFAULT.max_text_bytes() {
                return Ok(false);
            }
            if out.items.len() > max_items {
                return Ok(false);
            }
            for (i, para) in cell.paragraphs.iter().enumerate() {
                if out.items.len() > max_items {
                    return Ok(false);
                }
                let path = format!("{tc}/paragraph[{}]", i + 1);
                let props = paragraph_props(para, loss);
                let first = out.items.len();
                let Some(text) = super::runs::emit(out, &path, para, loss, None) else {
                    return Ok(false);
                };
                let edits = out.items.len() - first;
                if i == 0 {
                    // Replacing the seeded paragraph's text is a separate
                    // operation from setting its indent or bullet list.
                    out.set(&path, one("text", text));
                    out.set(&path, props)
                } else {
                    out.add(
                        &tc,
                        ElementKind::Paragraph,
                        props.with(Key::wire("text"), text),
                    )
                }
                out.items[first..].rotate_left(edits);
            }
            if let Some((w, h)) = cell.span {
                // Reject overlapping rectangles before emitting a merge
                // that would target a continuation on replay.
                if w > cols - c
                    || h > rows - r
                    || covered_until[c..c + w].iter().any(|&end| end > r)
                {
                    return Ok(false);
                }
                covered_until[c..c + w].fill(r + h);
                let span = Props::new()
                    .with(Key::wire("colspan"), w as i64)
                    .with(Key::wire("rowspan"), h as i64);
                merges.push((tc.clone(), span));
            }
            // Text replacement cannot share an item with borders or wrap.
            if let Some(text) = cell.text {
                out.set(&tc, one("text", text));
            }
            if !cell.props.is_empty() {
                formats.push((tc, cell.props));
            }
        }
    }
    add.push(Key::wire("data"), data);
    out.add(slide, ElementKind::Table, add);
    out.items[start..].rotate_right(1);
    // Consecutive cell assignments share a native edit. Merging changes the
    // addressed cells, so wait until all their text and styles are in place.
    if out.items.len() + formats.len() + merges.len() > max_items {
        loss.formatting = true;
        formats.clear();
        merges.clear();
    }
    for (path, props) in formats.into_iter().chain(merges) {
        out.set(&path, props);
    }
    Ok(true)
}

impl Loss {
    // Inspect the entire graphic frame. A table's visibility and click
    // actions live outside the grid. Stop once both kinds of loss are known.
    fn inspect(
        &mut self,
        mut reader: quick_xml::NsReader<&[u8]>,
        data: &mut String,
        cols: usize,
    ) -> Option<bool> {
        // The frame scan already sees the plain cell text in grid order.
        // Switch to the indexed rich reader for formatting, multiple runs,
        // escaped text and values the data grammar would split or trim.
        let mut plain = true;
        let mut cells = 0;
        let mut marks = 0;
        let mut first = None;
        let mut in_cell = false;
        let mut paragraph = false;
        let mut run = false;
        let mut stack: Vec<quick_xml::events::BytesStart<'_>> = Vec::new();
        let mut grid = None;
        loop {
            let Ok((namespace, event)) = reader.read_resolved_event() else {
                self.frame = true;
                return None;
            };
            let open = matches!(event, Event::Start(_));
            let tag = match event {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::Text(text)
                    if plain
                        && in_cell
                        && stack
                            .last()
                            .is_some_and(|tag| tag.local_name().as_ref() == b"t") =>
                {
                    let Ok(text) = std::str::from_utf8(&text) else {
                        plain = false;
                        continue;
                    };
                    plain = text.trim() == text && !text.contains([',', ';', '\n', '\r', '&']);
                    if plain {
                        data.push_str(text);
                    }
                    continue;
                },
                Event::CData(_) | Event::GeneralRef(_) if in_cell => {
                    plain = false;
                    continue;
                },
                Event::End(end) => {
                    if in_cell && end.local_name().as_ref() == b"tc" {
                        in_cell = false;
                    }
                    stack.pop();
                    if grid == Some(stack.len()) {
                        grid = None;
                    }
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let name = tag.local_name();
            if name.as_ref() == b"tbl" && open {
                grid.get_or_insert(stack.len());
            }
            if plain && grid.is_some() {
                match name.as_ref() {
                    b"tc" => {
                        if cells != 0 {
                            data.push(if cells % cols == 0 { ';' } else { ',' });
                        }
                        cells += 1;
                        in_cell = open;
                        paragraph = false;
                        run = false;
                        plain = tag.attributes_raw().is_empty();
                    },
                    b"p" if in_cell => plain = !std::mem::replace(&mut paragraph, true),
                    b"r" if in_cell => plain = !std::mem::replace(&mut run, true),
                    b"rPr" if in_cell && !open => {
                        marks += 1;
                        let reference = first.get_or_insert_with(|| tag.clone());
                        plain =
                            marks == cells && tag.attributes_raw() == reference.attributes_raw();
                    },
                    b"txBody" | b"t" => {},
                    b"bodyPr" | b"tcPr" | b"endParaRPr" | b"lstStyle" => {
                        plain = tag.attributes_raw().is_empty()
                    },
                    _ if in_cell => plain = false,
                    _ => {},
                }
            }
            let parent = stack.last().map(|t| t.local_name());
            let allowed = attributes(
                namespace,
                parent.as_ref().map_or(b"", |n| n.as_ref()),
                name.as_ref(),
            );
            // A run cannot be set to noFill. A theme colour can be
            // assigned to a cell, but not to a line or a run.
            let mut lost = allowed.is_none();
            if name.as_ref() == b"schemeClr" {
                lost |= stack
                    .iter()
                    .rev()
                    .nth(1)
                    .is_none_or(|owner| owner.local_name().as_ref() != b"tcPr");
            }
            for attr in tag.checked_attributes() {
                let Ok(attr) = attr else {
                    lost = true;
                    continue;
                };
                let key = attr.key.as_ref();
                if key == b"xmlns" || key.starts_with(b"xmlns:") {
                    continue;
                }
                lost |= !listed(allowed.unwrap_or_default(), key);
            }
            if grid.is_some() {
                // The color of a run, or a change of that color.
                if lost
                    && stack.windows(2).rev().take(2).any(|tags| {
                        tags[0].local_name().as_ref() == b"rPr"
                            && tags[1].local_name().as_ref() == b"solidFill"
                    })
                {
                    self.text.colors = true;
                } else {
                    self.text.formatting |= lost;
                }
                plain &= !lost;
            } else {
                self.frame |= lost;
            }
            if self.frame && self.text.formatting {
                break;
            }
            if open {
                stack.push(tag);
            }
        }
        (plain && cells > 0 && (marks == 0 || cells == marks)).then_some(marks != 0)
    }
}

// Each rule gives an element, the parents it may have and the attributes
// we can replay or safely ignore. The parent distinguishes a paragraph
// run from the contents of a field. Keep frequent cell elements first.
static DRAWING: &[&[u8]] = &[
    b"tc tr gridSpan rowSpan hMerge vMerge",
    b"txBody tc",
    b"bodyPr txBody wrap",
    b"lstStyle txBody",
    b"p txBody",
    b"r p",
    b"t r xml:space",
    b"endParaRPr p lang altLang noProof dirty err smtClean",
    b"tcPr tc marL marR marT marB anchor vert",
    b"rPr r lang altLang noProof dirty err smtClean b i sz u strike baseline",
    b"pPr p algn lvl indent marL marR rtl",
    b"tr tbl h",
    b"rPr br lang altLang noProof dirty err smtClean",
    b"br p",
    b"defRPr pPr lang altLang noProof dirty err smtClean",
    b"latin rPr typeface",
    b"solidFill tcPr,rPr,lnL,lnR,lnT,lnB,lnTlToBr,lnBlToTr",
    b"noFill tcPr,lnL,lnR,lnT,lnB,lnTlToBr,lnBlToTr",
    b"srgbClr solidFill val",
    b"schemeClr solidFill val",
    b"alpha srgbClr,schemeClr val",
    b"prstDash lnL,lnR,lnT,lnB,lnTlToBr,lnBlToTr val",
    b"lnL tcPr w",
    b"lnR tcPr w",
    b"lnT tcPr w",
    b"lnB tcPr w",
    b"lnTlToBr tcPr w",
    b"lnBlToTr tcPr w",
    b"lnSpc pPr",
    b"spcBef pPr",
    b"spcAft pPr",
    b"spcPct lnSpc val",
    b"spcPts lnSpc,spcBef,spcAft val",
    b"buNone pPr",
    b"buChar pPr char",
    b"tabLst pPr",
    b"gridCol tblGrid w",
    b"tblGrid tbl",
    b"tblPr tbl firstRow lastRow firstCol lastCol bandRow bandCol",
    b"tableStyleId tblPr",
    b"tbl graphicData",
    b"graphic graphicFrame",
    b"graphicData graphic uri",
    b"graphicFrameLocks cNvGraphicFramePr noGrp",
    b"off xfrm x y",
    b"ext xfrm cx cy",
    b"extLst cNvPr,gridCol,tr",
    b"ext extLst uri",
];

static PRESENTATION: &[&[u8]] = &[
    b"nvGraphicFramePr graphicFrame",
    b"cNvGraphicFramePr nvGraphicFramePr",
    b"nvPr nvGraphicFramePr",
    b"cNvPr nvGraphicFramePr id name descr",
    b"xfrm graphicFrame rot flipH flipV",
    b"ph nvPr idx",
    b"extLst nvPr",
    b"ext extLst uri",
];

fn listed(list: &[u8], key: &[u8]) -> bool {
    list.split(|&b| b == b' ').any(|item| item == key)
}

fn attributes(
    namespace: quick_xml::name::ResolveResult<'_>,
    parent: &[u8],
    name: &[u8],
) -> Option<&'static [u8]> {
    use litchi_ooxml_common::xml::{DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE};
    let quick_xml::name::ResolveResult::Bound(ns) = namespace else {
        return None;
    };
    let rules = match ns.as_ref() {
        DRAWINGML_NAMESPACE | STRICT_DRAWINGML_NAMESPACE => DRAWING,
        b"http://schemas.openxmlformats.org/presentationml/2006/main"
        | b"http://purl.oclc.org/ooxml/presentationml/main" => {
            if parent.is_empty() && name == b"graphicFrame" {
                return Some(b"");
            }
            PRESENTATION
        },
        // PowerPoint assigns these identities to plain tables when saving.
        b"http://schemas.microsoft.com/office/drawing/2014/main" if parent == b"ext" => {
            return match name {
                b"creationId" => Some(b"id"),
                b"rowId" | b"colId" => Some(b"val"),
                _ => None,
            };
        },
        b"http://schemas.microsoft.com/office/powerpoint/2010/main"
            if parent == b"ext" && name == b"modId" =>
        {
            return Some(b"val");
        },
        _ => return None,
    };
    for &rule in rules {
        if rule.get(name.len()) != Some(&b' ') || !rule.starts_with(name) {
            continue;
        }
        let mut fields = rule[name.len() + 1..].splitn(2, |&b| b == b' ');
        let parents = fields.next()?;
        if parents.split(|&b| b == b',').any(|p| p == parent) {
            return Some(fields.next().unwrap_or_default());
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cached_frames_do_not_survive_the_slide_walk() {
        let format = FileFormat::Pptx;
        let slide = crate::NewNode::wire("slide").prop(Key::wire("layout"), "Blank");
        let table =
            crate::NewNode::wire("table").prop(Key::wire("data"), ["a,b,c,d"; 100].join(";"));
        let file = crate::create(format).unwrap().add("/", slide).unwrap().file;
        let file = file.add("/slide[1]", table).unwrap().file;
        let mut out = Out::new(format);
        let written =
            super::super::slides(&mut out, &file.root().unwrap(), format, &Default::default())
                .unwrap();
        assert_eq!(written.tables.0.len(), 1);
        assert!(written.tables.1.is_empty());
    }

    #[test]
    fn many_large_tables_need_few_replays() {
        for (count, too_large, most) in [(1, 0, 1), (40, 0, 1), (400, 0, 1), (40, 8, 7)] {
            let mut out = Out::new(FileFormat::Pptx);
            let mut tables = Tables::default();
            for i in 0..count {
                out.add("/", ElementKind::Slide, Props::new());
                let data = if i < too_large {
                    "x".repeat(5 << 20)
                } else {
                    vec![["x"; 50].join(","); 90].join(";")
                };
                tables.0.push(Entry {
                    path: String::new(),
                    add: Some(out.items.len()),
                    kept: false,
                    preceding: None,
                    formatted: false,
                    loss: Loss::default(),
                });
                let props = Props::new().with(Key::wire("data"), data);
                out.add("/slide[1]", ElementKind::Table, props);
            }
            trial::REPLAYS.set(0);
            let (_, by_rank) = tables.rank(&mut out, true);
            assert_eq!(by_rank.len(), count - too_large);
            assert!((1..=most).contains(&trial::REPLAYS.get()));
        }
    }

    #[test]
    fn the_first_table_that_is_too_large_is_found() {
        for count in (0..20).chain([40, 400]) {
            for limit in 0..=count {
                let mut trials = 0;
                let found = taken(count, &mut |at| {
                    trials += 1;
                    at < limit
                });
                assert_eq!(found, limit);
                assert!(trials <= 10);
            }
        }
    }
}
