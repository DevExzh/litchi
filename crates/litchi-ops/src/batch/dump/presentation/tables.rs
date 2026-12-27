//! Track table omissions by source path, independent of replay ordinals.
use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, history};
use crate::batch::dump::{BatchItem, trial};
use crate::{Key, Props};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use std::cell::Cell;
use std::cmp::Reverse;

#[derive(Default)]
pub(super) struct Tables(Vec<Entry>);

struct Entry {
    path: String,
    /// The item that adds the table, if the dump can.
    add: Option<usize>,
    kept: bool,
    preceding: Option<usize>,
    loss: Loss,
}

#[derive(Default)]
struct Loss {
    formatting: bool,
    merges: bool,
    heights: bool,
    style: bool,
    alt: bool,
    frame: bool,
}

impl Tables {
    pub(super) fn push(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        slide: &str,
        preceding: Option<usize>,
    ) {
        let mut entry = Entry {
            path: node.positional_path().to_string(),
            add: None,
            kept: false,
            preceding,
            loss: Loss::default(),
        };
        entry.stage(out, node, slide);
        self.0.push(entry);
    }

    /// Number the tables and leave out those that a replay does not take.
    pub(super) fn finish(mut self, out: &mut Out) {
        if self.0.is_empty() {
            return;
        }
        let near = history::near(history::weigh(&mut out.items.iter(), false, true));
        // Without its tables the deck can fail in best effort already. The
        // tables have the room that all other items leave.
        let atomic = near && history::over(history::weigh(&mut others(&out.items), false, false));
        let rest = history::weigh(&mut others(&out.items), atomic, false);
        let (mut ranks, by_rank) = self.rank(out, near);
        number(&mut out.items, &self.0);
        let mut known = out.items.len();
        let mut left = 0;
        // After a refusal, the items ahead of it are weighed first.
        let stopped = Cell::new(true);
        trial::settle(
            FileFormat::Pptx,
            &mut out.items,
            &mut ranks,
            near,
            &|items| history::weigh(items, atomic, stopped.replace(false)).saturating_sub(rest),
            &mut |items, rank, _| {
                if left == 0 {
                    left = known - items.len();
                    known = items.len();
                    stopped.set(true);
                }
                match by_rank[rank as usize - 1] {
                    (entry, false) => self.0[entry].kept = false,
                    (entry, true) => self.0[entry].loss.alt = true,
                }
                left -= 1;
                if left == 0 {
                    number(items, &self.0);
                }
            },
        );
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
        let mut copied = 0;
        for item in &out.items {
            let size = history::size(item, &mut copied).strings;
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
        let mut lost = Vec::new();
        order.retain_mut(|(entry, (slide, size))| {
            let entry = &mut self.0[*entry];
            // A table that no slide takes tells nothing about the others.
            entry.kept = !near || !history::large(*size) || alone(&mut out.items, entry.add);
            if !entry.kept {
                lost.extend(entry.add);
                return false;
            }
            slides[*slide] += *size;
            *size = slides[*slide];
            true
        });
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

    fn warn(self, out: &mut Out) {
        let mut counts = [(0usize, None); 7];
        for entry in &self.0 {
            let omitted = !entry.kept;
            let loss = &entry.loss;
            for (slot, lost) in counts.iter_mut().zip([
                omitted,
                loss.formatting,
                loss.merges,
                loss.heights,
                loss.style,
                loss.alt,
                loss.frame,
            ]) {
                if lost {
                    slot.0 += 1;
                    slot.1.get_or_insert(&entry.path);
                }
                if omitted {
                    break;
                }
            }
        }
        for ((count, first), what) in counts.into_iter().zip([
            "",
            "cell formatting in ",
            "cell merges in ",
            "uneven row heights in ",
            "a custom style in ",
            "alternative text in ",
            "frame properties in ",
        ]) {
            if let Some(first) = first {
                let plural = if count == 1 { "" } else { "s" };
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedProperty,
                        format!("dump omitted {what}{count} table{plural}, first at {first}"),
                    )
                    .with_format(FileFormat::Pptx)
                    .with_property_wire("table"),
                );
            }
        }
    }
}

/// Whether a new slide takes this table alone.
#[cold]
fn alone(items: &mut [BatchItem<'static>], add: Option<usize>) -> bool {
    let Some(at) = add else { return false };
    let mut slide = BatchItem::new("add");
    slide.parent = Some("/".into());
    slide.kind = Some("slide".into());
    slide.props = Some(Props::new().with(Key::wire("layout"), "Blank"));
    let mut table = std::mem::take(&mut items[at]);
    let parent = table.parent.replace("/slide[1]".into());
    let mut both = vec![slide, table];
    let mut refused = None;
    trial::settle(
        FileFormat::Pptx,
        &mut both,
        &mut vec![0, 1],
        true,
        &|items| history::weigh(items, false, true),
        &mut |_, _, item| refused = Some(item),
    );
    let fits = refused.is_none();
    if let Some(mut table) = refused.or_else(|| both.pop()) {
        table.parent = parent;
        items[at] = table;
    }
    fits
}

/// The items that do not belong to a table.
pub(super) fn others<'a>(
    items: &'a [BatchItem<'static>],
) -> impl Iterator<Item = &'a BatchItem<'static>> {
    let table = |item: &BatchItem<'_>| item.kind.as_deref() == Some("table");
    items
        .iter()
        .filter(move |item| !table(item) && !is_description(item))
}

/// A table has one more item only for its description.
fn is_description(item: &BatchItem<'_>) -> bool {
    let path = item.path.as_deref();
    item.kind.is_none() && path.is_some_and(|path| path.contains("/table["))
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

impl Entry {
    fn stage(&mut self, out: &mut Out, node: &Node<'_>, slide: &str) -> Option<()> {
        // Many tables have texts that `data` cannot spell. Reading all of the
        // properties costs much more.
        let pptx = node.as_pptx()?;
        let data = pptx.table_text()?;
        let mut add = out
            .props(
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
            )
            .ok()?;
        pptx.table_data(&mut add, data)?;
        let index = pptx.dump_table_index()?;
        self.loss.style = index
            .properties()
            .ok()?
            .is_some_and(|p| p.style_id.is_some())
            && add.get(Key::wire("style")).is_none();
        self.loss.heights =
            add.get(Key::wire("rowHeight")).is_none() && index.row_count().ok()? > 1;
        self.loss.inspect(index.frame_reader().ok()?);
        let frame = pptx.shape()?.view();
        self.loss.frame |= frame.name().is_none_or(str::is_empty)
            || frame.transform().ok()?.is_some_and(|t| {
                t.flip_horizontal() || t.flip_vertical() || t.rotation().value() != 0
            });
        if frame.name().is_some_and(|name| !fits_attribute(name)) {
            self.loss.frame = true;
            add = add
                .into_iter()
                .filter(|(key, _)| key.as_str() != "name")
                .collect();
        }
        let alt = frame.description().ok()?;
        self.add = Some(out.items.len());
        out.add(slide, ElementKind::Table, add);
        if let Some(alt) = alt.filter(|s| !s.is_empty()) {
            if fits_attribute(&alt) {
                out.set(
                    &self.path,
                    Props::new().with(Key::wire("alt"), alt.into_owned()),
                );
            } else {
                self.loss.alt = true;
            }
        }
        Some(())
    }
}

// OPC checks the encoded value. Both frame setters use DrawingML's
// double-quoted attribute spelling, even for single-quoted source XML.
fn fits_attribute(value: &str) -> bool {
    let limit = litchi_opc::SourceLimits::default().max_xml_attribute_bytes();
    value.len() <= limit / 6 || litchi_drawingml::lexical::escape_attribute(value).len() <= limit
}

impl Loss {
    // Inspect the entire graphic frame. A table's visibility and click
    // actions live outside the grid. Keep looking for merges after the
    // first formatting loss, and for frame properties after the table.
    fn inspect(&mut self, mut reader: quick_xml::NsReader<&[u8]>) {
        let mut stack: Vec<quick_xml::events::BytesStart<'_>> = Vec::new();
        let mut grid = None;
        loop {
            let Ok((namespace, event)) = reader.read_resolved_event() else {
                self.frame = true;
                break;
            };
            let open = matches!(event, Event::Start(_));
            let tag = match event {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::End(_) => {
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
            let parent = stack.last().map(|t| t.local_name());
            let allowed = attributes(
                namespace,
                parent.as_ref().map_or(b"", |n| n.as_ref()),
                name.as_ref(),
            );
            let mut lost = allowed.is_none();
            for attr in tag.checked_attributes() {
                let Ok(attr) = attr else {
                    lost = true;
                    continue;
                };
                let key = attr.key.as_ref();
                if key == b"xmlns" || key.starts_with(b"xmlns:") {
                    continue;
                }
                match (name.as_ref(), key) {
                    (b"tc", b"gridSpan" | b"rowSpan") => self.merges |= attr.value.as_ref() != b"1",
                    (b"tc", b"hMerge" | b"vMerge") => {
                        self.merges |= !matches!(attr.value.as_ref(), b"0" | b"false" | b"off");
                    },
                    _ => lost |= !allowed.unwrap_or_default().contains(&key),
                }
            }
            if grid.is_some() {
                self.formatting |= lost;
            } else {
                self.frame |= lost;
            }
            if open {
                stack.push(tag);
            }
        }
    }
}

// Only the structure emitted by table add, its description and style edits,
// and inert producer metadata can pass without an omission warning. Check the
// parent too, e.g. a text run in a field is not an ordinary paragraph run.
fn attributes(
    namespace: quick_xml::name::ResolveResult<'_>,
    parent: &[u8],
    name: &[u8],
) -> Option<&'static [&'static [u8]]> {
    use litchi_ooxml_common::xml::{DRAWINGML_NAMESPACE, STRICT_DRAWINGML_NAMESPACE};
    let quick_xml::name::ResolveResult::Bound(ns) = namespace else {
        return None;
    };
    Some(match ns.as_ref() {
        DRAWINGML_NAMESPACE | STRICT_DRAWINGML_NAMESPACE => match (parent, name) {
            (b"graphicFrame", b"graphic")
            | (b"graphicData", b"tbl")
            | (b"tbl", b"tblGrid")
            | (b"tblPr", b"tableStyleId")
            | (b"tr", b"tc")
            | (b"tc", b"txBody" | b"tcPr")
            | (b"txBody", b"bodyPr" | b"lstStyle" | b"p")
            | (b"p", b"pPr" | b"r")
            | (b"pPr", b"tabLst")
            | (b"cNvPr" | b"gridCol" | b"tr", b"extLst") => &[],
            (b"graphic", b"graphicData") | (b"extLst", b"ext") => &[b"uri"],
            (b"xfrm", b"off") => &[b"x", b"y"],
            (b"xfrm", b"ext") => &[b"cx", b"cy"],
            (b"cNvGraphicFramePr", b"graphicFrameLocks") => &[b"noGrp"],
            (b"tbl", b"tblPr") => &[
                b"firstRow",
                b"lastRow",
                b"firstCol",
                b"lastCol",
                b"bandRow",
                b"bandCol",
            ],
            (b"tblGrid", b"gridCol") => &[b"w"],
            (b"tbl", b"tr") => &[b"h"],
            (b"r", b"t") => &[b"xml:space"],
            (b"r", b"rPr") | (b"p", b"endParaRPr") | (b"pPr", b"defRPr") => &[
                b"lang",
                b"altLang",
                b"noProof",
                b"dirty",
                b"err",
                b"smtClean",
            ],
            _ => return None,
        },
        b"http://schemas.openxmlformats.org/presentationml/2006/main"
        | b"http://purl.oclc.org/ooxml/presentationml/main" => match (parent, name) {
            (b"", b"graphicFrame")
            | (b"graphicFrame", b"nvGraphicFramePr")
            | (b"nvGraphicFramePr", b"cNvGraphicFramePr" | b"nvPr")
            | (b"nvPr", b"extLst") => &[],
            (b"nvGraphicFramePr", b"cNvPr") => &[b"id", b"name", b"descr"],
            (b"graphicFrame", b"xfrm") => &[b"rot", b"flipH", b"flipV"],
            (b"nvPr", b"ph") => &[b"idx"],
            (b"extLst", b"ext") => &[b"uri"],
            _ => return None,
        },
        // PowerPoint assigns these identities to plain tables when saving.
        b"http://schemas.microsoft.com/office/drawing/2014/main" if parent == b"ext" => {
            match name {
                b"creationId" => &[b"id"],
                b"rowId" | b"colId" => &[b"val"],
                _ => return None,
            }
        },
        b"http://schemas.microsoft.com/office/powerpoint/2010/main"
            if parent == b"ext" && name == b"modId" =>
        {
            &[b"val"]
        },
        _ => return None,
    })
}
