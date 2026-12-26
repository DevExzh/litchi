//! Add the rectangular grid, then replay cell formats and merge anchors.
use super::{
    Code, Command, ElementKind, Error, FileFormat, Node, Out, Props, Result, children, history,
};
use crate::Key;
use crate::format::pptx::fits_attribute;
use litchi_drawingml::text::body::RunKind;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;

#[derive(Default)]
pub(super) struct Tables(Vec<Entry>);

struct Entry {
    path: String,
    add: Option<usize>,
    loss: Loss,
}

#[derive(Default)]
struct Loss {
    formatting: bool,
    style: bool,
    alt: bool,
    frame: bool,
}

impl Tables {
    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn push(
        &mut self,
        out: &mut Out,
        node: &Node<'_>,
        slide: &str,
        index: usize,
        selected: &[bool],
    ) -> bool {
        let start = out.items.len();
        let mut loss = Loss::default();
        let emitted = selected.get(self.0.len()) != Some(&false)
            && write(out, node, slide, index, &mut loss).unwrap_or(false);
        if !emitted {
            out.items.truncate(start);
        }
        self.0.push(Entry {
            path: node.positional_path().to_string(),
            add: emitted.then_some(start),
            loss,
        });
        emitted
    }

    pub(super) fn select(
        &mut self,
        out: &mut Out,
        slides: &mut [history::Slide],
        effects: usize,
        independent: bool,
    ) -> Option<Vec<bool>> {
        if self.is_empty() {
            return None;
        }
        let keep = history::select(out, slides, effects);
        let first = keep.iter().position(|&k| !k)?;
        // Removing a suffix of the grids cannot change any surviving
        // table paths. Keep their assignments without another projection.
        if independent
            && !self
                .0
                .iter()
                .filter_map(|e| e.add)
                .any(|i| i > first && keep[i])
        {
            for entry in &mut self.0 {
                if entry.add.is_some_and(|i| !keep[i]) {
                    entry.add = None;
                }
            }
            let mut old = 0;
            let mut new = 0;
            for slide in slides {
                new += keep[old..slide.first].iter().filter(|&&k| k).count();
                old = slide.first;
                slide.first = new;
            }
            let mut keep = keep.into_iter();
            out.items.retain(|_| keep.next().unwrap_or_default());
            return None;
        }
        Some(
            self.0
                .iter()
                .map(|entry| entry.add.is_none_or(|i| keep[i]))
                .collect(),
        )
    }

    pub(super) fn omit_all(&mut self) {
        for entry in &mut self.0 {
            entry.add = None;
        }
    }

    pub(super) fn warn(self, out: &mut Out) {
        let mut counts = [(0usize, None); 5];
        for entry in &self.0 {
            let omitted = entry.add.is_none();
            let loss = &entry.loss;
            for (slot, lost) in
                counts
                    .iter_mut()
                    .zip([omitted, loss.formatting, loss.style, loss.alt, loss.frame])
            {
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

fn write(
    out: &mut Out,
    node: &Node<'_>,
    slide: &str,
    index: usize,
    flags: &mut Loss,
) -> Result<bool> {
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
    let Some(table) = node.as_pptx() else {
        return Ok(false);
    };
    let Some((rows, cols)) = table.replay_table(&mut add, &mut flags.style) else {
        return Ok(false);
    };
    if let Some(index) = table.dump_table_index() {
        flags.inspect(index.frame_reader()?);
    }
    let loss = &mut flags.formatting;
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
    let mut data = String::new();
    let mut covered_until = vec![0; cols];
    let max_items = crate::transaction::SemanticLimits::default().max_operations();
    let mut formats = Vec::new();
    let mut merges = Vec::new();
    let start = out.items.len();
    if let Some(shape) = table.shape()
        && let Some(alt) = shape.view().description()?
        && !alt.is_empty()
    {
        if fits_attribute(&alt) {
            out.set(&path, Props::new().with(Key::wire("alt"), alt.into_owned()));
        } else {
            flags.alt = true;
        }
    }
    for (r, row) in children(node).enumerate() {
        let row = row?;
        let tr = format!("{path}/tr[{}]", r + 1);
        if !uniform {
            let props = out.props(&row, ElementKind::Tr, Command::Set, &[])?;
            out.set(&tr, props);
        }
        for (c, cell) in children(&row).enumerate() {
            let cell = cell?;
            let tc = format!("{tr}/tc[{}]", c + 1);
            if c > 0 {
                data.push(',');
            } else if r > 0 {
                data.push(';');
            }
            let Some(source) = cell.as_pptx() else {
                return Ok(false);
            };
            let Some(cell) = source.replay_cell(&mut data, loss)? else {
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
                let (props, text) = cell.paragraph(para, loss);
                if i == 0 {
                    // Replacing the seeded paragraph's text is a separate
                    // operation from setting its indent or bullet list.
                    out.set(&path, Props::new().with(Key::wire("text"), text));
                    out.set(&path, props)
                } else {
                    out.add(
                        &tc,
                        ElementKind::Paragraph,
                        props.with(Key::wire("text"), text),
                    )
                }
                let mut n = 0;
                let mut lines = para
                    .runs
                    .split(|r| r.kind == RunKind::Break)
                    .enumerate()
                    .peekable();
                while let Some((line, runs)) = lines.next() {
                    for (j, run) in runs.iter().filter(|r| !r.text.is_empty()).enumerate() {
                        if out.items.len() > max_items {
                            return Ok(false);
                        }
                        n += 1;
                        let mut props = cell.run(run, loss);
                        if j == 0 {
                            out.set(&format!("{path}/run[{n}]"), props);
                        } else {
                            if run.text.contains(['\n', '\r']) {
                                return Ok(false);
                            }
                            props.push(Key::wire("text"), run.text.clone());
                            out.add(&path, ElementKind::Run, props);
                            if lines.peek().is_some()
                                && let Some(item) = out.items.last_mut()
                            {
                                item.before =
                                    Some(format!("{path}/linebreak[{}]", line + 1).into());
                            }
                        }
                    }
                }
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
                out.set(&tc, Props::new().with(Key::wire("text"), text));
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
        *loss = true;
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
                lost |= !allowed.unwrap_or_default().contains(&key);
            }
            if grid.is_some() {
                self.formatting |= lost;
            } else {
                self.frame |= lost;
            }
            if self.frame && self.formatting {
                break;
            }
            if open {
                stack.push(tag);
            }
        }
    }
}

// Accept the table and cell writers' markup and inert producer metadata.
// The parent distinguishes a paragraph run from the contents of a field.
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
            | (b"tc", b"txBody")
            | (b"txBody", b"lstStyle" | b"p")
            | (b"p", b"br" | b"r")
            | (b"pPr", b"lnSpc" | b"spcBef" | b"spcAft" | b"buNone")
            | (
                b"tcPr" | b"rPr" | b"lnL" | b"lnR" | b"lnT" | b"lnB" | b"lnTlToBr" | b"lnBlToTr",
                b"solidFill" | b"noFill",
            )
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
            (b"tr", b"tc") => &[b"gridSpan", b"rowSpan", b"hMerge", b"vMerge"],
            (b"tc", b"tcPr") => &[b"marL", b"marR", b"marT", b"marB", b"anchor", b"vert"],
            (b"tcPr", b"lnL" | b"lnR" | b"lnT" | b"lnB" | b"lnTlToBr" | b"lnBlToTr") => &[b"w"],
            (b"lnL" | b"lnR" | b"lnT" | b"lnB" | b"lnTlToBr" | b"lnBlToTr", b"prstDash")
            | (b"solidFill", b"srgbClr" | b"schemeClr")
            | (b"srgbClr" | b"schemeClr", b"alpha")
            | (b"lnSpc" | b"spcBef" | b"spcAft", b"spcPct" | b"spcPts") => &[b"val"],
            (b"p", b"pPr") => &[b"algn", b"lvl", b"indent", b"marL", b"marR", b"rtl"],
            (b"pPr", b"buChar") => &[b"char"],
            (b"txBody", b"bodyPr") => &[b"wrap"],
            (b"rPr", b"latin") => &[b"typeface"],
            (b"tblGrid", b"gridCol") => &[b"w"],
            (b"tbl", b"tr") => &[b"h"],
            (b"r", b"t") => &[b"xml:space"],
            (b"r", b"rPr") => &[
                b"lang",
                b"dirty",
                b"err",
                b"smtClean",
                b"b",
                b"i",
                b"sz",
                b"u",
                b"strike",
                b"baseline",
            ],
            (b"br", b"rPr") | (b"p", b"endParaRPr") | (b"pPr", b"defRPr") => {
                &[b"lang", b"dirty", b"err", b"smtClean"]
            },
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
