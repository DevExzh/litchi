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
        keep: Vec<bool>,
        independent: bool,
    ) -> Option<Vec<bool>> {
        if self.is_empty() {
            return None;
        }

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
    // Even an empty grid needs a text body in each cell. Do not project
    // rich cells for a frame whose minimum markup exceeds the replay limit.
    if rows.saturating_mul(cols) > litchi_pptx::media_parts::Limits::DEFAULT.max_string_bytes / 100
    {
        return Ok(false);
    }
    let Some(grid) = table.dump_table_index() else {
        return Ok(false);
    };
    let mut data = String::new();
    let plain = flags.inspect(grid.frame_reader()?, &mut data, cols);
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
    if uniform && let Some(marked) = plain {
        if marked {
            // The frame scan proved the same single run properties in every
            // cell. Admit them once and scope the assignment to this grid.
            let Some(cell) = table.replay_cell(0, 0, &mut String::new(), loss)? else {
                return Ok(false);
            };
            out.set(&format!("{path} > tr > tc"), cell.props);
        }
        add.push(Key::wire("data"), data);
        out.add(slide, ElementKind::Table, add);
        out.items[start..].rotate_right(1);
        return Ok(true);
    }
    data.clear();
    let mut covered_until = vec![0; cols];
    for (r, row) in children(node).enumerate() {
        let row = row?;
        let tr = format!("{path}/tr[{}]", r + 1);
        if !uniform {
            let props = out.props(&row, ElementKind::Tr, Command::Set, &[])?;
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
                self.formatting |= lost;
                plain &= !lost;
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
