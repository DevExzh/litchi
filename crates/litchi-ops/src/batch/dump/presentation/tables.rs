//! Track table omissions by source path, independent of replay ordinals.
use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, history};
use crate::{Key, Props};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;

#[derive(Default)]
pub(super) struct Tables(Vec<Entry>);

struct Entry {
    path: String,
    add: Option<usize>,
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
            preceding,
            loss: Loss::default(),
        };
        entry.stage(out, node, slide);
        self.0.push(entry);
    }

    pub(super) fn finish(self, out: &mut Out, slides: &mut [history::Slide], effects: usize) {
        if self.0.is_empty() {
            return;
        }
        let mut order = vec![None; out.items.len()];
        for entry in &self.0 {
            if let Some(i) = entry.add {
                order[i] = entry.preceding;
            }
        }
        let keep = history::select(out, slides, effects, &order);
        let mut positions = slides.iter_mut();
        let (mut old, mut new, mut slide, mut table) = (0, 0, 0, 0);
        out.items.retain_mut(|item| {
            let retained = keep[old];
            old += 1;
            if !retained {
                return false;
            }
            match item.kind.as_deref() {
                Some("slide") => {
                    if let Some(pos) = positions.next() {
                        pos.first = new;
                    }
                    slide += 1;
                    table = 0;
                },
                Some("table") => {
                    table += 1;
                    if let Some(before) = order[old - 1]
                        && let Some(props) = &mut item.props
                    {
                        props.push(Key::wire("zorder"), (before + table) as i64);
                    }
                },
                // A skipped table or layout may have shifted both indices.
                None if history::table_set(item) => {
                    item.path = Some(format!("/slide[{slide}]/table[{table}]").into());
                },
                _ => {},
            }
            new += 1;
            true
        });

        let mut counts = [(0usize, None); 7];
        for entry in &self.0 {
            let omitted = entry.add.is_none_or(|i| !keep[i]);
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
