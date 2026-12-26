//! Track table omissions by source path, independent of replay ordinals.
use super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, history};
use crate::{Key, Props};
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
        let pptx = node.as_pptx()?;
        pptx.table_data(&mut add)?;
        let index = pptx.dump_table_index()?;
        self.loss.style = index
            .properties()
            .ok()?
            .is_some_and(|p| p.style_id.is_some())
            && add.get(Key::wire("style")).is_none();
        self.loss.heights =
            add.get(Key::wire("rowHeight")).is_none() && index.row_count().ok()? > 1;
        self.loss.inspect(index.xml().ok()?);
        let frame = pptx.shape()?.view();
        self.loss.frame = frame.name().is_none_or(str::is_empty)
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
    // Look only for authored marks. Empty property tags and paragraph
    // terminators are also present in a plain table produced by add.
    fn inspect(&mut self, xml: &[u8]) {
        let mut reader = quick_xml::Reader::from_reader(xml);
        let mut properties = false;
        while let Ok(event) = reader.read_event() {
            let tag = match event {
                Event::Start(ref tag) | Event::Empty(ref tag) => tag,
                Event::Eof => break,
                Event::End(_) => {
                    properties = false;
                    continue;
                },
                _ => continue,
            };
            self.formatting |= properties;
            properties = false;
            match tag.local_name().as_ref() {
                b"tc" => {
                    for a in tag.attributes().flatten() {
                        self.merges |= match a.key.as_ref() {
                            b"gridSpan" | b"rowSpan" => a.value.as_ref() != b"1",
                            b"hMerge" | b"vMerge" => matches!(a.value.as_ref(), b"true" | b"1"),
                            _ => false,
                        };
                    }
                },
                b"rPr" | b"pPr" | b"tcPr" | b"bodyPr" | b"endParaRPr" | b"defRPr" => {
                    properties = matches!(event, Event::Start(_));
                    self.formatting |= tag
                        .attributes()
                        .flatten()
                        .any(|a| !a.key.as_ref().starts_with(b"xmlns"));
                },
                _ => {},
            }
            if self.formatting && self.merges {
                break;
            }
        }
    }
}
