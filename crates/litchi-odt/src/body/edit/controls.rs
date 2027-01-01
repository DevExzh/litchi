//! Writer form definitions and inline content controls, indexed only on demand.

use super::{Body, Kind, NodeId, Ns, Result, direct_children, invalid, xml};
use std::ops::Range;

mod write;
pub use write::{Update, Value};

/// Byte positions from the structural pass. A form definition and its drawing
/// may occur in different orders and in different paragraphs.
#[derive(Clone, Copy, Debug)]
pub(in crate::body) struct Source {
    pub parent: NodeId,
    pub start: u32,
    pub open_end: u32,
    pub close: u32,
    pub end: u32,
}

impl Source {
    fn range(self) -> Range<usize> {
        self.start as usize..self.end as usize
    }

    fn tag(self, xml: &str) -> &str {
        &xml[self.start as usize..self.open_end as usize]
    }
}

/// A control in document order, with the current value separate from the
/// reset defaults Writer stores alongside it.
#[derive(Debug)]
pub struct Control {
    source: Source,
    anchor: Option<Range<usize>>,
    referenced: bool,
    editable: bool,
    display: Range<usize>,
    options: Vec<Range<usize>>,
    id: Option<String>,
    pub kind: &'static str,
    pub name: Option<String>,
    pub tag: Option<String>,
    pub text: String,
    pub checked: Option<bool>,
    pub items: Vec<String>,
    pub values: Vec<String>,
    pub result: Option<usize>,
    pub lock: Option<String>,
    pub placeholder: bool,
}

impl<'a> Body<'a> {
    /// Whether a dump should warn about omitted interactive controls.
    pub fn has_controls(self) -> bool {
        !self.tree.controls.is_empty()
    }

    /// Control indices belonging to the root or to one paragraph.
    #[inline(never)]
    pub fn control_range(self, parent: NodeId) -> Result<Range<usize>> {
        let all = self.controls()?;
        let start = all.partition_point(|c| c.source.parent < parent);
        Ok(start..start + all[start..].partition_point(|c| c.source.parent == parent))
    }

    /// Whether a drawing that the index skips shows the form control at `range`.
    fn drawn_elsewhere(self, range: &Range<usize>) -> bool {
        let (xml, p) = (self.content(), self.prefixes());
        let Some(end) = xml::tag_end(xml.as_bytes(), range.start) else {
            return false;
        };
        let tag = &xml[range.start..end];
        let id = xml::attribute(tag, p, Ns::Form, "id")
            .or_else(|| xml::attribute(tag, p, Ns::Xml, "id"));
        id.is_some()
            && xml.match_indices(":control").any(|(at, name)| {
                if !xml.as_bytes()[at + name.len()..]
                    .first()
                    .is_some_and(u8::is_ascii_whitespace)
                {
                    return false;
                }
                let start = xml[..at].rfind('<').unwrap_or(at);
                xml::tag_end(xml.as_bytes(), start).is_some_and(|end| {
                    xml::attribute(&xml[start..end], p, Ns::Draw, "control") == id
                })
            })
    }

    /// The controls of this body, grouped by parent.
    pub fn controls(self) -> Result<&'a [Control]> {
        if !self.has_controls() {
            return Ok(&[]);
        }
        let cache = &self.tree.control_values;
        if let Some(controls) = cache.get() {
            return Ok(controls);
        }
        let controls = read(self)?;
        Ok(cache.get_or_init(|| controls))
    }
}

// Avoid inlining the entity decoder and disposal of an owned value at
// each of the many boolean attributes a control may carry.
#[inline(never)]
fn flag(tag: &str, p: &xml::Prefixes, ns: Ns, key: &str) -> bool {
    matches!(
        xml::attribute(tag, p, ns, key).as_deref(),
        Some("true" | "1")
    )
}

#[inline(never)]
fn string(tag: &str, p: &xml::Prefixes, ns: Ns, key: &str) -> Option<String> {
    xml::attribute(tag, p, ns, key).map(Into::into)
}

fn read(body: Body<'_>) -> Result<Vec<Control>> {
    let p = body.prefixes();
    let xml = body.content();
    let mut controls: Vec<Control> = Vec::new();
    let mut ids = std::collections::HashMap::new();
    for &source in &body.tree.controls {
        let tag = source.tag(xml);
        let Some((ns, local)) = p.resolve(xml::tag_name(tag).as_bytes()) else {
            continue;
        };
        let attr = |key| xml::attribute(tag, p, ns, key);
        let yes = |key| flag(tag, p, ns, key);
        let inline = ns == Ns::Loext;
        let kind = match (ns, local) {
            (Ns::Form, b"text" | b"textarea") => "text",
            (Ns::Form, b"checkbox") => "checkbox",
            (Ns::Form, b"listbox" | b"combobox") => "dropdown",
            (Ns::Loext, _) if yes("checkbox") => "checkbox",
            (Ns::Loext, _) if yes("dropdown") => "dropdown",
            (Ns::Loext, _) if yes("combobox") => "combobox",
            (Ns::Loext, _) if yes("plain-text") => "text",
            (Ns::Loext, _) if yes("date") => "date",
            (Ns::Loext, _) if yes("picture") => "picture",
            (Ns::Loext, _) => "richtext",
            _ => continue,
        };
        let mut c = Control {
            source,
            kind,
            anchor: None,
            referenced: false,
            id: if inline {
                string(tag, p, ns, "id")
            } else {
                None
            },
            name: string(tag, p, ns, if inline { "alias" } else { "name" }),
            tag: string(tag, p, ns, "tag"),
            lock: string(tag, p, ns, "lock"),
            placeholder: yes("showing-place-holder"),
            text: String::new(),
            checked: None,
            items: Vec::new(),
            values: Vec::new(),
            result: None,
            options: Vec::new(),
            display: source.open_end as usize..source.close as usize,
            editable: !yes("readonly")
                && !yes("disabled")
                && !yes("multiple")
                && attr("data-field").is_none()
                && attr("list-source").is_none(),
        };
        if !inline {
            let id = attr("id");
            let xml_id = xml::attribute(tag, p, Ns::Xml, "id");
            c.referenced = id.is_some() && xml_id.is_some() && id != xml_id;
            if let Some(key) = id.or(xml_id)
                && let Some(previous) = ids.insert(key.into_owned(), controls.len())
            {
                c.referenced = true;
                controls[previous].referenced = true;
            }
        }
        if kind == "checkbox" {
            c.checked = if inline {
                Some(yes("checked"))
            } else {
                match attr("current-state").as_deref() {
                    Some("checked") => Some(true),
                    None | Some("unchecked") => Some(false),
                    _ => None,
                }
            };
        }
        if inline || kind == "dropdown" {
            c.read_items(body)?;
        }
        c.text = if inline {
            crate::body::text::text_of(p, Kind::Span, &xml[c.display.clone()])?
        } else if local == b"listbox" {
            c.result.map(|i| c.items[i].clone()).unwrap_or_default()
        } else {
            string(tag, p, ns, "current-value").unwrap_or_default()
        };
        if kind == "dropdown" && local == b"combobox" {
            c.result = c.items.iter().position(|s| s == &c.text);
        }
        if inline {
            let display = &xml[c.display.clone()];
            c.editable &= !display.contains("<!--") && !display.contains("<?");
        }
        controls.push(c);
    }
    for &source in &body.tree.controls {
        let tag = source.tag(xml);
        if p.is(xml::tag_name(tag).as_bytes(), Ns::Draw, "control")
            && let Some(id) = xml::attribute(tag, p, Ns::Draw, "control")
            && let Some(&i) = ids.get(id.as_ref())
        {
            let c = &mut controls[i];
            c.referenced |= c.anchor.replace(source.range()).is_some();
        }
        if let Some(ids_for) = xml::attribute(tag, p, Ns::Form, "for") {
            for key in ids_for.split_whitespace() {
                if let Some(&i) = ids.get(key) {
                    controls[i].referenced = true;
                }
            }
        }
    }
    // Paragraphs can nest in notes. Preserve source order within each owner.
    if !controls.is_sorted_by_key(|c| c.source.parent) {
        litchi_core::private::sort_by_key(&mut controls, |c| c.source.parent);
    }
    Ok(controls)
}

impl Control {
    /// Form field name or Writer's optional native content control identifier.
    pub fn identity(&self) -> Option<&str> {
        if self.source.parent == NodeId::BODY {
            self.name.as_deref()
        } else {
            self.id.as_deref()
        }
    }

    fn read_items(&mut self, body: Body<'_>) -> Result<()> {
        let p = body.prefixes();
        let xml = body.content();
        let start = self.display.start;
        let mut selected = 0;
        for (name, range) in direct_children(&xml[self.display.clone()])? {
            let range = start + range.start..start + range.end;
            let end = xml::tag_end(xml.as_bytes(), range.start)
                .ok_or_else(|| invalid("missing control item tag"))?;
            let raw = &xml[range.start..end];
            let Some((ns, local)) = p.resolve(name.as_bytes()) else {
                self.editable = false;
                continue;
            };
            let attr = |key| xml::attribute(raw, p, ns, key);
            match (ns, local) {
                (Ns::Loext, b"list-item") if self.source.parent != NodeId::BODY => {
                    self.editable &= xml[self.display.start..range.start].trim().is_empty();
                    self.display.start = range.end;
                    let value = attr("value").unwrap_or_default();
                    self.items.push(
                        attr("display-text")
                            .filter(|s| !s.is_empty())
                            .unwrap_or_else(|| value.clone())
                            .into_owned(),
                    );
                    self.values.push(value.into_owned());
                },
                (Ns::Form, b"option" | b"item") if self.source.parent == NodeId::BODY => {
                    if flag(raw, p, ns, "current-selected") {
                        selected += 1;
                        self.editable &= selected == 1;
                        self.result = (selected == 1).then_some(self.items.len());
                    }
                    self.items
                        .push(string(raw, p, ns, "label").unwrap_or_default());
                    if local == b"option" {
                        self.options.push(range.start..end);
                    }
                },
                (Ns::Text, b"span") if range == self.display && !raw.ends_with("/>") => {
                    // Writer may wrap the entire display in one styled run.
                    // Keep that run and its attributes in place.
                    let close = xml[range.clone()]
                        .rfind('<')
                        .ok_or_else(|| invalid("missing control span end"))?;
                    let inner = end..range.start + close;
                    if xml[inner.clone()].contains('<') {
                        self.editable &=
                            direct_children(&xml[inner.clone()])?
                                .iter()
                                .all(|(name, _)| {
                                    matches!(
                                        p.resolve(name.as_bytes()),
                                        Some((Ns::Text, b"s" | b"tab" | b"line-break"))
                                    )
                                });
                    }
                    self.display = inner;
                },
                (Ns::Text, b"s" | b"tab" | b"line-break") if raw.ends_with("/>") => {},
                _ if self.source.parent != NodeId::BODY => self.editable = false,
                _ => {},
            }
        }
        Ok(())
    }
}
