//! Locate direct extension owners by namespace and splice only requested fields.
use std::collections::HashMap;
use std::ops::Range;

use litchi_ooxml_common::xml::unqualified_attribute_value;
use quick_xml::{NsReader, events::Event, name::ResolveResult};

use super::{
    Axis, COLLECTION, DataBarStyle, Plan, Result, Rgb, X14, extension, generate_guid_braced, link,
    package, unsupported,
};
use crate::part_edit::WorksheetLayout;

type Edits = Vec<(Range<usize>, String)>;

fn string(bytes: Vec<u8>) -> Result<String> {
    String::from_utf8(bytes).map_err(|_| unsupported())
}

fn list(prefix: &str, contents: &str) -> String {
    format!("<{prefix}extLst>{contents}</{prefix}extLst>")
}

pub(super) fn splice(xml: &[u8], plan: &Plan, count: usize) -> Result<Vec<u8>> {
    let layout = WorksheetLayout::scan(xml)?;
    let prefix = &layout.prefix;
    let ns = if layout.strict {
        package::STRICT
    } else {
        package::CORE
    };
    let mut links = HashMap::new();
    let mut updates = HashMap::new();
    let mut cores = String::new();
    let mut extensions = String::new();
    package::validate_authored(&plan.core[plan.original..], count)?;
    for (index, group) in plan.core.iter().enumerate() {
        for rule in &group.rules {
            let Some(priority) = rule.priority else {
                continue;
            };
            let Some(&after) = plan.changes.get(&priority) else {
                continue;
            };
            if let Some((id, before)) = plan.links.get(&priority) {
                if *before != after {
                    updates.insert(id.as_str(), (*before, after));
                }
                continue;
            }
            let id = generate_guid_braced();
            extensions.push_str(&extension(group, &id, after)?);
            let binding = link(prefix, &id);
            if index < plan.original {
                links.insert(priority, binding);
            } else {
                let raw = package::write_collections(std::slice::from_ref(group), ns)?;
                let mut text = string(package::in_root_prefix(&raw, ns, prefix.as_bytes()))?;
                let close = text
                    .rfind(&format!("</{prefix}cfRule>"))
                    .ok_or_else(unsupported)?;
                text.insert_str(close, &list(prefix, &binding));
                cores.push_str(&text);
            }
        }
    }
    let mut edits = Vec::new();
    if !cores.is_empty() {
        let at = layout.insertion("conditionalFormatting");
        edits.push((at..at, cores));
    }
    let mut reader = NsReader::from_reader(xml);
    let mut path = Vec::new();
    let mut collection = None;
    let mut sheet_list = None;
    let mut pending = None;
    let mut update = None;
    let mut colors = None;
    loop {
        let start = reader.buffer_position() as usize;
        let decoder = reader.decoder();
        let (ns, event) = reader.read_resolved_event().map_err(|_| unsupported())?;
        let core = package::spreadsheet(&ns);
        let x14 = matches!(ns,ResolveResult::Bound(n) if n.as_ref()==X14.as_bytes());
        let end = reader.buffer_position() as usize;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = tag.local_name();
                let attr = |key: &[u8]| unqualified_attribute_value(&tag, key, decoder);
                let owner = match (path.last().copied(), name.as_ref()) {
                    (None, b"worksheet") if core => Root,
                    (Some(Root), b"conditionalFormatting") if core => Group,
                    (Some(Group), b"cfRule") if core => {
                        pending = attr(b"priority")?
                            .and_then(|n| n.parse::<i32>().ok())
                            .and_then(|n| links.remove(&n));
                        Rule
                    },
                    (Some(Root), b"extLst") if core => SheetList,
                    (Some(Rule), b"extLst") if core => RuleList,
                    (Some(SheetList), b"ext")
                        if core
                            && attr(b"uri")?
                                .is_some_and(|s| s.eq_ignore_ascii_case(COLLECTION)) =>
                    {
                        Container
                    },
                    (Some(Container), b"conditionalFormattings") if x14 => Collection,
                    (Some(Collection), b"conditionalFormatting") if x14 => ExtendedGroup,
                    (Some(ExtendedGroup), b"cfRule") if x14 => {
                        update = attr(b"id")?.and_then(|id| updates.remove(id.as_str()));
                        ExtendedRule
                    },
                    (Some(ExtendedRule), b"dataBar") if x14 => {
                        if let Some((old, new)) = update.take() {
                            colors = Some(Colors::edit(xml, start..end, old, new, &mut edits)?);
                        }
                        Bar
                    },
                    (Some(Bar), local) if x14 => {
                        if let Some(c) = &mut colors {
                            c.child(xml, local, start..end, open, &mut edits)?;
                        }
                        Other
                    },
                    _ => Other,
                };
                if open {
                    path.push(owner);
                } else if matches!(owner, SheetList | RuleList | Collection | Container) {
                    return Err(unsupported());
                }
            },
            Event::End(_) => match path.pop().ok_or_else(unsupported)? {
                RuleList => {
                    if let Some(binding) = pending.take() {
                        edits.push((start..start, binding));
                    }
                },
                Rule => {
                    if let Some(binding) = pending.take() {
                        edits.push((start..start, list(prefix, &binding)));
                    }
                },
                SheetList if sheet_list.replace(start).is_some() => return Err(unsupported()),
                Collection if collection.replace(start).is_some() => return Err(unsupported()),
                Container if collection.is_none() => return Err(unsupported()),
                Bar => {
                    if let Some(c) = colors.take() {
                        c.finish(start, &mut edits);
                    }
                },
                _ => {},
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if !updates.is_empty() || !links.is_empty() {
        return Err(unsupported());
    }
    if !extensions.is_empty() {
        if let Some(at) = collection {
            edits.push((at..at, extensions));
        } else {
            let text = format!(
                r#"<{prefix}ext uri="{COLLECTION}" xmlns:x14="{X14}"><x14:conditionalFormattings>{extensions}</x14:conditionalFormattings></{prefix}ext>"#
            );
            if let Some(at) = sheet_list {
                edits.push((at..at, text));
            } else {
                edits.push((layout.root_close..layout.root_close, list(prefix, &text)));
            }
        }
    }
    let out = crate::workbook::settings::splice(xml, edits)?;
    if out.len() > package::MAX_WORKSHEET_BYTES {
        return Err(unsupported());
    }
    Ok(out)
}

use Owner::*;
#[derive(Clone, Copy)]
enum Owner {
    Root,
    Group,
    Rule,
    RuleList,
    SheetList,
    Container,
    Collection,
    ExtendedGroup,
    ExtendedRule,
    Bar,
    Other,
}

struct Colors {
    negative: Option<Rgb>,
    axis: Option<Rgb>,
    hide: bool,
}
impl Colors {
    fn edit(
        xml: &[u8],
        span: Range<usize>,
        old: DataBarStyle,
        new: DataBarStyle,
        edits: &mut Edits,
    ) -> Result<Self> {
        let mut attrs = Vec::new();
        if old.position != new.position
            && let Some(v) = new.position
        {
            attrs.push(("axisPosition", Some(v.as_str().to_owned())));
        }
        if old.direction != new.direction
            && let Some(v) = new.direction
        {
            attrs.push(("direction", Some(v.as_str().to_owned())));
        }
        if old.negative.is_none() && new.negative.is_some() {
            attrs.push(("negativeBarColorSameAsPositive", Some("0".to_owned())));
        }
        if !attrs.is_empty() {
            edits.push((
                span.clone(),
                string(crate::sheet::settings::attrs(&xml[span], &attrs)?)?,
            ));
        }
        Ok(Self {
            negative: new.negative.filter(|_| new.negative != old.negative),
            axis: new.axis.filter(|_| new.axis != old.axis),
            hide: new.position == Some(Axis::None) && old.position != new.position,
        })
    }
    fn child(
        &mut self,
        xml: &[u8],
        name: &[u8],
        span: Range<usize>,
        open: bool,
        edits: &mut Edits,
    ) -> Result<()> {
        if matches!(name, b"negativeBorderColor" | b"axisColor" | b"extLst") {
            insert(span.start, "negativeFillColor", self.negative.take(), edits);
        }
        if name == b"extLst" {
            insert(span.start, "axisColor", self.axis.take(), edits);
        }
        let rgb = match name {
            b"negativeFillColor" => self.negative.take(),
            b"axisColor" if self.hide => {
                if open {
                    return Err(unsupported());
                }
                edits.push((span, String::new()));
                return Ok(());
            },
            b"axisColor" => self.axis.take(),
            _ => None,
        };
        if let Some(rgb) = rgb {
            let changes = [
                ("rgb", Some(rgb.to_string())),
                ("theme", None),
                ("indexed", None),
                ("auto", None),
                ("tint", None),
            ];
            edits.push((
                span.clone(),
                string(crate::sheet::settings::attrs(&xml[span], &changes)?)?,
            ));
        }
        Ok(())
    }
    fn finish(self, at: usize, edits: &mut Edits) {
        insert(at, "negativeFillColor", self.negative, edits);
        insert(at, "axisColor", self.axis, edits);
    }
}
fn insert(at: usize, name: &str, rgb: Option<Rgb>, edits: &mut Edits) {
    if let Some(rgb) = rgb {
        edits.push((
            at..at,
            format!(r#"<x14:{name} xmlns:x14="{X14}" rgb="{rgb}"/>"#),
        ));
    }
}
