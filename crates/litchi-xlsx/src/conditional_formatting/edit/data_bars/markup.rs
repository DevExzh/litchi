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
    let mark = litchi_core::xml::ReaderOrigin::of(xml).skipped();
    let xml = &xml[mark..];
    let layout = WorksheetLayout::scan(xml)?;
    let prefix = &layout.prefix;
    let ns = if layout.strict {
        package::STRICT
    } else {
        package::CORE
    };
    // Links to add to classic rules, by position of the bar, and bars to
    // change, by extension id.
    let mut links = vec![None; plan.bars.len()];
    let mut updates = HashMap::<&str, usize>::new();
    let mut waiting = 0;
    let mut cores = String::new();
    let mut extensions = String::new();
    package::validate_authored(&plan.core[plan.original..], count)?;
    for (index, group) in plan.core.iter().enumerate() {
        for rule in &group.rules {
            let Some(priority) = rule.priority else {
                continue;
            };
            let Some(at) = plan.position(priority) else {
                continue;
            };
            let binding = &plan.bars[at];
            let Some(after) = binding.staged else {
                continue;
            };
            if let Some(before) = binding.original {
                if before != after {
                    updates.insert(rule.extension_id.as_deref().ok_or_else(unsupported)?, at);
                    waiting += 1;
                }
                continue;
            }
            let id = generate_guid_braced();
            extensions.push_str(&extension(group, &id, after)?);
            // [MS-XLSX] 2.6.30 requires a 10–90 fallback for a 0–100 extension.
            let bar = super::bar(rule)?;
            let full = (bar.min_length, bar.max_length) == (0, 100);
            let binding = link(prefix, &id);
            if index < plan.original {
                links[at] = Some((binding, full));
                waiting += 1;
            } else {
                let mut fallback;
                let mut base = group;
                if full {
                    fallback = group.clone();
                    if let Some(crate::conditional_formatting::Payload::DataBar(bar)) =
                        &mut fallback.rules[0].payload
                    {
                        (bar.min_length, bar.max_length) = (10, 90);
                    }
                    base = &fallback;
                }
                let raw = package::write_collections(std::slice::from_ref(base), ns)?;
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
    if mark != 0 {
        edits.push((0..0, "\u{feff}".into()));
    }
    if !cores.is_empty() {
        let at = layout.insertion("conditionalFormatting");
        edits.push((at..at, cores));
    }
    let mut reader = NsReader::from_reader(xml);
    let mut path = Vec::new();
    let mut collections = Vec::new();
    let mut sheet_lists = Vec::new();
    let mut containers = 0;
    let mut link_owner = None;
    let mut linked = false;
    let mut pending = None;
    let mut update = None;
    let mut colors = None;
    loop {
        let start = reader.buffer_position() as usize;
        let decoder = reader.decoder();
        let (ns, event) = reader.read_resolved_event().map_err(|_| unsupported())?;
        let core = package::spreadsheet(&ns);
        let x14 = matches!(ns, ResolveResult::Bound(n) if n.as_ref() == X14.as_bytes());
        let end = reader.buffer_position() as usize;
        let open = matches!(event, Event::Start(_));
        let (owner, slot) = match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = tag.local_name();
                let attr = |key: &[u8]| unqualified_attribute_value(&tag, key, decoder);
                let owner = match (path.last().copied(), name.as_ref()) {
                    (None, b"worksheet") if core => Root,
                    (Some(Root), b"conditionalFormatting") if core => Group,
                    (Some(Group), b"cfRule") if core => {
                        let at = attr(b"priority")?
                            .and_then(|n| n.parse().ok())
                            .and_then(|n| plan.position(n));
                        pending = at.and_then(|n| links[n].take());
                        link_owner = at
                            .map(|n| &plan.bars[n])
                            .filter(|b| b.original.is_some() && b.staged.is_some());
                        Rule
                    },
                    (Some(Rule), b"dataBar") if core && matches!(pending, Some((_, true))) => {
                        // The classic lengths default to 10 and 90.
                        let tag = crate::sheet::settings::attrs(
                            &xml[start..end],
                            &[("minLength", None), ("maxLength", None)],
                        )?;
                        edits.push((start..end, string(tag)?));
                        Other
                    },
                    (Some(Root), b"extLst") if core => SheetList,
                    (Some(Rule), b"extLst") if core => RuleList,
                    (Some(RuleList), b"ext")
                        if core
                            && link_owner.is_some()
                            && attr(b"uri")?
                                .is_some_and(|s| s.eq_ignore_ascii_case(super::LINK)) =>
                    {
                        Link
                    },
                    (Some(Link), b"id") if x14 => {
                        if linked {
                            return Err(unsupported());
                        }
                        linked = true;
                        Other
                    },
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
                        update = attr(b"id")?.and_then(|id| updates.get(id.as_str()).copied());
                        ExtendedRule
                    },
                    (Some(ExtendedRule), b"dataBar") if x14 => {
                        if let Some(bar) = update.take().map(|n: usize| &plan.bars[n])
                            && let (Some(old), Some(new)) = (bar.original, bar.staged)
                        {
                            waiting -= 1;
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
                    continue;
                }
                if !matches!(owner, SheetList | RuleList | Collection | Container) {
                    continue;
                }
                (
                    owner,
                    Slot {
                        at: end - 2,
                        close: Some(string(tag.name().as_ref().to_vec())?),
                    },
                )
            },
            Event::End(_) => (
                path.pop().ok_or_else(unsupported)?,
                Slot {
                    at: start,
                    close: None,
                },
            ),
            Event::Eof => break,
            _ => continue,
        };
        match owner {
            RuleList => {
                if let Some((binding, _)) = pending.take() {
                    waiting -= 1;
                    slot.insert(binding, &mut edits);
                }
            },
            Rule => {
                if link_owner.take().is_some() && !std::mem::take(&mut linked) {
                    return Err(unsupported());
                }
                if let Some((binding, _)) = pending.take() {
                    waiting -= 1;
                    slot.insert(list(prefix, &binding), &mut edits);
                }
            },
            SheetList => sheet_lists.push(slot),
            Collection => collections.push(slot),
            Container => containers += 1,
            Bar => {
                if let Some(c) = colors.take() {
                    c.finish(start, &mut edits);
                }
            },
            _ => {},
        }
    }
    if waiting != 0 {
        return Err(unsupported());
    }
    if !extensions.is_empty() {
        // Only a new extension needs one unambiguous place.
        if collections.len() != containers || containers > 1 || sheet_lists.len() > 1 {
            return Err(unsupported());
        }
        if let Some(slot) = collections.pop() {
            slot.insert(extensions, &mut edits);
        } else {
            let text = format!(
                r#"<{prefix}ext uri="{COLLECTION}" xmlns:x14="{X14}"><x14:conditionalFormattings>{extensions}</x14:conditionalFormattings></{prefix}ext>"#
            );
            if let Some(slot) = sheet_lists.pop() {
                slot.insert(text, &mut edits);
            } else {
                edits.push((layout.root_close..layout.root_close, list(prefix, &text)));
            }
        }
    }
    let mut out = crate::workbook::settings::splice(xml, edits)?;
    // The history is charged for the capacity.
    out.shrink_to_fit();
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
    Link,
    SheetList,
    Container,
    Collection,
    ExtendedGroup,
    ExtendedRule,
    Bar,
    Other,
}

// Insert before an end tag, or expand a self-closing extension list.
struct Slot {
    at: usize,
    close: Option<String>,
}

impl Slot {
    fn insert(self, text: String, edits: &mut Edits) {
        let at = self.at;
        if let Some(name) = self.close {
            edits.push((at..at + 2, format!(">{text}</{name}>")));
        } else {
            edits.push((at..at, text));
        }
    }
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
        // A new negative color has no effect while this flag is on.
        const SAME: &str = "negativeBarColorSameAsPositive";
        if old.negative != new.negative
            && memchr::memmem::find(&xml[span.clone()], SAME.as_bytes()).is_some()
        {
            attrs.push((SAME, None));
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
