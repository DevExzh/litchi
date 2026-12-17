//! Resolve physical tags before comparing values, even for no-op edits.

use super::{Edits, PageMargin, Result, SheetLayout, ambiguous, guard, splice};
use crate::part_edit::WORKSHEET_CHILDREN;
use crate::raw::namespace::{SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE};
use litchi_core::xml::ReaderOrigin;
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::{Namespace, ResolveResult},
};

const VIEW: [&str; 3] = ["rightToLeft", "showGridLines", "showRowColHeaders"];
const PROTECT: [&str; 5] = ["sheet", "formatCells", "insertRows", "sort", "autoFilter"];
const MARGINS: [&str; 6] = ["left", "right", "top", "bottom", "header", "footer"];
const DEFAULTS: [f64; 6] = [0.7, 0.7, 0.75, 0.75, 0.3, 0.3];

#[derive(Default)]
struct Layout<'a> {
    prefix: String,
    view: Option<Tag<'a>>,
    protection: Option<Tag<'a>>,
    margins: Option<Tag<'a>>,
    insert: [Option<usize>; 3],
}

struct Tag<'a> {
    at: usize,
    tag: BytesStart<'a>,
}

fn rank(name: &[u8]) -> Option<usize> {
    WORKSHEET_CHILDREN.iter().position(|&known| known == name)
}

// Walk the original bytes, before MCE processing or extension filtering.
// A matching local name anywhere outside the one direct path is unsafe.
fn resolve(xml: &[u8]) -> Result<Layout<'_>> {
    let mut layout = Layout::default();
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut ns = None;
    let mut depth = 0usize;
    let mut views = false;
    let mut data = false;
    let mut previous = None;
    let ranks = [b"sheetViews".as_slice(), b"sheetProtection", b"pageMargins"].map(rank);
    loop {
        let at = origin
            .offset(reader.buffer_position())
            .ok_or_else(ambiguous)?;
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let local = tag.local_name();
                let name = local.as_ref();
                let uri = match binding {
                    ResolveResult::Bound(Namespace(SPREADSHEETML_NAMESPACE)) => {
                        Some(SPREADSHEETML_NAMESPACE)
                    },
                    ResolveResult::Bound(Namespace(STRICT_SPREADSHEETML_NAMESPACE)) => {
                        Some(STRICT_SPREADSHEETML_NAMESPACE)
                    },
                    _ => None,
                };
                if depth <= 1 || views {
                    guard::direct(&tag)?;
                    if uri != ns && depth != 0 {
                        return Err(ambiguous());
                    }
                }
                if depth == 0 {
                    if ns.is_some() || uri.is_none() || !start || name != b"worksheet" {
                        return Err(ambiguous());
                    }
                    ns = uri;
                    if let Some(p) = tag.name().prefix() {
                        layout.prefix = format!(
                            "{}:",
                            std::str::from_utf8(p.as_ref()).map_err(|_| ambiguous())?
                        );
                    }
                } else if depth == 1 {
                    let order = rank(name).ok_or_else(ambiguous)?;
                    if previous.is_some_and(|n| {
                        order < n
                            || (order == n && !matches!(name, b"conditionalFormatting" | b"cols"))
                    }) {
                        return Err(ambiguous());
                    }
                    previous = Some(order);
                    for (slot, target) in layout.insert.iter_mut().zip(ranks) {
                        if Some(order) > target {
                            slot.get_or_insert(at);
                        }
                    }
                    match name {
                        b"sheetData" => data = true,
                        b"sheetViews" if start => views = true,
                        b"sheetViews" => return Err(ambiguous()),
                        b"sheetProtection" => layout.protection = Some(Tag { at, tag }),
                        b"pageMargins" => layout.margins = Some(Tag { at, tag }),
                        _ => {},
                    }
                } else if depth == 2 && views {
                    if name != b"sheetView" || layout.view.is_some() {
                        return Err(ambiguous());
                    }
                    let view = Tag { at, tag };
                    if view.value(xml, "workbookViewId")?.as_deref() != Some("0") {
                        return Err(ambiguous());
                    }
                    layout.view = Some(view);
                } else if matches!(
                    name,
                    b"sheetViews"
                        | b"sheetView"
                        | b"sheetProtection"
                        | b"pageMargins"
                        | b"sheetData"
                ) {
                    return Err(ambiguous());
                }
                depth += usize::from(start);
                if depth > crate::raw::worksheet::MAX_XML_DEPTH {
                    return Err(ambiguous());
                }
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if depth == 1 && views {
                    if layout.view.is_none() {
                        return Err(ambiguous());
                    }
                    views = false;
                }
                if depth == 0 {
                    for slot in &mut layout.insert {
                        slot.get_or_insert(at);
                    }
                }
            },
            Event::Eof if depth == 0 && ns.is_some() && data => return Ok(layout),
            Event::Eof | Event::DocType(_) => return Err(ambiguous()),
            _ => {},
        }
    }
}

impl Tag<'_> {
    fn value(&self, xml: &[u8], key: &str) -> Result<Option<String>> {
        let span = guard::attribute(xml, self.at, &self.tag, key.as_bytes())?;
        if span.is_empty() {
            return Ok(None);
        }
        let text = std::str::from_utf8(&xml[span]).map_err(|_| ambiguous())?;
        Ok(Some(
            quick_xml::escape::unescape(text)
                .map_err(|_| ambiguous())?
                .trim()
                .to_owned(),
        ))
    }

    fn flags<const N: usize>(&self, xml: &[u8], names: [&str; N]) -> Result<[Option<bool>; N]> {
        let mut values = [None; N];
        for (slot, name) in values.iter_mut().zip(names) {
            *slot = match self.value(xml, name)?.as_deref() {
                None => None,
                Some("0" | "false") => Some(false),
                Some("1" | "true") => Some(true),
                _ => return Err(ambiguous()),
            };
        }
        Ok(values)
    }
}

impl Layout<'_> {
    fn values(&self, xml: &[u8]) -> Result<SheetLayout> {
        let mut result = SheetLayout::default();
        if let Some(tag) = &self.view {
            [result.right_to_left, result.gridlines, result.headings] = tag.flags(xml, VIEW)?;
        }
        if let Some(tag) = &self.protection {
            let [enabled, format, insert, sort, filter] = tag.flags(xml, PROTECT)?;
            if enabled == Some(true) {
                result.format_cells = format;
                result.insert_rows = insert;
                result.sort = sort;
                result.auto_filter = filter;
            }
        }
        if let Some(tag) = &self.margins {
            for (slot, key) in result.margins.iter_mut().zip(MARGINS) {
                let text = tag.value(xml, key)?.ok_or_else(ambiguous)?;
                *slot = Some(PageMargin::from_inches(
                    text.parse().map_err(|_| ambiguous())?,
                )?);
            }
        }
        Ok(result)
    }
}

pub(super) fn read(xml: &[u8]) -> Result<SheetLayout> {
    resolve(xml)?.values(xml)
}

// New attributes go immediately after the qualified element name. Preserve
// quoting, escapes, namespace declarations and all other producer bytes.
fn patch<const N: usize>(
    xml: &[u8],
    edits: &mut Edits,
    tag: Option<&Tag<'_>>,
    keys: [&str; N],
    values: [Option<String>; N],
) -> Result<String> {
    let mut added = String::new();
    for (key, value) in keys.into_iter().zip(values) {
        let Some(value) = value else { continue };
        if let Some(tag) = tag {
            let range = guard::attribute(xml, tag.at, &tag.tag, key.as_bytes())?;
            if !range.is_empty() {
                edits.push((range, value));
                continue;
            }
        }
        added.push_str(&format!(" {key}=\"{value}\""));
    }
    if let Some(tag) = tag
        && !added.is_empty()
    {
        let at = tag.at + 1 + tag.tag.name().as_ref().len();
        edits.push((at..at, std::mem::take(&mut added)));
    }
    Ok(added)
}

pub(super) fn edited(xml: &[u8], change: SheetLayout) -> Result<Option<Vec<u8>>> {
    let layout = resolve(xml)?;
    let before = layout.values(xml)?;
    let mut edits = Edits::new();
    let prefix = &layout.prefix;
    let flag = |new: Option<bool>, old: Option<bool>| {
        new.filter(|_| new != old).map(|v| u8::from(v).to_string())
    };
    let view = patch(
        xml,
        &mut edits,
        layout.view.as_ref(),
        VIEW,
        [
            flag(change.right_to_left, before.right_to_left),
            flag(change.gridlines, before.gridlines),
            flag(change.headings, before.headings),
        ],
    )?;
    if !view.is_empty() {
        let at = layout.insert[0].ok_or_else(ambiguous)?;
        edits.push((at..at,format!("<{prefix}sheetViews><{prefix}sheetView workbookViewId=\"0\"{view}/></{prefix}sheetViews>")));
    }
    if change.protected() {
        let active = layout
            .protection
            .as_ref()
            .map(|t| t.flags(xml, PROTECT))
            .transpose()?
            .and_then(|a| a[0]);
        let protection = patch(
            xml,
            &mut edits,
            layout.protection.as_ref(),
            PROTECT,
            [
                flag(Some(true), active),
                flag(change.format_cells, before.format_cells),
                flag(change.insert_rows, before.insert_rows),
                flag(change.sort, before.sort),
                flag(change.auto_filter, before.auto_filter),
            ],
        )?;
        if !protection.is_empty() {
            let at = layout.insert[1].ok_or_else(ambiguous)?;
            edits.push((at..at, format!("<{prefix}sheetProtection{protection}/>")));
        }
    }
    if change.margins.iter().any(Option::is_some) {
        let values = std::array::from_fn(|i| match (change.margins[i], before.margins[i]) {
            (Some(new), old) if Some(new) != old => Some(new.inches().to_string()),
            (None, None) => Some(DEFAULTS[i].to_string()),
            _ => None,
        });
        let margins = patch(xml, &mut edits, layout.margins.as_ref(), MARGINS, values)?;
        if !margins.is_empty() {
            let at = layout.insert[2].ok_or_else(ambiguous)?;
            edits.push((at..at, format!("<{prefix}pageMargins{margins}/>")));
        }
    }
    if edits.is_empty() {
        return Ok(None);
    }
    splice(xml, edits).map(Some)
}
