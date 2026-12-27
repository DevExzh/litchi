//! Resolve physical tags before comparing values, even for no-op edits.

use super::{Edits, PageMargin, Result, SheetLayout, ambiguous, guard, splice};
use crate::part_edit::WORKSHEET_CHILDREN;
use crate::raw::namespace::{SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
    name::{Namespace, ResolveResult},
};

const VIEW: [&str; 3] = ["rightToLeft", "showGridLines", "showRowColHeaders"];
const PROTECT: [&str; 4] = ["formatCells", "insertRows", "sort", "autoFilter"];
const MARGINS: [&str; 6] = ["left", "right", "top", "bottom", "header", "footer"];
const DEFAULTS: [f64; 6] = [0.7, 0.7, 0.75, 0.75, 0.3, 0.3];

#[derive(Default)]
struct Layout<'a> {
    prefix: String,
    view: Option<Tag<'a>>,
    protection: Option<Tag<'a>>,
    margins: Option<Tag<'a>>,
    insert: [Option<usize>; 3],
    // Blocks that are present but nested, duplicated or otherwise ambiguous.
    bad_view: bool,
    bad_protection: bool,
    bad_margins: bool,
}

struct Tag<'a> {
    at: usize,
    tag: BytesStart<'a>,
}

fn rank(name: &[u8]) -> Option<usize> {
    WORKSHEET_CHILDREN.iter().position(|&known| known == name)
}

// Writes inspect the entire physical XML.
fn resolve(xml: &[u8]) -> Result<Layout<'_>> {
    let mut layout = Layout::default();
    let mut reader = NsReader::from_reader(xml);
    let mut ns = None;
    let mut depth = 0usize;
    let mut views = false;
    let mut seen_views = false;
    let mut view_ext = false;
    let mut in_protection = false;
    let mut data = false;
    let mut previous = None;
    let ranks = [b"sheetViews".as_slice(), b"sheetProtection", b"pageMargins"].map(rank);
    loop {
        // Measure against the original input slice, including any byte
        // order mark.
        let at = xml.len() - reader.get_mut().len();
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        if in_protection && !matches!(&event, Event::End(_) | Event::Text(_)) {
            layout.bad_protection = true;
        }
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
                if depth == 0 {
                    guard::direct(&tag)?;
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
                    if uri != ns || guard::direct(&tag).is_err() {
                        return Err(ambiguous());
                    }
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
                        b"sheetData" => {
                            if data {
                                return Err(ambiguous());
                            }
                            data = true;
                        },
                        b"sheetViews" => {
                            layout.bad_view |= seen_views || !start;
                            seen_views = true;
                            views = start;
                        },
                        b"sheetProtection" => {
                            layout.bad_protection |= layout.protection.is_some();
                            in_protection = start;
                            layout.protection = Some(Tag { at, tag });
                        },
                        b"pageMargins" => {
                            layout.bad_margins |= layout.margins.is_some();
                            layout.margins = Some(Tag { at, tag });
                        },
                        _ => {},
                    }
                } else if depth == 2 && views {
                    layout.bad_view |= uri != ns || guard::direct(&tag).is_err() || view_ext;
                    if name == b"extLst" {
                        view_ext = true;
                    } else if name == b"sheetView" && layout.view.is_none() {
                        let view = Tag { at, tag };
                        layout.bad_view |= !view
                            .value(xml, "workbookViewId")
                            .is_ok_and(|id| id.as_deref() == Some("0"));
                        layout.view = Some(view);
                    } else {
                        layout.bad_view = true;
                    }
                } else {
                    match name {
                        b"sheetViews" | b"sheetView" => layout.bad_view = true,
                        b"sheetProtection" => layout.bad_protection = true,
                        b"pageMargins" => layout.bad_margins = true,
                        b"sheetData" => return Err(ambiguous()),
                        _ => {},
                    }
                }
                depth += usize::from(start);
                if depth > crate::raw::worksheet::MAX_XML_DEPTH {
                    return Err(ambiguous());
                }
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if depth == 1 {
                    if views && layout.view.is_none() {
                        layout.bad_view = true;
                    }
                    in_protection = false;
                    views = false;
                }
                if depth == 0 {
                    for slot in &mut layout.insert {
                        slot.get_or_insert(at);
                    }
                }
            },
            Event::Text(text) if in_protection && !text.iter().all(u8::is_ascii_whitespace) => {
                layout.bad_protection = true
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

impl Tag<'_> {
    fn margins(&self, xml: &[u8]) -> Result<[Option<PageMargin>; 6]> {
        let mut margins = [None; 6];
        for (slot, key) in margins.iter_mut().zip(MARGINS) {
            let text = self.value(xml, key)?.ok_or_else(ambiguous)?;
            *slot = Some(PageMargin::from_inches(
                text.parse().map_err(|_| ambiguous())?,
            )?);
        }
        Ok(margins)
    }
}

impl Layout<'_> {
    fn values(&self, xml: &[u8]) -> Result<SheetLayout> {
        if self.bad_view || self.bad_protection || self.bad_margins {
            return Err(ambiguous());
        }
        let mut values = SheetLayout::default();
        if let Some(tag) = &self.view {
            [values.right_to_left, values.gridlines, values.headings] = tag.flags(xml, VIEW)?;
        }
        if let Some(tag) = &self.protection {
            // An unreadable switch makes the whole block ambiguous.
            tag.flags(xml, ["sheet"])?;
            [
                values.format_cells,
                values.insert_rows,
                values.sort,
                values.auto_filter,
            ] = tag.flags(xml, PROTECT)?;
        }
        if let Some(tag) = &self.margins {
            values.margins = tag.margins(xml)?;
        }
        Ok(values)
    }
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

pub(super) fn read(xml: &[u8]) -> Result<SheetLayout> {
    resolve(xml)?.values(xml)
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
    if change.has_restrictions() {
        let protection = patch(
            xml,
            &mut edits,
            layout.protection.as_ref(),
            PROTECT,
            [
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
