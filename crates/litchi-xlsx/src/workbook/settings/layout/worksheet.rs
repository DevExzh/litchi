//! Resolve physical tags before comparing values, even for no-op edits.

use super::{Edits, LayoutReplay, PageMargin, Result, SheetLayout, ambiguous, guard, splice};
use crate::part_edit::WORKSHEET_CHILDREN;
use crate::raw::namespace::{SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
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
    replay: LayoutReplay,
}

struct Tag<'a> {
    at: usize,
    tag: BytesStart<'a>,
}

fn rank(name: &[u8]) -> Option<usize> {
    WORKSHEET_CHILDREN.iter().position(|&known| known == name)
}

// The grid has already been visited by the worksheet readers. Jump directly
// to the unique matching end tag for replay. A decoy in a comment or CDATA
// makes the boundary ambiguous, so never choose between multiple candidates.
fn skip_grid(reader: &mut NsReader<&[u8]>, name: &[u8]) -> Result<bool> {
    let mut close = b"</".to_vec();
    close.extend_from_slice(name);
    let input = reader.get_mut();
    let mut matches = memchr::memmem::find_iter(input, &close).filter(|at| {
        input
            .get(at + close.len())
            .is_some_and(|b| b.is_ascii_whitespace() || *b == b'>')
    });
    if let Some(at) = matches.next()
        && matches.next().is_none()
    {
        *input = &input[at..];
        return Ok(false);
    }
    // Structural traversal consumes the end tag too. It distinguishes
    // actual markup from literal tag text in comments and CDATA.
    reader
        .read_to_end(quick_xml::name::QName(name))
        .map_err(|_| ambiguous())?;
    Ok(true)
}

// Writes inspect the entire physical XML. Replay records competing owners
// separately so one unsupported block never suppresses an independent one.
fn resolve(xml: &[u8], replay: bool) -> Result<Layout<'_>> {
    let mut layout = Layout::default();
    let mut reader = NsReader::from_reader(xml);
    let mut ns = None;
    let mut depth = 0usize;
    let mut views = false;
    let mut seen_views = false;
    let mut view_ext = false;
    let mut in_protection = false;
    let mut in_properties = false;
    let mut seen_properties = false;
    let mut in_filter = false;
    let mut data = false;
    let mut previous = None;
    let ranks = [b"sheetViews".as_slice(), b"sheetProtection", b"pageMargins"].map(rank);
    loop {
        // A replay may have skipped the grid, so measure against the
        // original input slice, including any byte order mark.
        let at = xml.len() - reader.get_mut().len();
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        let issues = &mut layout.replay;
        if in_protection && !matches!(&event, Event::End(_) | Event::Text(_)) {
            issues.skipped_protection = true;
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
                if replay {
                    match name {
                        // Editable ranges are part of the protection policy,
                        // including conditional and extension representations.
                        b"protectedRanges" | b"protectedRange" => issues.skipped_protection = true,
                        b"sheetPr" => {
                            issues.skipped_tab_color |= depth != 1 || seen_properties || uri != ns;
                            seen_properties = true;
                            in_properties = depth == 1 && start;
                        },
                        b"tabColor" => {
                            issues.skipped_tab_color |= !in_properties
                                || depth != 2
                                || uri != ns
                                || issues.has_tab_color
                                || guard::direct(&tag).is_err();
                            issues.has_tab_color = true;
                        },
                        b"autoFilter" => {
                            issues.skipped_filter |= depth != 1
                                || uri != ns
                                || issues.has_filter
                                || guard::direct(&tag).is_err();
                            issues.has_filter = true;
                            in_filter = depth == 1 && start;
                        },
                        b"sortState" if depth == 1 => issues.skipped_filter_options = true,
                        b"filterColumn" | b"sortState" if in_filter => {
                            issues.skipped_filter_options = true
                        },
                        b"pane" if views => issues.skipped_view_options = true,
                        b"sheetView" if views => {
                            issues.skipped_view_options |= tag.checked_attributes().any(|a| {
                                a.is_ok_and(|a| {
                                    let decoded = || {
                                        std::str::from_utf8(&a.value)
                                            .ok()
                                            .and_then(|s| quick_xml::escape::unescape(s).ok())
                                    };
                                    match a.key.as_ref() {
                                        b"view" => decoded().as_deref() != Some("normal"),
                                        key @ (b"zoomScale"
                                        | b"zoomScaleNormal"
                                        | b"zoomScalePageLayoutView"
                                        | b"zoomScaleSheetLayoutView") => {
                                            let zoom = decoded()
                                                .and_then(|v| v.trim().parse::<u32>().ok());
                                            zoom != Some(100)
                                                && !(key != b"zoomScale" && zoom == Some(0))
                                        },
                                        _ => false,
                                    }
                                })
                            });
                        },
                        _ => {},
                    }
                }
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
                    let direct = uri == ns && guard::direct(&tag).is_ok();
                    if !replay {
                        if !direct {
                            return Err(ambiguous());
                        }
                        let order = rank(name).ok_or_else(ambiguous)?;
                        if previous.is_some_and(|n| {
                            order < n
                                || (order == n
                                    && !matches!(name, b"conditionalFormatting" | b"cols"))
                        }) {
                            return Err(ambiguous());
                        }
                        previous = Some(order);
                        for (slot, target) in layout.insert.iter_mut().zip(ranks) {
                            if Some(order) > target {
                                slot.get_or_insert(at);
                            }
                        }
                    }
                    match name {
                        b"sheetData" => {
                            if data || !direct {
                                return Err(ambiguous());
                            }
                            data = true;
                            if start && replay && skip_grid(&mut reader, tag.name().as_ref())? {
                                continue;
                            }
                        },
                        b"sheetViews" => {
                            issues.skipped_view |= seen_views || !start || !direct;
                            seen_views = true;
                            views = start;
                        },
                        b"sheetProtection" => {
                            issues.skipped_protection |= !direct || layout.protection.is_some();
                            in_protection = start;
                            layout.protection = Some(Tag { at, tag });
                        },
                        b"pageMargins" => {
                            issues.skipped_margins |= !direct || layout.margins.is_some();
                            layout.margins = Some(Tag { at, tag });
                        },
                        b"printOptions" => {
                            issues.skipped_print_options |= !direct
                                || tag.checked_attributes().any(|a| {
                                    !a.is_ok_and(|a| a.key.as_namespace_binding().is_some())
                                });
                        },
                        _ => {},
                    }
                } else if depth == 2 && views {
                    issues.skipped_view |= uri != ns || guard::direct(&tag).is_err() || view_ext;
                    if name == b"extLst" {
                        view_ext = true;
                    } else if name == b"sheetView" && layout.view.is_none() {
                        let view = Tag { at, tag };
                        issues.skipped_view |= !view
                            .value(xml, "workbookViewId")
                            .is_ok_and(|id| id.as_deref() == Some("0"));
                        layout.view = Some(view);
                    } else {
                        issues.skipped_view = true;
                    }
                } else {
                    match name {
                        b"sheetViews" | b"sheetView" => issues.skipped_view = true,
                        b"sheetProtection" => issues.skipped_protection = true,
                        b"pageMargins" => issues.skipped_margins = true,
                        b"printOptions" => issues.skipped_print_options = true,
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
                        issues.skipped_view = true;
                    }
                    in_protection = false;
                    in_properties = false;
                    in_filter = false;
                    views = false;
                }
                if depth == 0 {
                    for slot in &mut layout.insert {
                        slot.get_or_insert(at);
                    }
                }
            },
            Event::Text(text) if in_protection && !text.iter().all(u8::is_ascii_whitespace) => {
                issues.skipped_protection = true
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

    fn replayable_protection(&self) -> bool {
        self.tag.checked_attributes().all(|attr| {
            attr.is_ok_and(|a| {
                a.key.as_namespace_binding().is_some()
                    || a.key.as_ref() == b"sheet"
                    || PROTECT.iter().any(|k| a.key.as_ref() == k.as_bytes())
            })
        })
    }
}

impl Layout<'_> {
    fn values(&self, xml: &[u8], replay: bool) -> Result<LayoutReplay> {
        let mut result = self.replay;
        let values = &mut result.layout;
        if let Some(tag) = &self.view
            && !result.skipped_view
        {
            if let Ok(flags) = tag.flags(xml, VIEW) {
                [values.right_to_left, values.gridlines, values.headings] = flags;
            } else {
                result.skipped_view = true;
            }
        }
        if let Some(tag) = &self.protection
            && !result.skipped_protection
        {
            match (tag.flags(xml, ["sheet"]), tag.flags(xml, PROTECT)) {
                (Ok([enabled]), Ok(flags)) if !replay || tag.replayable_protection() => {
                    [
                        values.format_cells,
                        values.insert_rows,
                        values.sort,
                        values.auto_filter,
                    ] = flags;
                    result.enable_protection = enabled == Some(true);
                    if replay && !result.enable_protection && !values.has_restrictions() {
                        result.skipped_protection = true;
                    }
                },
                _ => result.skipped_protection = true,
            }
        }
        if let Some(tag) = &self.margins
            && !result.skipped_margins
        {
            if let Ok(margins) = tag.margins(xml) {
                values.margins = margins;
            } else {
                result.skipped_margins = true;
            }
        }
        if !replay && (result.skipped_view || result.skipped_protection || result.skipped_margins) {
            return Err(ambiguous());
        }
        Ok(result)
    }
}

pub(super) fn project(xml: &[u8]) -> LayoutReplay {
    let present = |name: &[u8]| memchr::memmem::find(xml, name).is_some();
    if !present(b"sheetView")
        && !present(b"sheetProtection")
        && !present(b"pageMargins")
        && !present(b"printOptions")
        && !present(b"protectedRange")
        && !present(b"tabColor")
        && !present(b"autoFilter")
    {
        return LayoutReplay::default();
    }
    resolve(xml, true)
        .and_then(|layout| layout.values(xml, true))
        .unwrap_or_else(|_| LayoutReplay {
            skipped_view: present(b"sheetView"),
            skipped_protection: present(b"sheetProtection") || present(b"protectedRange"),
            skipped_tab_color: present(b"tabColor"),
            skipped_filter: present(b"autoFilter"),
            skipped_margins: present(b"pageMargins"),
            skipped_print_options: present(b"printOptions"),
            ..Default::default()
        })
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
    let layout = resolve(xml, false)?;
    let before = layout.values(xml, false)?.layout;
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
