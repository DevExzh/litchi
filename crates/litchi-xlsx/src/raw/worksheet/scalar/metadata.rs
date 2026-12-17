//! Admission of producer metadata surrounding independently addressed scalar rows.

use super::{DATA, DECL, Envelope};
use crate::raw::namespace::SPREADSHEETML_NAMESPACE;
use crate::raw::worksheet::x14ac;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_sheet::Rect;
use quick_xml::events::Event;
use quick_xml::name::{QName, ResolveResult};
use quick_xml::reader::NsReader;
use std::sync::Arc;

const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";

/// Publication runs the same compactor as a whole-sheet edit on these
/// small outer portions. Row fragments inherit the source namespace scope.
#[derive(Debug)]
pub(super) struct Shell {
    pub(super) prefix: Vec<u8>,
    pub(super) suffix: Vec<u8>,
    pub(super) root: Vec<u8>,
    pub(super) descent: bool,
    pub(super) events: usize,
    pub(super) merges: Box<[Rect]>,
}

fn bound(namespace: ResolveResult<'_>, uri: &[u8]) -> bool {
    matches!(namespace, ResolveResult::Bound(ns) if ns.as_ref() == uri)
}

fn attributes(name: &[u8], parent: &[u8]) -> Option<&'static str> {
    Some(match (parent, name) {
        (b"", b"worksheet") | (b"worksheet", b"sheetViews" | b"cols" | b"sheetData") => "",
        (b"worksheet", b"dimension") => "ref",
        (b"worksheet", b"sheetPr") => {
            "filterMode published codeName transitionEvaluation transitionEntry syncHorizontal syncVertical syncRef"
        },
        (b"sheetPr", b"outlinePr") => "applyStyles summaryBelow summaryRight showOutlineSymbols",
        (b"sheetPr", b"pageSetUpPr") => "autoPageBreaks fitToPage",
        (b"sheetPr", b"tabColor") => "auto indexed rgb theme tint",
        (b"sheetViews", b"sheetView") => {
            "workbookViewId windowProtection showFormulas showGridLines showRowColHeaders showZeros rightToLeft tabSelected showRuler showOutlineSymbols defaultGridColor showWhiteSpace view topLeftCell colorId zoomScale zoomScaleNormal zoomScaleSheetLayoutView zoomScalePageLayoutView"
        },
        (b"sheetView", b"pane") => "xSplit ySplit topLeftCell activePane state",
        (b"sheetView", b"selection") => "pane activeCell activeCellId sqref",
        (b"worksheet", b"sheetFormatPr") => {
            "baseColWidth defaultColWidth defaultRowHeight customHeight zeroHeight thickTop thickBottom outlineLevelRow outlineLevelCol"
        },
        (b"cols", b"col") => {
            "min max width hidden bestFit customWidth phonetic outlineLevel collapsed style"
        },
        (b"worksheet", b"mergeCells") => "count",
        (b"mergeCells", b"mergeCell") => "ref",
        (b"worksheet", b"sheetProtection") => {
            "sheet formatCells formatColumns formatRows insertColumns insertRows insertHyperlinks deleteColumns deleteRows sort autoFilter pivotTables"
        },
        (b"worksheet", b"pageSetup") => "orientation",
        (b"worksheet", b"headerFooter") => "alignWithMargins",
        (b"worksheet", b"ignoredErrors") => "",
        (b"ignoredErrors", b"ignoredError") => "sqref numberStoredAsText",
        (b"worksheet", b"pageMargins") => "left right top bottom header footer",
        (b"worksheet", b"printOptions") => {
            "horizontalCentered verticalCentered headings gridLines gridLinesSet"
        },
        _ => return None,
    })
}

pub(super) struct Layout<'a> {
    pub(super) envelope: Envelope<'a>,
    pub(super) store: crate::cell::Store,
    outer: Vec<u8>,
    descent: bool,
}

/// Check the worksheet around the rows without compacting it for publication.
pub(super) fn layout(xml: &[u8], accept: impl FnOnce(&[u8]) -> bool) -> Option<Layout<'_>> {
    if (xml.starts_with(b"<?xml") && !xml.starts_with(DECL))
        || xml.len() > crate::raw::web::MAX_XML_BYTES
    {
        return None;
    }
    let start = memchr::memmem::find(xml, DATA)? + DATA.len();
    let end = memchr::memmem::rfind(xml, b"</sheetData>")?;
    if end < start || start + xml.len() - end > 256 * 1024 {
        return None;
    }
    let outer = [&xml[..start], &xml[end..]].concat();
    if !accept(&outer) {
        return None;
    }
    let mut reader = NsReader::from_reader(outer.as_slice());
    let mut stack = Vec::<Vec<u8>>::new();
    let mut events = 0;
    let mut seen_data = false;
    let mut seen_root = false;
    let mut dimension = None;
    let mut descent = false;
    loop {
        let event = reader.read_event().ok()?;
        events += 1;
        match &event {
            Event::Start(el) | Event::Empty(el) => {
                let name = el.name();
                let name = name.as_ref();
                if !bound(
                    reader.resolver().resolve_element(el.name()).0,
                    SPREADSHEETML_NAMESPACE,
                ) {
                    return None;
                }
                let parent = stack.last().map_or(&[][..], Vec::as_slice);
                let allowed = attributes(name, parent)?;
                // No credential-bearing or enabled protection can be detached
                // from a row fragment. An unqualified empty guard stays opaque.
                if name == b"sheetProtection"
                    && (el.attributes_raw().is_empty()
                        || !el
                            .checked_attributes()
                            .all(|a| a.is_ok_and(|a| matches!(a.value.as_ref(), b"0" | b"false"))))
                {
                    return None;
                }
                if parent.is_empty() {
                    if seen_root || !matches!(event, Event::Start(_)) {
                        return None;
                    }
                    seen_root = true;
                    descent = bound(
                        reader
                            .resolver()
                            .resolve_attribute(QName(b"x14ac:dyDescent"))
                            .0,
                        x14ac::NAMESPACE,
                    );
                }
                if name == b"sheetData" {
                    if seen_data || reader.buffer_position() as usize != start {
                        return None;
                    }
                    seen_data = true;
                }
                for attr in el.checked_attributes() {
                    let attr = attr.ok()?;
                    let key = attr.key.as_ref();
                    if name == b"worksheet" && (key == b"xmlns" || key.starts_with(b"xmlns:")) {
                        continue;
                    }
                    if name == b"worksheet"
                        && attr.key.local_name().as_ref() == b"Ignorable"
                        && bound(reader.resolver().resolve_attribute(attr.key).0, MC)
                    {
                        // Every ignored namespace must be bound and foreign.
                        for prefix in std::str::from_utf8(&attr.value)
                            .ok()?
                            .split_ascii_whitespace()
                        {
                            let q = format!("{prefix}:x");
                            let ns = reader.resolver().resolve_element(QName(q.as_bytes())).0;
                            if !matches!(ns, ResolveResult::Bound(_))
                                || bound(ns, SPREADSHEETML_NAMESPACE)
                            {
                                return None;
                            }
                        }
                        continue;
                    }
                    if name == b"sheetFormatPr" && key == b"x14ac:dyDescent" && descent {
                        continue;
                    }
                    if !allowed
                        .split_ascii_whitespace()
                        .any(|a| a.as_bytes() == key)
                    {
                        return None;
                    }
                    if name == b"dimension" && key == b"ref" {
                        dimension =
                            Some(Rect::from_a1(std::str::from_utf8(&attr.value).ok()?).ok()?);
                    }
                }
                if matches!(event, Event::Start(_)) {
                    stack.push(name.to_vec());
                }
            },
            Event::End(_) => {
                stack.pop()?;
            },
            Event::Text(t) if t.as_ref().iter().all(u8::is_ascii_whitespace) => {},
            Event::Decl(_) if !seen_root => {},
            Event::Eof if seen_data && stack.is_empty() => break,
            _ => return None,
        }
    }
    let store = super::super::parse_refusing_repairs(&outer, || Ok(None)).ok()?;
    Some(Layout {
        envelope: Envelope {
            rows: &xml[start..end],
            dimension,
            start,
            events,
            shell: None,
        },
        store,
        outer,
        descent,
    })
}

pub(super) fn envelope(xml: &[u8]) -> Option<Envelope<'_>> {
    let Layout {
        envelope,
        store,
        outer,
        descent,
    } = layout(xml, |_| true)?;
    let mut root = Vec::new();
    super::super::edit::validate_scalar_layout(&outer).ok()?;
    let compact = crate::raw::compact::changed_worksheet(&outer, "compact worksheet metadata")
        .ok()?
        .into_bytes_and_web()
        .ok()?
        .0;
    let boundary = memchr::memmem::find(&compact, DATA)? + DATA.len();
    let mut reader = quick_xml::Reader::from_reader(compact.as_slice());
    let mut compact_events = 0;
    loop {
        compact_events += 1;
        let start = reader.buffer_position() as usize;
        match reader.read_event().ok()? {
            Event::Start(el) if el.name().as_ref() == b"worksheet" => {
                root = compact[start..reader.buffer_position() as usize].to_vec();
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let shell = Shell {
        prefix: compact[..boundary].to_vec(),
        suffix: compact[boundary..].to_vec(),
        root,
        descent,
        events: compact_events,
        merges: store.merge_ranges().into(),
    };
    Some(Envelope {
        shell: Some(Arc::new(shell)),
        ..envelope
    })
}

/// Row start tags have the exact lexical form used by the ordinary
/// compactor. Unknown attributes and local namespace changes decline.
/// The row-only validation document checks the numeric/property domains.
pub(super) fn row_header(rest: &mut &[u8], descent: bool) -> Option<u32> {
    super::take(rest, b"<row")?;
    let mut number = None;
    let mut seen = 0u16;
    loop {
        if super::take(rest, b">").is_some() {
            return number;
        }
        super::take(rest, b" ")?;
        let name = super::until(rest, b'=')?;
        super::take(rest, b"\"")?;
        let value = super::until(rest, b'"')?;
        let bit = match name {
            "r" => {
                number = Some(value.parse().ok()?);
                1
            },
            "spans" => 2,
            "ht" => 4,
            "customHeight" => 8,
            "x14ac:dyDescent" if descent => 16,
            "hidden" => 32,
            "collapsed" => 64,
            "outlineLevel" => 128,
            "thickTop" => 256,
            "thickBot" => 512,
            "s" => 1024,
            "customFormat" => 2048,
            _ => return None,
        };
        if seen & bit != 0
            || value.is_empty()
            || !value
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || b" .:+-".contains(&b))
        {
            return None;
        }
        seen |= bit;
    }
}
