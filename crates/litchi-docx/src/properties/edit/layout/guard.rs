//! Physical ownership and the replacement boundary for direct table layout.
//! Only the main document can supply a target. No relationship is followed.

use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;

use super::{CELL_ORDER, MARGIN_ORDER, TABLE_ORDER, TableLayoutUpdate};
use crate::document::{ElementPath, ElementStep, Snapshot};
use crate::namespace::{
    NamespaceBindings, resolver_bindings, scan_word_element_ranges_with_context_until,
};

/// A content-free explanation. The caller supplies the selected owner.
pub(super) struct Unsupported(pub(super) &'static str);

type Result<T> = std::result::Result<T, Unsupported>;

const ADDRESS: Unsupported =
    Unsupported("the visible selection does not match a direct physical target");
const SCOPE: Unsupported =
    Unsupported("the namespace bindings at the target could not be established");
const MARKUP: Unsupported = Unsupported("the document markup could not be scanned safely");
const SCALAR_CONTENT: Unsupported = Unsupported("a layout property contains text or nested markup");

pub(super) struct Target {
    pub(super) range: std::ops::Range<usize>,
    pub(super) scope: NamespaceBindings,
    pub(super) cell: bool,
}

// The transaction addresses direct children. Navigation counts the outermost
// matching descendants, including those in wrappers. Compare absolute offsets
// even when two siblings have byte-identical contents.
fn visible_child(
    xml: &[u8],
    parent: std::ops::Range<usize>,
    scope: &NamespaceBindings,
    local: &[u8],
    ordinal: usize,
) -> Result<std::ops::Range<usize>> {
    let mut remaining = ordinal;
    let mut selected = None;
    scan_word_element_ranges_with_context_until(
        &xml[parent.clone()],
        scope,
        &[local],
        |_| {
            if remaining == 0 {
                return false;
            }
            remaining -= 1;
            true
        },
        |_, at, len, _| {
            let start = parent.start + at as usize;
            selected = Some(start..start + len as usize);
            Ok(std::ops::ControlFlow::Break(()))
        },
    )
    .map_err(|_| ADDRESS)?;
    selected.ok_or(ADDRESS)
}

/// Every element on the path, including each property container, must
/// resolve literally to the document's Word namespace. A character reference
/// may give the same expanded URI but a different navigation result. Fail
/// closed on that disagreement, on foreign wrappers (including MCE), and on
/// mixed Strict and Transitional markup.
fn word(binding: ResolveResult<'_>, namespace: &[u8]) -> bool {
    matches!(binding, ResolveResult::Bound(Namespace(uri)) if uri == namespace)
}

/// Replacement is limited to empty scalar properties. The splice preserves
/// every namespace declaration. Never consume extensions, markup or text.
fn scalar(
    tag: &BytesStart<'_>,
    resolver: &NamespaceResolver,
    namespace: &[u8],
    allowed: &[&[u8]],
) -> Result<()> {
    let mut seen = 0_u8;
    for attribute in tag.checked_attributes() {
        let key = attribute
            .map_err(|_| Unsupported("a layout attribute is malformed"))?
            .key;
        if key.as_ref() == b"xmlns" || key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (binding, name) = resolver.resolve_attribute(key);
        if !word(binding, namespace) {
            return Err(Unsupported(if key.prefix().is_none() {
                "a layout attribute is unqualified"
            } else {
                "a layout attribute has a foreign or unresolved namespace"
            }));
        }
        let index = allowed
            .iter()
            .position(|&a| a == name.as_ref())
            .ok_or(Unsupported(
                "the layout property has an unrecognized attribute",
            ))?;
        let bit = 1 << index;
        if seen & bit != 0 {
            return Err(Unsupported("a layout attribute is duplicated"));
        }
        seen |= bit;
    }
    Ok(())
}

#[derive(Clone, Copy, PartialEq)]
enum Site {
    Root,
    Document,
    Body,
    Table,
    Row,
    Owner,
    Properties,
    Margins,
    Scalar,
    Skip,
}

#[derive(Default)]
struct Order {
    next: usize,
}

impl Order {
    fn admit(&mut self, order: &[&str], local: &[u8]) -> Result<()> {
        let index = super::super::rank(order, local).ok_or(Unsupported(
            "a layout property container has an unrecognized child",
        ))?;
        if index < self.next {
            return Err(Unsupported(
                "layout properties are duplicated or out of schema order",
            ));
        }
        self.next = index + 1;
        Ok(())
    }
}

/// Match the main-body path and prove unique, ordered property ownership
/// before consulting any typed value (including for an equal assignment).
pub(super) fn resolve(
    document: &Snapshot,
    path: &ElementPath,
    update: &TableLayoutUpdate,
) -> Result<Target> {
    use ElementStep::{Cell, Row, Table};
    let (table, cell) = match path.steps() {
        [Table(table)] => (*table, None),
        [Table(table), Row(row), Cell(col)] => (*table, Some((*row, *col))),
        _ => {
            return Err(Unsupported(
                "only direct body tables and their direct cells support layout edits",
            ));
        },
    };
    let xml = document.xml_bytes();
    let namespace = document.word_namespace().as_bytes();
    let range = document.element_range(path).map_err(|_| ADDRESS)?;
    let table_range = document
        .element_range(&ElementPath::new([Table(table)]))
        .map_err(|_| ADDRESS)?;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut sites = vec![Site::Root];
    let mut body_seen = false;
    let mut table_index = 0;
    let mut row_range = None;
    let mut scope = None;
    let mut owner_name = None;
    let mut owner_children = 0;
    let mut properties = Order::default();
    let mut margins = Order::default();
    let mut leading = false;
    let mut trailing = false;
    loop {
        let at = origin.offset(reader.buffer_position()).ok_or(MARKUP)?;
        let event = reader.read_event().map_err(|_| MARKUP)?;
        let parent = *sites.last().ok_or(MARKUP)?;
        let (tag, empty) = match event {
            Event::Start(tag) => (tag, false),
            Event::Empty(tag) => (tag, true),
            Event::End(_) => {
                sites.pop();
                continue;
            },
            Event::Eof => break,
            Event::Text(t) if t.as_ref().iter().all(|&b| super::super::is_xml_space(b)) => continue,
            _ if parent == Site::Scalar => return Err(SCALAR_CONTENT),
            _ => continue,
        };
        if sites.len() > 256 {
            return Err(Unsupported(
                "the document exceeds the supported nesting depth",
            ));
        }
        if parent == Site::Skip {
            if !empty {
                sites.push(Site::Skip);
            }
            continue;
        }
        let resolver = reader.resolver();
        let (binding, local) = resolver.resolve_element(tag.name());
        let name = local.as_ref();
        if !word(binding, namespace) {
            return Err(Unsupported(
                "an element on the layout path has a foreign or unresolved namespace",
            ));
        }
        let site = match parent {
            Site::Root if name == b"document" => Site::Document,
            Site::Root => return Err(MARKUP),
            Site::Scalar => return Err(SCALAR_CONTENT),
            Site::Document if name == b"body" => {
                if body_seen {
                    return Err(Unsupported("the document has multiple bodies"));
                }
                body_seen = true;
                Site::Body
            },
            Site::Body if name == b"tbl" => {
                let selected = table_index == table.get();
                table_index += 1;
                if !selected {
                    Site::Skip
                } else if at != table_range.start {
                    return Err(ADDRESS);
                } else if let Some((row, _)) = cell {
                    let bindings = resolver_bindings(resolver).map_err(|_| SCOPE)?;
                    row_range = Some(visible_child(
                        xml,
                        table_range.clone(),
                        &bindings,
                        b"tr",
                        row.get(),
                    )?);
                    Site::Table
                } else {
                    Site::Owner
                }
            },
            Site::Table if name == b"tr" && row_range.as_ref().is_some_and(|r| r.start == at) => {
                let bindings = resolver_bindings(resolver).map_err(|_| SCOPE)?;
                let row = row_range.take().ok_or(ADDRESS)?;
                let (_, col) = cell.ok_or(ADDRESS)?;
                if visible_child(xml, row, &bindings, b"tc", col.get())? != range {
                    return Err(ADDRESS);
                }
                Site::Row
            },
            Site::Row if name == b"tc" && at == range.start => Site::Owner,
            Site::Owner => {
                owner_children += 1;
                let container = if cell.is_some() {
                    b"tcPr".as_slice()
                } else {
                    b"tblPr"
                };
                if name == container {
                    if owner_children != 1 {
                        return Err(Unsupported(
                            "the property container is duplicated or out of schema order",
                        ));
                    }
                    Site::Properties
                } else {
                    Site::Skip
                }
            },
            Site::Properties => {
                properties.admit(
                    if cell.is_some() {
                        CELL_ORDER
                    } else {
                        TABLE_ORDER
                    },
                    name,
                )?;
                match name {
                    b"tblpPr" if update.justification.is_some() => {
                        return Err(Unsupported(
                            "a floating table cannot be aligned with the inline table alignment property",
                        ));
                    },
                    b"tblCellMar" | b"tcMar" if update.has_padding() => Site::Margins,
                    b"jc" if update.justification.is_some() => {
                        scalar(&tag, resolver, namespace, &[b"val"])?;
                        Site::Scalar
                    },
                    b"tblLayout" if update.layout.is_some() => {
                        scalar(&tag, resolver, namespace, &[b"type"])?;
                        Site::Scalar
                    },
                    b"vAlign" if update.vertical_align.is_some() => {
                        scalar(&tag, resolver, namespace, &[b"val"])?;
                        Site::Scalar
                    },
                    _ => Site::Skip,
                }
            },
            Site::Margins => {
                margins.admit(MARGIN_ORDER, name)?;
                let requested = match name {
                    b"top" => update.top,
                    b"bottom" => update.bottom,
                    b"left" | b"start" => {
                        if leading {
                            return Err(Unsupported("both left and start margins are present"));
                        }
                        leading = true;
                        update.left
                    },
                    b"right" | b"end" => {
                        if trailing {
                            return Err(Unsupported("both right and end margins are present"));
                        }
                        trailing = true;
                        update.right
                    },
                    _ => return Err(Unsupported("the cell margins have an unrecognized side")),
                };
                if requested.is_some() {
                    scalar(&tag, resolver, namespace, &[b"w", b"type"])?;
                    Site::Scalar
                } else {
                    Site::Skip
                }
            },
            _ => Site::Skip,
        };
        if site == Site::Owner {
            if at != range.start {
                return Err(ADDRESS);
            }
            if tag.name().prefix().is_none() {
                return Err(Unsupported(
                    "the target uses the default namespace and has no prefix for new attributes",
                ));
            }
            owner_name = Some(tag.name().as_ref().to_vec());
            scope = Some(resolver_bindings(resolver).map_err(|_| SCOPE)?);
        }
        // The splicer uses the owner's prefix for newly added attributes.
        // A descendant can shadow it while using an alias for its own name.
        if matches!(site, Site::Properties | Site::Margins | Site::Scalar) {
            let qname = quick_xml::name::QName(owner_name.as_deref().ok_or(SCOPE)?);
            if !word(resolver.resolve_attribute(qname).0, namespace) {
                return Err(Unsupported(
                    "the owner prefix is rebound inside the layout properties",
                ));
            }
        }
        if !empty {
            sites.push(site);
        }
    }
    Ok(Target {
        range,
        scope: scope.ok_or(ADDRESS)?,
        cell: cell.is_some(),
    })
}
