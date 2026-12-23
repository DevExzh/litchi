//! Physical ownership and the replacement boundary for direct table layout.
//! Only the main document can supply a target. No relationship is followed.

use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;

use super::{CELL_ORDER, MARGIN_ORDER, TABLE_ORDER, TablePropertyUpdate};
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
const FIELD: Unsupported = Unsupported(
    "a preceding field is still open, has unbalanced markers, or contains a marker in a tracked change or compatibility branch",
);
const SCALAR_CONTENT: Unsupported = Unsupported("a layout property contains text or nested markup");

pub(super) struct Target {
    pub(super) range: std::ops::Range<usize>,
    pub(super) scope: NamespaceBindings,
    pub(super) cell: bool,
    /// Requested widths whose typed values lost a fractional unit.
    pub(super) rounded: Vec<&'static str>,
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
    local: &'static str,
    rounded: &mut Vec<&'static str>,
) -> Result<()> {
    let mut seen = 0_u8;
    for attribute in tag.checked_attributes() {
        let attribute = attribute.map_err(|_| Unsupported("a layout attribute is malformed"))?;
        let key = attribute.key;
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
        if name.as_ref() == b"w" {
            let raw = attribute
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, tag.decoder())
                .map_err(|_| MARKUP)?;
            if !crate::properties::value::exact_table_measure(&raw) {
                rounded.push(local);
            }
        }
    }
    Ok(())
}

#[derive(Clone, Copy, PartialEq)]
enum Site {
    Root,
    Document,
    Body,
    ContainingCell,
    Table,
    Row,
    Owner,
    Properties,
    Margins,
    Scalar,
    Skip,
    Run,
    Branch,
    TextBox,
}

#[derive(PartialEq)]
enum Field {
    Instruction,
    Result,
    StoryBoundary,
}

// A field can span paragraphs. A text box has its own story, and a marker
// in just one revision or compatibility branch cannot prove either balance.
fn preceding_site(
    fields: &mut Vec<Field>,
    parent: Site,
    tag: &BytesStart<'_>,
    empty: bool,
    resolver: &NamespaceResolver,
    namespace: &[u8],
) -> Result<Site> {
    match tag.local_name().as_ref() {
        b"fldChar" => {
            if parent != Site::Run || !word(resolver.resolve_element(tag.name()).0, namespace) {
                return Err(FIELD);
            }
            let mut kind = None;
            for attr in tag.checked_attributes() {
                let attr = attr.map_err(|_| FIELD)?;
                if attr.key.local_name().as_ref() != b"fldCharType" {
                    continue;
                }
                if kind.is_some() || !word(resolver.resolve_attribute(attr.key).0, namespace) {
                    return Err(FIELD);
                }
                kind = Some(
                    attr.decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        tag.decoder(),
                    )
                    .map_err(|_| FIELD)?,
                );
            }
            match (kind.as_deref(), fields.last_mut()) {
                (Some("begin"), _) => fields.push(Field::Instruction),
                (Some("separate"), Some(part @ Field::Instruction)) => *part = Field::Result,
                (Some("end"), Some(Field::Instruction | Field::Result)) => {
                    fields.pop();
                },
                _ => return Err(FIELD),
            }
        },
        _ if parent == Site::Branch => return Ok(Site::Branch),
        b"ins" | b"del" | b"moveFrom" | b"moveTo" | b"AlternateContent" => return Ok(Site::Branch),
        b"txbxContent" if !empty => {
            fields.push(Field::StoryBoundary);
            return Ok(Site::TextBox);
        },
        b"r" if word(resolver.resolve_element(tag.name()).0, namespace) => return Ok(Site::Run),
        _ => {},
    }
    Ok(Site::Skip)
}

#[derive(Default)]
struct Order {
    next: usize,
}

impl Order {
    fn admit(&mut self, order: &[&'static str], local: &[u8]) -> Result<&'static str> {
        let index = super::super::rank(order, local).ok_or(Unsupported(
            "a layout property container has an unrecognized child",
        ))?;
        if index < self.next {
            return Err(Unsupported(
                "layout properties are duplicated or out of schema order",
            ));
        }
        self.next = index + 1;
        Ok(order[index])
    }
}

/// Match the main-body path and prove unique, ordered property ownership
/// before consulting any typed value (including for an equal assignment).
pub(super) fn resolve(
    document: &Snapshot,
    path: &ElementPath,
    update: Option<&TablePropertyUpdate>,
) -> Result<Target> {
    let cell_format = update.is_none();
    let defaults = TablePropertyUpdate::default();
    let update = update.unwrap_or(&defaults);
    use ElementStep::{Cell, Row, Table};
    let layout = &update.layout;
    let extended = cell_format
        || update.cell_width.is_some()
        || update.clear_cell_width
        || update.has_table_properties()
        || update.text_direction.is_some();
    let [Table(first), ..] = path.steps() else {
        return Err(ADDRESS);
    };
    let cell = matches!(path.steps().last(), Some(Cell(_)));
    let mut table = *first;
    let mut depth = 0;
    let mut cell_start = None;
    let xml = document.xml_bytes();
    let namespace = document.word_namespace().as_bytes();
    let range = document.element_range(path).map_err(|_| ADDRESS)?;
    let mut table_range = document
        .element_range(&ElementPath::new([Table(table)]))
        .map_err(|_| ADDRESS)?;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut sites = vec![Site::Root];
    let mut fields = Vec::new();
    let mut body_seen = false;
    let mut table_index = 0;
    let mut row_range = None;
    let mut scope = None;
    let mut owner_name = None;
    let mut owner_children = 0;
    let mut rounded = Vec::new();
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
                if parent == Site::TextBox && fields.pop() != Some(Field::StoryBoundary) {
                    return Err(FIELD);
                }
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
        let skipped = if extended && at < range.start {
            preceding_site(
                &mut fields,
                parent,
                &tag,
                empty,
                reader.resolver(),
                namespace,
            )?
        } else {
            Site::Skip
        };
        if matches!(
            parent,
            Site::Skip | Site::Run | Site::Branch | Site::TextBox
        ) {
            // The visible row and cell scans descend into wrappers. A
            // namespace character reference can make a skipped descendant
            // count there but not in the raw ordinal scan. Check even when
            // the namespace was declared on a distant ancestor.
            if extended
                && at < range.start
                && table_range.contains(&at)
                && matches!(tag.local_name().as_ref(), b"tr" | b"tc")
                && !word(reader.resolver().resolve_element(tag.name()).0, namespace)
            {
                return Err(ADDRESS);
            }
            if !empty {
                sites.push(skipped);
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
            Site::Body | Site::ContainingCell if name == b"tbl" => {
                let selected = table_index == table.get() && scope.is_none();
                table_index += 1;
                if !selected {
                    Site::Skip
                } else if at != table_range.start {
                    return Err(ADDRESS);
                } else if let [Row(row), Cell(_), ..] = &path.steps()[depth + 1..] {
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
                let Some(Cell(col)) = path.steps().get(depth + 2) else {
                    return Err(ADDRESS);
                };
                let visible = visible_child(xml, row, &bindings, b"tc", col.get())?;
                depth += 3;
                if depth == path.steps().len() {
                    if visible != range {
                        return Err(ADDRESS);
                    }
                } else {
                    let outer = ElementPath::new(&path.steps()[..depth]);
                    if document.element_range(&outer).map_err(|_| ADDRESS)? != visible {
                        return Err(ADDRESS);
                    }
                }
                cell_start = Some(visible.start);
                Site::Row
            },
            Site::Row if name == b"tc" && Some(at) == cell_start => {
                if let Some(Table(next)) = path.steps().get(depth) {
                    table = *next;
                    table_index = 0;
                    table_range = document
                        .element_range(&ElementPath::new(&path.steps()[..=depth]))
                        .map_err(|_| ADDRESS)?;
                    Site::ContainingCell
                } else {
                    Site::Owner
                }
            },
            Site::Owner => {
                owner_children += 1;
                let container = if cell { b"tcPr".as_slice() } else { b"tblPr" };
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
                let local = properties.admit(if cell { CELL_ORDER } else { TABLE_ORDER }, name)?;
                match name {
                    b"tblpPr" if layout.justification.is_some() => {
                        return Err(Unsupported(
                            "a floating table cannot be aligned with the inline table alignment property",
                        ));
                    },
                    b"tblCellMar" | b"tcMar" if layout.has_padding() => Site::Margins,
                    _ => {
                        let attrs: &[&[u8]] = match name {
                            b"bidiVisual" if update.bidi_visual.is_some() => &[b"val"],
                            b"tblLook"
                                if update.clear_look || update.look != Default::default() =>
                            {
                                &[
                                    b"val",
                                    b"firstRow",
                                    b"lastRow",
                                    b"firstColumn",
                                    b"lastColumn",
                                    b"noHBand",
                                    b"noVBand",
                                ]
                            },
                            b"tcW" if update.cell_width.is_some() || update.clear_cell_width => {
                                &[b"w", b"type"]
                            },
                            b"tblW" if update.width.is_some() => &[b"w", b"type"],
                            b"tblCellSpacing" if update.cell_spacing.is_some() => &[b"w", b"type"],
                            b"tblInd" if update.indent.is_some() => &[b"w", b"type"],
                            b"tblStyleRowBandSize" if update.row_band_size.is_some() => &[b"val"],
                            b"tblStyleColBandSize" if update.column_band_size.is_some() => {
                                &[b"val"]
                            },
                            b"tblCaption" if update.caption.is_some() => &[b"val"],
                            b"tblDescription" if update.description.is_some() => &[b"val"],
                            b"textDirection" if update.text_direction.is_some() => &[b"val"],
                            b"jc" if layout.justification.is_some() => &[b"val"],
                            b"tblLayout" if layout.layout.is_some() => &[b"type"],
                            b"vAlign" if layout.vertical_align.is_some() => &[b"val"],
                            _ => &[],
                        };
                        if attrs.is_empty() {
                            Site::Skip
                        } else {
                            scalar(&tag, resolver, namespace, attrs, local, &mut rounded)?;
                            Site::Scalar
                        }
                    },
                }
            },
            Site::Margins => {
                let local = margins.admit(MARGIN_ORDER, name)?;
                let requested = match name {
                    b"top" => layout.top,
                    b"bottom" => layout.bottom,
                    b"left" | b"start" => {
                        if leading {
                            return Err(Unsupported("both left and start margins are present"));
                        }
                        leading = true;
                        layout.left
                    },
                    b"right" | b"end" => {
                        if trailing {
                            return Err(Unsupported("both right and end margins are present"));
                        }
                        trailing = true;
                        layout.right
                    },
                    _ => return Err(Unsupported("the cell margins have an unrecognized side")),
                };
                if requested.is_some() {
                    scalar(
                        &tag,
                        resolver,
                        namespace,
                        &[b"w", b"type"],
                        local,
                        &mut rounded,
                    )?;
                    Site::Scalar
                } else {
                    Site::Skip
                }
            },
            _ => skipped,
        };
        if matches!(
            site,
            Site::Table | Site::Row | Site::ContainingCell | Site::Owner
        ) && !fields.is_empty()
        {
            return Err(FIELD);
        }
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
            // Cell formatting uses the same physical identity proof. The
            // property splicer owns the contents, including extension children.
            if cell_format {
                break;
            }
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
        cell,
        rounded,
    })
}
