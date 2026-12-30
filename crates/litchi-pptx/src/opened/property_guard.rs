//! Admission of physical XML properties shared by the presentation writers.
//!
//! Navigation compares the lexical namespace bindings. A character reference
//! in a binding must never make an additional edit target visible.

use litchi_core::edit::RefusalKind;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{NamespaceResolver, QName};
use std::ops::Range;

use super::{Node, child_scope, children, element_scope, invalid, root, unsupported_property};
use crate::{Error, Result};

#[derive(Clone, Copy)]
pub(super) enum Namespace {
    Drawing,
    Presentation,
}

use Namespace::{Drawing, Presentation};
#[path = "property_guard/shape.rs"]
mod shape;
use shape::edited_slot;

/// Resolve each node under its own declarations, including default bindings
/// and undeclarations, in the lexical scope inherited from the document.
pub(super) fn member(
    xml: &[u8],
    node: &Node,
    inherited: &NamespaceResolver,
    ns: Namespace,
) -> Result<bool> {
    let bindings = child_scope(xml, node, Some(inherited))?;
    let bindings = bindings.as_deref().unwrap_or(inherited);
    let (resolved, _) = bindings.resolve_element(QName(node.qname(xml)));
    Ok(match ns {
        Drawing => super::super::geometry::is_dml(&resolved),
        Presentation => super::super::xml::is_presentation_namespace(&resolved),
    })
}

/// Whether `node` belongs to `ns` once the character references in its
/// namespace binding are decoded, as a reader that decodes them sees it.
pub(super) fn decoded_member(
    xml: &[u8],
    node: &Node,
    inherited: &NamespaceResolver,
    ns: Namespace,
) -> Result<bool> {
    let bindings = child_scope(xml, node, Some(inherited))?;
    let bindings = bindings.as_deref().unwrap_or(inherited);
    let (resolved, _) = bindings.resolve_element(QName(node.qname(xml)));
    let quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) = resolved else {
        return Ok(false);
    };
    let decoded = litchi_opc::xml_namespace::decoded_uri(uri, Reader::from_reader(xml).decoder())?;
    let decoded =
        quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(decoded.as_bytes()));
    Ok(match ns {
        Drawing => super::super::geometry::is_dml(&decoded),
        Presentation => super::super::xml::is_presentation_namespace(&decoded),
    })
}

/// Whether `resolved` names DrawingML once the character references in its
/// URI are decoded.
fn decodes_to_dml(
    resolved: &quick_xml::name::ResolveResult<'_>,
    decoder: quick_xml::encoding::Decoder,
) -> Result<bool> {
    let quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) = resolved else {
        return Ok(false);
    };
    if memchr::memchr(b'&', uri).is_none() {
        return Ok(false);
    }
    let decoded = litchi_opc::xml_namespace::decoded_uri(uri, decoder)?;
    Ok(super::super::geometry::is_dml(
        &quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(decoded.as_bytes())),
    ))
}

fn ambiguous() -> Error {
    unsupported_property("the property has competing or non-navigable XML owners")
}

fn is_line(name: &[u8]) -> bool {
    matches!(
        name,
        b"ln" | b"lnL" | b"lnR" | b"lnT" | b"lnB" | b"lnTlToBr" | b"lnBlToTr"
    )
}

// One slot per singleton or schema choice. Positional children (paragraphs,
// runs, rows and cells) are checked against their physical ordinals instead.
fn slot<'a>(parent: &[u8], name: &'a [u8], ns: Namespace) -> Option<&'a [u8]> {
    Some(match (parent, name) {
        (b"cNvCxnSpPr", b"stCxn" | b"endCxn") => name,
        (b"graphicFrame", b"graphic") if matches!(ns, Drawing) => name,
        (b"graphicFrame", b"xfrm" | b"nvGraphicFramePr") if matches!(ns, Presentation) => name,
        (b"graphic", b"graphicData")
        | (b"graphicData", b"tbl")
        | (b"tbl", b"tblPr" | b"tblGrid")
        | (b"sp", b"nvSpPr")
        | (b"pic", b"nvPicPr")
        | (b"grpSp", b"nvGrpSpPr")
        | (b"cxnSp", b"nvCxnSpPr")
        | (b"nvSpPr" | b"nvPicPr" | b"nvGrpSpPr" | b"nvCxnSpPr" | b"nvGraphicFramePr", b"cNvPr")
        | (b"theme", b"themeElements")
        | (b"themeElements", b"clrScheme" | b"fontScheme")
        | (b"fontScheme", b"majorFont" | b"minorFont")
        | (b"majorFont" | b"minorFont", b"latin" | b"ea" | b"cs") => name,
        (b"clrScheme", key) if theme_color(key) => key,
        (p, c) if (theme_color(p) || matches!(p, b"solidFill" | b"highlight")) && color(c) => {
            b"color"
        },
        (b"spPr", b"prstGeom" | b"custGeom") => b"geometry",
        (b"lnSpc" | b"spcBef" | b"spcAft", b"spcPct" | b"spcPts") => b"spacing",
        (b"buBlip", b"blip") => name,
        (b"sp" | b"pic" | b"cxnSp" | b"grpSp", b"spPr" | b"grpSpPr") => b"spPr",
        (b"sp" | b"tc" | b"cxnSp", b"txBody")
        | (b"tc", b"tcPr")
        | (b"txBody", b"bodyPr")
        | (b"p", b"pPr" | b"endParaRPr")
        | (b"r" | b"fld" | b"br", b"rPr")
        | (b"r" | b"fld", b"t")
        | (b"pic", b"blipFill")
        | (b"blipFill", b"blip" | b"srcRect")
        | (b"blip", b"lum" | b"alphaModFix")
        | (b"spPr" | b"grpSpPr", b"xfrm" | b"ln")
        | (b"xfrm", b"off" | b"ext" | b"chOff" | b"chExt")
        | (b"pPr", b"lnSpc" | b"spcBef" | b"spcAft")
        | (b"rPr" | b"endParaRPr", b"latin" | b"ea" | b"cs" | b"highlight")
        | (b"tcPr", b"lnL" | b"lnR" | b"lnT" | b"lnB" | b"lnTlToBr" | b"lnBlToTr") => name,
        (p, b"headEnd" | b"tailEnd") if is_line(p) => name,
        (b"tblPr", b"tableStyle" | b"tableStyleId") => b"style",
        (b"bodyPr", b"normAutofit" | b"noAutofit" | b"spAutoFit") => b"autofit",
        (b"pPr", b"buFontTx" | b"buFont") => b"bullet-font",
        (b"pPr", b"buBlip" | b"buChar" | b"buNone" | b"buAutoNum") => b"bullet",
        (p, b"round" | b"bevel" | b"miter") if is_line(p) => b"join",
        (p, b"custDash" | b"prstDash") if is_line(p) => b"dash",
        (p, b"solidFill" | b"noFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill")
            if matches!(p, b"spPr" | b"rPr" | b"endParaRPr" | b"tcPr") || is_line(p) =>
        {
            b"fill"
        },
        _ => return None,
    })
}

// Check the whole set of physical candidates before interpreting any
// individual value. This also applies to choices nested inside a replaced
// property (for example the color inside a highlight).
fn unique(xml: &[u8], parent: &Node, kids: &[Node], ns: Namespace) -> Result<()> {
    let mut seen = Vec::new();
    for kid in kids {
        if let Some(key) = slot(parent.local(xml), kid.local(xml), ns) {
            if seen.contains(&key) {
                return Err(ambiguous());
            }
            seen.push(key);
        }
    }
    Ok(())
}

/// The children an edit reads or replaces.
#[derive(Clone, Copy)]
pub(super) enum Consumed<'a> {
    /// Every property slot of the parent.
    All,
    /// Only the children with these local names.
    Only(&'a [&'a [u8]]),
    /// Only the children whose local names match.
    Matching(&'a dyn Fn(&[u8]) -> bool),
}

/// All subsequent property reads and splices use these exact physical nodes.
/// An invisible namesake cannot stand in for a missing property on insertion.
pub(super) fn resolve(
    xml: &[u8],
    parent: &Node,
    inherited: Option<&NamespaceResolver>,
    ns: Namespace,
) -> Result<Vec<Node>> {
    let kids = children(xml, parent)?;
    filter_consumed(xml, parent, &kids, inherited, ns, Consumed::All)
}

/// [`resolve`] over the parent's physical children `kids`, checking only
/// the children the edit consumes: other children are filtered by
/// namespace, and an invisible namesake of a property the edit leaves alone
/// stays as it is.
pub(super) fn filter_consumed(
    xml: &[u8],
    parent: &Node,
    kids: &[Node],
    inherited: Option<&NamespaceResolver>,
    ns: Namespace,
    consumed: Consumed<'_>,
) -> Result<Vec<Node>> {
    let scope = child_scope(xml, parent, inherited)?;
    filter_scoped(xml, parent, kids, scope.as_deref(), ns, consumed)
}

/// [`filter_consumed`] with `scope`, the namespace scope of the parent's
/// children, already resolved.
pub(super) fn filter_scoped(
    xml: &[u8],
    parent: &Node,
    kids: &[Node],
    scope: Option<&NamespaceResolver>,
    ns: Namespace,
    consumed: Consumed<'_>,
) -> Result<Vec<Node>> {
    let owner = parent.local(xml);
    let checked = |name: &[u8]| match consumed {
        Consumed::All => {
            slot(owner, name, ns).is_some()
                || matches!((owner, name), (b"tblGrid", b"gridCol") | (b"tbl", b"tr"))
        },
        Consumed::Only(names) => names.contains(&name),
        Consumed::Matching(matches) => matches(name),
    };
    match consumed {
        Consumed::All => unique(xml, parent, kids, ns)?,
        Consumed::Only(names) => {
            for name in names {
                if kids
                    .iter()
                    .filter(|kid| kid.local(xml) == *name)
                    .nth(1)
                    .is_some()
                {
                    return Err(ambiguous());
                }
            }
        },
        Consumed::Matching(matches) => {
            for (at, kid) in kids.iter().enumerate() {
                let name = kid.local(xml);
                if matches(name) && kids[at + 1..].iter().any(|other| other.local(xml) == name) {
                    return Err(ambiguous());
                }
            }
        },
    }
    let mut result = Vec::with_capacity(kids.len());
    // A child that declares nothing resolves by its prefix alone: siblings
    // sharing a prefix share the answer.
    let mut known: Option<(&[u8], bool)> = None;
    for kid in kids {
        let visible = match scope {
            Some(scope) => {
                let prefix = kid.prefix(xml);
                let lexical = !super::declares_namespace(&xml[kid.span.start..kid.open_end]);
                match known {
                    Some((seen, visible)) if lexical && seen == prefix => visible,
                    _ => {
                        let visible = member(xml, kid, scope, ns)?;
                        if lexical {
                            known = Some((prefix, visible));
                        }
                        visible
                    },
                }
            },
            None => true, // A generated fragment has no document owner yet.
        };
        if visible {
            result.push(kid.clone());
        } else if checked(kid.local(xml)) {
            match consumed {
                Consumed::All => return Err(ambiguous()),
                // The one physical child with this name is the target when
                // its binding decodes to the edited namespace: no visible
                // namesake competes with it. A namesake in another
                // namespace is foreign content and stays as it is.
                Consumed::Only(_) | Consumed::Matching(_) => {
                    let decoded = match scope {
                        Some(scope) => decoded_member(xml, kid, scope, ns)?,
                        None => false,
                    };
                    if decoded {
                        result.push(kid.clone());
                    }
                },
            }
        }
    }
    Ok(result)
}

/// `kept`, the children an edit resolved, together with the physical
/// children named in `names` (any child for `None`) whose binding reads as
/// another namespace but decodes to `ns`, in document order. `scope` is the
/// namespace scope of the children. A reader that decodes the binding sees
/// them as members, so an edit to every paragraph or run includes them; a
/// child in a genuinely foreign namespace stays out.
/// Whether `kept`, an ordered subsequence of `physical`, leaves out a child
/// named in `names` (any child when `None`). One merge answers it.
pub(super) fn leaves_out(
    xml: &[u8],
    physical: &[Node],
    kept: &[Node],
    names: Option<&[&[u8]]>,
) -> bool {
    let mut seen = kept.iter().peekable();
    physical.iter().any(|kid| {
        if seen.peek().is_some_and(|kept| kept.span == kid.span) {
            seen.next();
            false
        } else {
            names.is_none_or(|names| names.contains(&kid.local(xml)))
        }
    })
}

pub(super) fn with_decoded_scoped(
    xml: &[u8],
    physical: &[Node],
    kept: Vec<Node>,
    scope: Option<&NamespaceResolver>,
    ns: Namespace,
    names: Option<&[&[u8]]>,
) -> Result<Vec<Node>> {
    let named = |name: &[u8]| names.is_none_or(|names| names.contains(&name));
    let Some(scope) = scope else {
        return Ok(kept);
    };
    if !leaves_out(xml, physical, &kept, names) {
        return Ok(kept);
    }
    let mut result = Vec::with_capacity(physical.len());
    let mut visible = kept.into_iter().peekable();
    for kid in physical {
        if visible.peek().is_some_and(|seen| seen.span == kid.span) {
            result.extend(visible.next());
        } else if named(kid.local(xml))
            && !member(xml, kid, scope, ns)?
            && decoded_member(xml, kid, scope, ns)?
        {
            result.push(kid.clone());
        }
    }
    result.extend(visible);
    Ok(result)
}

/// Refuse to repeat `node`'s subtree, which a run split writes once per
/// part, unless every piece of its markup may occur more than once: the run
/// and its text element, and the run properties with the formatting their
/// schema allows, each child checked against its parent's content model. An
/// extension list holding extensions, an unrecognized child or attribute
/// (which may carry an identity such as `xml:id` or a bookmark name), and a
/// relationship attribute the element does not define are refused. An
/// element whose binding decodes to DrawingML is recognized formatting.
/// `prefix` is the DrawingML prefix of a generated fragment with no
/// document scope.
///
/// Comments and processing instructions between elements are kept by one
/// part only: the returned ranges of `xml` hold them, for the caller to
/// remove from the copies it writes for the other parts.
///
/// With `bookmarks`, a run properties bookmark name may repeat: lines of
/// replacement text all link to the bookmark the replaced run linked to,
/// while the parts of a split run stay one run.
pub(super) fn repeatable(
    xml: &[u8],
    node: &Node,
    inherited: Option<&NamespaceResolver>,
    prefix: &[u8],
    bookmarks: bool,
) -> Result<Vec<Range<usize>>> {
    let mut once = Vec::new();
    repeatable_at(xml, node, inherited, prefix, bookmarks, &mut once)?;
    // A parent's gaps are collected before its children's, so nested
    // markup comes later in the list than markup that follows it.
    once.sort_unstable_by_key(|range| range.start);
    ordered_ranges(&once, xml.len())?;
    Ok(once)
}

/// Check that `ranges` are increasing, disjoint and within `len` bytes, so
/// a caller can copy the bytes between them in order.
pub(super) fn ordered_ranges(ranges: &[Range<usize>], len: usize) -> Result<()> {
    let mut cursor = 0;
    for range in ranges {
        if range.start < cursor || range.start > range.end || range.end > len {
            return Err(Error::Invalid(
                "a run's markup ranges overlap or lie outside the run".into(),
            ));
        }
        cursor = range.end;
    }
    Ok(())
}

fn unrepeatable() -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "set_text_properties",
        "a run span cannot split a run whose markup holds an extension, an identity or other \
         content that every part would repeat",
    )
}

fn repeatable_at(
    xml: &[u8],
    node: &Node,
    inherited: Option<&NamespaceResolver>,
    prefix: &[u8],
    bookmarks: bool,
    once: &mut Vec<Range<usize>>,
) -> Result<()> {
    let scope = child_scope(xml, node, inherited)?;
    let local = node.local(xml);
    for attr in tag(xml, node)?.checked_attributes() {
        let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
        let key = attr.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            continue;
        }
        let allowed = if key.contains(&b':') {
            match scope.as_deref() {
                Some(scope) => {
                    let (resolved, name) = scope.resolve_attribute(attr.key);
                    (decoded_relationship_namespace(&resolved, xml)?
                        && relationship_attribute(local, name.as_ref()))
                        || (matches!(
                            resolved,
                            quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(value))
                                if value == b"http://www.w3.org/XML/1998/namespace"
                        ) && matches!(name.as_ref(), b"space" | b"lang"))
                },
                None => match key.strip_prefix(b"r:") {
                    Some(name) => relationship_attribute(local, name),
                    None => matches!(key, b"xml:space" | b"xml:lang"),
                },
            }
        } else {
            repeatable_attribute(local, key) || (bookmarks && local == b"rPr" && key == b"bmk")
        };
        if !allowed {
            return Err(unrepeatable());
        }
    }
    if node.empty {
        return Ok(());
    }
    let kids = children(xml, node)?;
    // The text element's content is the text the split divides. Elsewhere
    // only whitespace, comments and processing instructions may lie between
    // the children; the last two are kept once.
    if local != b"t" {
        let mut cursor = node.open_end;
        for (start, end) in kids
            .iter()
            .map(|kid| (kid.span.start, kid.span.end))
            .chain(std::iter::once((node.close_start, node.close_start)))
        {
            markup_gap(xml, cursor..start, once)?;
            cursor = end;
        }
    }
    for kid in &kids {
        let drawing = match scope.as_deref() {
            Some(scope) => {
                member(xml, kid, scope, Drawing)? || decoded_member(xml, kid, scope, Drawing)?
            },
            None => kid.prefix(xml) == prefix,
        };
        let name = kid.local(xml);
        let recognized = if name == b"extLst" {
            // An empty extension list carries nothing, nor does a DrawingML
            // extension with only its `uri` and no content; an extension
            // with content may, and so may another attribute, such as an
            // identity. Comments and processing instructions in either are
            // kept once.
            extensible(local)
                && declarations_only(xml, kid)?
                && (kid.empty || empty_extensions(xml, kid, scope.as_deref(), prefix, once)?)
        } else {
            repeatable_child(local, name)
        };
        if !drawing || !recognized {
            return Err(unrepeatable());
        }
        if name != b"extLst" {
            repeatable_at(xml, kid, scope.as_deref(), prefix, bookmarks, once)?;
        }
    }
    Ok(())
}

/// Whether every child of the extension list `list` is a DrawingML `ext`
/// whose only attribute, besides namespace declarations, is an unprefixed
/// `uri`, and which holds nothing but whitespace, comments and processing
/// instructions; so is the content between them.
fn empty_extensions(
    xml: &[u8],
    list: &Node,
    inherited: Option<&NamespaceResolver>,
    prefix: &[u8],
    once: &mut Vec<Range<usize>>,
) -> Result<bool> {
    let scope = child_scope(xml, list, inherited)?;
    let mut kept = Vec::new();
    let mut cursor = list.open_end;
    for ext in children(xml, list)? {
        let drawing = match scope.as_deref() {
            Some(scope) => {
                member(xml, &ext, scope, Drawing)? || decoded_member(xml, &ext, scope, Drawing)?
            },
            None => ext.prefix(xml) == prefix,
        };
        if !drawing || ext.local(xml) != b"ext" {
            return Ok(false);
        }
        let mut uri = 0usize;
        for attr in tag(xml, &ext)?.checked_attributes() {
            let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
            match attr.key.as_ref() {
                b"uri" => uri += 1,
                key if key == b"xmlns" || key.starts_with(b"xmlns:") => {},
                _ => return Ok(false),
            }
        }
        if uri != 1 || markup_gap(xml, cursor..ext.span.start, &mut kept).is_err() {
            return Ok(false);
        }
        if !ext.empty
            && (!children(xml, &ext)?.is_empty()
                || markup_gap(xml, ext.open_end..ext.close_start, &mut kept).is_err())
        {
            return Ok(false);
        }
        cursor = ext.span.end;
    }
    if markup_gap(xml, cursor..list.close_start, &mut kept).is_err() {
        return Ok(false);
    }
    once.extend(kept);
    Ok(true)
}

/// Check that `xml[gap]`, the content between two children, is only
/// whitespace, comments and processing instructions, adding the ranges of
/// the last two to `once`.
fn markup_gap(xml: &[u8], gap: Range<usize>, once: &mut Vec<Range<usize>>) -> Result<()> {
    let mut at = gap.start;
    while at < gap.end {
        let rest = &xml[at..gap.end];
        if rest[0].is_ascii_whitespace() {
            at += 1;
            continue;
        }
        // Whitespace spelled as a character reference or in a character
        // data section is still whitespace.
        if let Some(length) = whitespace_reference(rest).or_else(|| whitespace_section(rest)) {
            at += length;
            continue;
        }
        let (open, close): (&[u8], &[u8]) = if rest.starts_with(b"<!--") {
            (b"<!--", b"-->")
        } else if rest.starts_with(b"<?") {
            (b"<?", b"?>")
        } else {
            return Err(unrepeatable());
        };
        let end = memchr::memmem::find(&rest[open.len()..], close).ok_or_else(unrepeatable)?
            + open.len()
            + close.len();
        once.push(at..at + end);
        at += end;
    }
    Ok(())
}

/// The length of the character reference `xml` starts with, when it
/// names XML whitespace (a space, tab, line feed or carriage return).
fn whitespace_reference(xml: &[u8]) -> Option<usize> {
    let rest = xml.strip_prefix(b"&#")?;
    let (digits, radix, skip) = match rest.strip_prefix(b"x") {
        Some(hex) => (hex, 16, 3),
        None => (rest, 10, 2),
    };
    let end = memchr::memchr(b';', digits)?;
    let text = std::str::from_utf8(&digits[..end]).ok()?;
    if text.is_empty() || text.len() > 8 || !text.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    let value = u32::from_str_radix(text, radix).ok()?;
    matches!(value, 0x9 | 0xA | 0xD | 0x20).then_some(skip + end + 1)
}

/// The length of the character data section `xml` starts with, when it
/// holds only XML whitespace.
fn whitespace_section(xml: &[u8]) -> Option<usize> {
    let rest = xml.strip_prefix(b"<![CDATA[")?;
    let end = memchr::memmem::find(rest, b"]]>")?;
    rest[..end]
        .iter()
        .all(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r'))
        .then_some(b"<![CDATA[".len() + end + 3)
}

/// Whether `node`'s start tag holds only namespace declarations.
fn declarations_only(xml: &[u8], node: &Node) -> Result<bool> {
    for attr in tag(xml, node)?.checked_attributes() {
        let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
        let key = attr.key.as_ref();
        if key != b"xmlns" && !key.starts_with(b"xmlns:") {
            return Ok(false);
        }
    }
    Ok(true)
}

/// Elements whose content model ends in an extension list.
fn extensible(element: &[u8]) -> bool {
    matches!(
        element,
        b"rPr" | b"hlinkClick" | b"hlinkMouseOver" | b"ln" | b"uLn" | b"blip"
    )
}

fn fill(name: &[u8]) -> bool {
    matches!(
        name,
        b"noFill" | b"solidFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill"
    )
}

fn color_transform(name: &[u8]) -> bool {
    matches!(
        name,
        b"tint"
            | b"shade"
            | b"comp"
            | b"inv"
            | b"gray"
            | b"alpha"
            | b"alphaOff"
            | b"alphaMod"
            | b"hue"
            | b"hueOff"
            | b"hueMod"
            | b"sat"
            | b"satOff"
            | b"satMod"
            | b"lum"
            | b"lumOff"
            | b"lumMod"
            | b"red"
            | b"redOff"
            | b"redMod"
            | b"green"
            | b"greenOff"
            | b"greenMod"
            | b"blue"
            | b"blueOff"
            | b"blueMod"
            | b"gamma"
            | b"invGamma"
    )
}

/// The effects of an effect container (EG_Effect).
fn effect(name: &[u8]) -> bool {
    matches!(
        name,
        b"cont"
            | b"effect"
            | b"alphaBiLevel"
            | b"alphaCeiling"
            | b"alphaFloor"
            | b"alphaInv"
            | b"alphaMod"
            | b"alphaModFix"
            | b"alphaOutset"
            | b"alphaRepl"
            | b"biLevel"
            | b"blend"
            | b"blur"
            | b"clrChange"
            | b"clrRepl"
            | b"duotone"
            | b"fill"
            | b"fillOverlay"
            | b"glow"
            | b"grayscl"
            | b"hsl"
            | b"innerShdw"
            | b"lum"
            | b"outerShdw"
            | b"prstShdw"
            | b"reflection"
            | b"relOff"
            | b"softEdge"
            | b"tint"
            | b"xfrm"
    )
}

/// Whether `parent`'s content model, within a run and its formatting,
/// allows the child `name` (CT_RegularTextRun, CT_TextCharacterProperties
/// and the line, fill, effect, color, font and hyperlink types they use).
/// The parent is named by its local name; where two types share a name the
/// union of their models is allowed, which admits nothing that carries an
/// identity.
fn repeatable_child(parent: &[u8], name: &[u8]) -> bool {
    match parent {
        b"r" => matches!(name, b"rPr" | b"t"),
        b"rPr" => {
            fill(name)
                || matches!(
                    name,
                    b"ln"
                        | b"effectLst"
                        | b"effectDag"
                        | b"highlight"
                        | b"uLnTx"
                        | b"uLn"
                        | b"uFillTx"
                        | b"uFill"
                        | b"latin"
                        | b"ea"
                        | b"cs"
                        | b"sym"
                        | b"hlinkClick"
                        | b"hlinkMouseOver"
                        | b"rtl"
                )
        },
        b"ln" | b"uLn" => {
            matches!(
                name,
                b"noFill"
                    | b"solidFill"
                    | b"gradFill"
                    | b"pattFill"
                    | b"prstDash"
                    | b"custDash"
                    | b"round"
                    | b"bevel"
                    | b"miter"
                    | b"headEnd"
                    | b"tailEnd"
            )
        },
        b"custDash" => name == b"ds",
        b"uFill" => fill(name),
        b"solidFill" | b"highlight" | b"fgClr" | b"bgClr" | b"gs" | b"alphaInv" | b"clrRepl"
        | b"clrFrom" | b"clrTo" | b"duotone" => color(name),
        b"srgbClr" | b"schemeClr" | b"sysClr" | b"prstClr" | b"scrgbClr" | b"hslClr" => {
            color_transform(name)
        },
        b"gradFill" => matches!(name, b"gsLst" | b"lin" | b"path" | b"tileRect"),
        b"gsLst" => name == b"gs",
        b"path" => name == b"fillToRect",
        b"pattFill" => matches!(name, b"fgClr" | b"bgClr"),
        b"blipFill" => matches!(name, b"blip" | b"srcRect" | b"tile" | b"stretch"),
        // The effects a picture applies (CT_Blip); its extension list is
        // handled with the other extensible elements.
        b"blip" => matches!(
            name,
            b"alphaBiLevel"
                | b"alphaCeiling"
                | b"alphaFloor"
                | b"alphaInv"
                | b"alphaMod"
                | b"alphaModFix"
                | b"alphaRepl"
                | b"biLevel"
                | b"blur"
                | b"clrChange"
                | b"clrRepl"
                | b"duotone"
                | b"fillOverlay"
                | b"grayscl"
                | b"hsl"
                | b"lum"
                | b"tint"
        ),
        b"stretch" => name == b"fillRect",
        b"effectLst" => matches!(
            name,
            b"blur"
                | b"fillOverlay"
                | b"glow"
                | b"innerShdw"
                | b"outerShdw"
                | b"prstShdw"
                | b"reflection"
                | b"softEdge"
        ),
        b"effectDag" | b"cont" | b"alphaMod" => {
            // The model of alphaMod is one container; a container holds effects.
            effect(name)
        },
        b"blend" | b"alphaModFix" => name == b"cont",
        b"glow" | b"innerShdw" | b"outerShdw" | b"prstShdw" => color(name),
        b"clrChange" => matches!(name, b"clrFrom" | b"clrTo"),
        b"fill" | b"fillOverlay" => fill(name),
        b"hlinkClick" | b"hlinkMouseOver" => name == b"snd",
        _ => false,
    }
}

/// Relationship attributes an element defines: a click's target, a sound's
/// and a picture's part.
fn relationship_attribute(element: &[u8], name: &[u8]) -> bool {
    match element {
        b"hlinkClick" | b"hlinkMouseOver" => name == b"id",
        b"snd" => name == b"embed",
        b"blip" => matches!(name, b"embed" | b"link"),
        _ => false,
    }
}

/// Unqualified attributes of a run, its text and the formatting under its
/// run properties (CT_TextCharacterProperties and the fill, line, effect,
/// color, font and click types it uses). A bookmark name is an identity.
fn repeatable_attribute(element: &[u8], key: &[u8]) -> bool {
    match element {
        b"r" | b"t" => false,
        b"rPr" => matches!(
            key,
            b"kumimoji"
                | b"lang"
                | b"altLang"
                | b"sz"
                | b"b"
                | b"i"
                | b"u"
                | b"strike"
                | b"kern"
                | b"cap"
                | b"spc"
                | b"normalizeH"
                | b"baseline"
                | b"noProof"
                | b"dirty"
                | b"err"
                | b"smtClean"
                | b"smtId"
        ),
        b"latin" | b"ea" | b"cs" | b"sym" => {
            matches!(key, b"typeface" | b"panose" | b"pitchFamily" | b"charset")
        },
        b"hlinkClick" | b"hlinkMouseOver" => matches!(
            key,
            b"invalidUrl"
                | b"action"
                | b"tgtFrame"
                | b"tooltip"
                | b"history"
                | b"highlightClick"
                | b"endSnd"
        ),
        b"snd" => matches!(key, b"name" | b"builtIn"),
        // A container's name and an effect's reference to one are local to
        // the property block that holds them.
        b"cont" | b"effectDag" => matches!(key, b"type" | b"name"),
        b"effect" => key == b"ref",
        _ => matches!(
            key,
            // Lines, line ends and dashes.
            b"w" | b"cap" | b"cmpd" | b"algn" | b"type" | b"len" | b"lim" | b"d" | b"sp"
                // Colors and their transforms.
                | b"val" | b"lastClr" | b"r" | b"g" | b"b" | b"hue" | b"sat" | b"lum"
                // Fills.
                | b"flip" | b"rotWithShape" | b"pos" | b"ang" | b"scaled" | b"path"
                | b"l" | b"t" | b"dpi" | b"cstate" | b"tx" | b"ty" | b"sx" | b"sy" | b"prst"
                // Effects.
                | b"blurRad" | b"dist" | b"dir" | b"kx" | b"ky" | b"rad" | b"grow" | b"blend"
                | b"stA" | b"stPos" | b"endA" | b"endPos" | b"fadeDir" | b"amt" | b"thresh"
                | b"bright" | b"contrast" | b"a" | b"useA"
        ),
    }
}

fn opaque() -> Error {
    Error::refused(
        RefusalKind::UnsupportedContent,
        "set_properties",
        "replacing this property would discard unrecognized XML content or a namespace declaration",
    )
}

fn color(name: &[u8]) -> bool {
    matches!(
        name,
        b"srgbClr" | b"schemeClr" | b"sysClr" | b"prstClr" | b"scrgbClr" | b"hslClr"
    )
}

fn theme_color(name: &[u8]) -> bool {
    std::str::from_utf8(name)
        .ok()
        .and_then(litchi_drawingml::theme::Slot::from_token)
        .is_some()
}

// This is the grammar of values the writer can discard, not a list of
// everything the reader accepts. An unknown child or attribute is opaque.
fn allowed_child(parent: &[u8], name: &[u8]) -> bool {
    match parent {
        n if is_line(n) => matches!(
            name,
            b"noFill"
                | b"solidFill"
                | b"gradFill"
                | b"pattFill"
                | b"prstDash"
                | b"custDash"
                | b"round"
                | b"bevel"
                | b"miter"
                | b"headEnd"
                | b"tailEnd"
        ),
        b"tabLst" => name == b"tab",
        b"custDash" => name == b"ds",
        b"buBlip" => name == b"blip",
        // Ordinary gradient and pattern paint. Their extension lists stay
        // opaque.
        b"gradFill" => matches!(name, b"gsLst" | b"lin" | b"path" | b"tileRect"),
        b"gsLst" => name == b"gs",
        b"path" => name == b"fillToRect",
        b"pattFill" => matches!(name, b"fgClr" | b"bgClr"),
        b"glow" | b"innerShdw" | b"outerShdw" | b"solidFill" | b"highlight" | b"gs" | b"fgClr"
        | b"bgClr" => color(name),
        b"lnSpc" | b"spcBef" | b"spcAft" => matches!(name, b"spcPct" | b"spcPts"),
        b"prstGeom" => name == b"avLst",
        b"avLst" => name == b"gd",
        b"clrScheme" => theme_color(name),
        b"fontScheme" => matches!(name, b"majorFont" | b"minorFont"),
        b"majorFont" | b"minorFont" => matches!(name, b"latin" | b"ea" | b"cs" | b"font"),
        n if theme_color(n) => matches!(name, b"srgbClr" | b"sysClr"),
        n if color(n) => litchi_drawingml::color::is_transform_name(name),
        _ => shape::scene_child(parent, name),
    }
}

fn allowed_attribute(name: &[u8], key: &[u8]) -> bool {
    match name {
        b"stCxn" | b"endCxn" => matches!(key, b"id" | b"idx"),
        n if is_line(n) => {
            matches!(key, b"w" | b"cap" | b"cmpd" | b"algn")
        },
        b"latin" | b"ea" | b"cs" | b"buFont" => {
            matches!(key, b"typeface" | b"panose" | b"pitchFamily" | b"charset")
        },
        b"buAutoNum" => matches!(key, b"type" | b"startAt"),
        b"buChar" => key == b"char",
        b"tab" => matches!(key, b"pos" | b"algn"),
        b"defRPr" => key == b"lang",
        b"prstDash" | b"spcPts" | b"spcPct" | b"srgbClr" | b"schemeClr" | b"prstClr" => {
            key == b"val"
        },
        b"scrgbClr" => matches!(key, b"r" | b"g" | b"b"),
        b"hslClr" => matches!(key, b"hue" | b"sat" | b"lum"),
        b"sysClr" => matches!(key, b"val" | b"lastClr"),
        b"ds" => matches!(key, b"d" | b"sp"),
        b"headEnd" | b"tailEnd" => matches!(key, b"type" | b"w" | b"len"),
        b"miter" => key == b"lim",
        b"gradFill" => matches!(key, b"flip" | b"rotWithShape"),
        b"gs" => key == b"pos",
        b"lin" => matches!(key, b"ang" | b"scaled"),
        b"path" => key == b"path",
        b"fillToRect" | b"tileRect" => matches!(key, b"l" | b"t" | b"r" | b"b"),
        b"pattFill" => key == b"prst",
        b"normAutofit" => matches!(key, b"fontScale" | b"lnSpcReduction"),
        b"xfrm" => matches!(key, b"rot" | b"flipH" | b"flipV"),
        b"prstGeom" => key == b"prst",
        b"gd" => matches!(key, b"name" | b"fmla"),
        b"clrScheme" | b"fontScheme" => key == b"name",
        b"font" => matches!(key, b"script" | b"typeface"),
        b"comp" | b"gamma" | b"gray" | b"inv" | b"invGamma" => false,
        n if litchi_drawingml::color::is_transform_name(n) => key == b"val",
        _ => shape::effect_attribute(name, key),
    }
}

pub(super) fn tag<'a>(xml: &'a [u8], node: &Node) -> Result<BytesStart<'a>> {
    let mut reader = Reader::from_reader(&xml[node.span.start..node.open_end]);
    match reader.read_event()? {
        Event::Start(t) | Event::Empty(t) => Ok(t),
        _ => Err(invalid("missing property start tag")),
    }
}

/// A new value must occupy the same recognized property slot in the scope
/// where it will be inserted. A cleared slot has only the outgoing value.
pub(super) fn change(
    xml: &[u8],
    parent: &[u8],
    old: Option<&Node>,
    new: Option<&[u8]>,
    inherited: Option<&NamespaceResolver>,
) -> Result<()> {
    // Tab stops and default run properties are checked only when explicitly
    // assigned. A list edit does not consume either slot.
    fn assigned_slot<'a>(parent: &[u8], name: &'a [u8]) -> Option<&'a [u8]> {
        match (parent, name) {
            (b"pPr", b"tabLst" | b"defRPr") => Some(name),
            _ => edited_slot(parent, name),
        }
    }
    let previous = old
        .map(|n| assigned_slot(parent, n.local(xml)).ok_or_else(ambiguous))
        .transpose()?;
    if let Some(new) = new {
        // A generated value without a declaration resolves its name in the
        // owner's scope alone: its start tag need not be parsed.
        let lexical = (!super::declares_namespace(new))
            .then(|| super::start_name(new))
            .flatten();
        let (local, visible) = match lexical {
            Some(qname) => {
                let local = qname
                    .iter()
                    .position(|byte| *byte == b':')
                    .map_or(qname, |colon| &qname[colon + 1..]);
                let visible = match inherited {
                    Some(scope) => {
                        let (resolved, _) = scope.resolve_element(QName(qname));
                        super::super::geometry::is_dml(&resolved)
                            || decodes_to_dml(&resolved, Reader::from_reader(xml).decoder())?
                    },
                    None => true,
                };
                (local, visible)
            },
            None => {
                let value = root(new)?;
                let visible = match inherited {
                    // A generated child takes its owner's prefix: an owner
                    // admitted through a decoded binding reads the child
                    // through the same binding.
                    Some(scope) => {
                        member(new, &value, scope, Drawing)?
                            || decoded_member(new, &value, scope, Drawing)?
                    },
                    None => true,
                };
                (value.local(new), visible)
            },
        };
        let next = assigned_slot(parent, local).ok_or_else(ambiguous)?;
        if previous.is_some_and(|p| p != next) {
            return Err(ambiguous());
        }
        if !visible {
            return Err(ambiguous());
        }
    }
    if let Some(old) = old {
        replacement(xml, old, new, inherited)?;
    }
    Ok(())
}

/// Validate the outgoing physical subtree before splicing its replacement.
/// Unknown data may pass through only verbatim on its original owner. A
/// namespace declaration is kept, except the one that binds the outgoing
/// element's own name when the replacement keeps none of that element: its
/// scope goes with it.
fn replacement(
    xml: &[u8],
    old: &Node,
    new: Option<&[u8]>,
    inherited: Option<&NamespaceResolver>,
) -> Result<()> {
    let name = old.local(xml);
    let retained = new
        .map(|bytes| root(bytes).map(|n| (bytes, n)))
        .transpose()?
        .filter(|(bytes, n)| n.qname(bytes) == old.qname(xml));
    let after = retained
        .as_ref()
        .map(|(bytes, n)| tag(bytes, n))
        .transpose()?;
    let scope = child_scope(xml, old, inherited)?;
    for attr in tag(xml, old)?.checked_attributes() {
        let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
        // The declaration that binds the outgoing element's own name.
        let own = match attr.key.as_ref().strip_prefix(b"xmlns") {
            Some(b"") => old.prefix(xml).is_empty(),
            Some(rest) => rest
                .strip_prefix(b":")
                .is_some_and(|p| p == old.prefix(xml)),
            None => false,
        };
        if (own && retained.is_none())
            || allowed_attribute(name, attr.key.as_ref())
            // The schema's compression states of an ordinary picture.
            || (name == b"blip"
                && attr.key.as_ref() == b"cstate"
                && std::str::from_utf8(attr.value.as_ref())
                    .ok()
                    .and_then(|value| quick_xml::escape::unescape(value).ok())
                    .is_some_and(|value| {
                        matches!(&*value, "email" | "screen" | "print" | "hqprint" | "none")
                    }))
            || (name == b"blip"
                && scope.as_deref().is_some_and(|scope| {
                    let (resolved, local) = scope.resolve_attribute(attr.key);
                    local.as_ref() == b"embed" && relationship_namespace(&resolved)
                }))
        {
            continue;
        }
        if !after.as_ref().is_some_and(|t| {
            t.checked_attributes()
                .any(|a| a.is_ok_and(|a| a.key == attr.key && a.value == attr.value))
        }) {
            return Err(opaque());
        }
    }
    if old.empty
        || retained
            .as_ref()
            .is_some_and(|(bytes, n)| bytes[n.content()] == xml[old.content()])
    {
        return Ok(());
    }

    // The style ID is the value being assigned. Only its typed scalar may
    // be consumed. A mixed-content reference is never a style ID.
    if name == b"tableStyleId" {
        let raw = std::str::from_utf8(&xml[old.content()]).map_err(|_| opaque())?;
        let id = quick_xml::escape::unescape(raw).map_err(|_| opaque())?;
        if crate::table::style::Id::parse(id.trim()).is_ok() {
            return Ok(());
        }
    }
    let preserved = match retained {
        Some((bytes, ref parent)) => children(bytes, parent)?
            .into_iter()
            .map(|c| &bytes[c.span])
            .collect::<Vec<_>>(),
        None => Vec::new(),
    };
    let mut remaining = preserved.as_slice();
    let mut cursor = old.open_end;
    let kids = children(xml, old)?;
    unique(xml, old, &kids, Drawing)?;
    for kid in kids {
        whitespace(&xml[cursor..kid.span.start])?;
        cursor = kid.span.end;
        let raw = &xml[kid.span.clone()];
        if let Some(index) = remaining.iter().position(|element| *element == raw) {
            remaining = &remaining[index + 1..];
            continue;
        }
        if !allowed_child(name, kid.local(xml)) {
            return Err(opaque());
        }
        // A recognized child bound to DrawingML only through a reference is
        // the same formatting to a reader that decodes the binding.
        if let Some(scope) = scope.as_deref()
            && !member(xml, &kid, scope, Drawing)?
            && !decoded_member(xml, &kid, scope, Drawing)?
        {
            return Err(opaque());
        }
        // Only edges of the bounded grammar above can reach this recursion.
        replacement(xml, &kid, None, scope.as_deref())?;
    }
    whitespace(&xml[cursor..old.close_start])
}

fn whitespace(bytes: &[u8]) -> Result<()> {
    if bytes
        .iter()
        .all(|b| matches!(b, b' ' | b'\n' | b'\r' | b'\t'))
    {
        Ok(())
    } else {
        Err(opaque())
    }
}

/// The attribute-only writers also validate the path that supplied their
/// byte spans. Resolve direct children only, never descendants of extensions.
struct Path<'a> {
    xml: &'a [u8],
    node: Node,
    inherited: NamespaceResolver,
}

impl<'a> Path<'a> {
    fn new(xml: &'a [u8], span: Range<usize>) -> Result<Self> {
        let inherited = crate::table::shape::navigation_scope(xml, span.start)?;
        let xml = &xml[span];
        Ok(Self {
            xml,
            node: root(xml)?,
            inherited,
        })
    }

    fn descend(mut self, ns: Namespace, name: &[u8]) -> Result<Self> {
        let nodes = resolve(self.xml, &self.node, Some(&self.inherited), ns)?;
        let next = nodes
            .into_iter()
            .find(|kid| kid.local(self.xml) == name)
            .ok_or_else(ambiguous)?;
        self.inherited = element_scope(self.xml, &self.node, &self.inherited)?;
        self.node = next;
        Ok(self)
    }

    fn properties(&self) -> Result<Vec<Node>> {
        resolve(self.xml, &self.node, Some(&self.inherited), Drawing)
    }
}

pub(crate) fn connector(
    xml: &[u8],
    span: Range<usize>,
    sites: [Option<Option<(u32, u32)>>; 2],
    dml: &str,
) -> Result<Vec<u8>> {
    let change = connection_edit(xml, span, sites, dml)?;
    let mut splices = super::Splices::new();
    splices.replace(change.span, change.value);
    splices.apply(xml)
}

pub(in crate::opened) fn connection_edit(
    xml: &[u8],
    span: Range<usize>,
    sites: [Option<Option<(u32, u32)>>; 2],
    dml: &str,
) -> Result<crate::opened::geometry::Replacement> {
    fn rank(local: &[u8]) -> u8 {
        match local {
            b"cxnSpLocks" => 0,
            b"stCxn" => 1,
            b"endCxn" => 2,
            _ => 3,
        }
    }
    let owner = Path::new(xml, span.clone())?.descend(Presentation, b"nvCxnSpPr")?;
    let kids = filter_consumed(
        owner.xml,
        &owner.node,
        &children(owner.xml, &owner.node)?,
        Some(&owner.inherited),
        Presentation,
        Consumed::Only(&[b"cNvCxnSpPr"]),
    )?;
    let node = super::child(owner.xml, &kids, b"cNvCxnSpPr").ok_or_else(ambiguous)?;
    let scope = element_scope(owner.xml, &owner.node, &owner.inherited)?;
    let props = &owner.xml[node.span.clone()];
    let connections = resolve(props, &root(props)?, Some(&scope), Drawing)?;
    let mut changes = Vec::new();
    for (name, site) in ["stCxn", "endCxn"].into_iter().zip(sites) {
        let Some(site) = site else { continue };
        let Some((id, idx)) = site else {
            if super::child(props, &connections, name.as_bytes()).is_some() {
                changes.push(super::ChildChange {
                    rank: rank(name.as_bytes()),
                    bytes: None,
                });
            }
            continue;
        };
        let bytes = if let Some(old) = super::child(props, &connections, name.as_bytes()) {
            super::rewrite_properties(
                &props[old.span.clone()],
                &[
                    (b"id", Some(id.to_string().as_bytes())),
                    (b"idx", Some(idx.to_string().as_bytes())),
                ],
                &[],
                rank,
            )?
        } else {
            format!(r#"<a:{name} xmlns:a="{dml}" id="{id}" idx="{idx}"/>"#).into_bytes()
        };
        changes.push(super::ChildChange {
            rank: rank(name.as_bytes()),
            bytes: Some(bytes),
        });
    }
    let after = super::rewrite_scoped_properties(props, &[], &changes, rank, Some(&scope))?;
    Ok(crate::opened::geometry::Replacement {
        span: span.start + node.span.start..span.start + node.span.end,
        value: after,
    })
}

pub(crate) fn identity(xml: &[u8], span: Range<usize>, tag: Range<usize>) -> Result<()> {
    let start = span.start;
    let owner = Path::new(xml, span)?;
    let nv = match owner.node.local(owner.xml) {
        b"sp" => b"nvSpPr".as_slice(),
        b"pic" => b"nvPicPr",
        b"grpSp" => b"nvGrpSpPr",
        b"cxnSp" => b"nvCxnSpPr",
        b"graphicFrame" => b"nvGraphicFramePr",
        _ => return Err(ambiguous()),
    };
    let selected = owner
        .descend(Presentation, nv)?
        .descend(Presentation, b"cNvPr")?;
    if start + selected.node.span.start != tag.start {
        return Err(ambiguous());
    }
    Ok(())
}

pub(crate) fn bounds(xml: &[u8], span: Range<usize>) -> Result<()> {
    let owner = Path::new(xml, span)?;
    let transform = match owner.node.local(owner.xml) {
        b"graphicFrame" => owner.descend(Presentation, b"xfrm")?,
        b"grpSp" => owner
            .descend(Presentation, b"grpSpPr")?
            .descend(Drawing, b"xfrm")?,
        _ => owner
            .descend(Presentation, b"spPr")?
            .descend(Drawing, b"xfrm")?,
    };
    transform.properties()?;
    Ok(())
}

pub(crate) fn table(xml: &[u8], span: Range<usize>, grid: bool) -> Result<()> {
    let owner = Path::new(xml, span)?;
    let table = owner
        .descend(Drawing, b"graphic")?
        .descend(Drawing, b"graphicData")?
        .descend(Drawing, b"tbl")?;
    table.properties()?;
    if grid {
        table.descend(Drawing, b"tblGrid")?.properties()?;
    }
    Ok(())
}

fn scheme<'a>(xml: &'a [u8], local: &[u8]) -> Result<Path<'a>> {
    let owner = Path::new(xml, 0..xml.len())?;
    if !member(xml, &owner.node, &owner.inherited, Drawing)? {
        return Err(ambiguous());
    }
    let scheme = owner
        .descend(Drawing, b"themeElements")?
        .descend(Drawing, local)?;
    // The theme codec validates the contents against its typed schema too.
    // Require a lexical owner for every slot and script before re-encoding.
    let scope = element_scope(xml, &scheme.node, &scheme.inherited)?;
    for child in scheme.properties()? {
        resolve(xml, &child, Some(&scope), Drawing)?;
    }
    Ok(scheme)
}

pub(crate) fn theme_owners(xml: &[u8]) -> Result<()> {
    scheme(xml, b"clrScheme")?;
    scheme(xml, b"fontScheme")?;
    Ok(())
}

pub(crate) fn theme(xml: &[u8], local: &[u8], fragment: &[u8]) -> Result<()> {
    let scheme = scheme(xml, local)?;
    change(
        xml,
        b"themeElements",
        Some(&scheme.node),
        Some(fragment),
        Some(&scheme.inherited),
    )
}

/// The start tag of the image a picture displays (`p:blipFill/a:blip` in
/// navigation scope) and the qualified name of its relationship-namespace
/// `embed` attribute. An extension's blip or a namesake attribute in another
/// namespace is never the displayed image.
pub(crate) fn picture_embed(xml: &[u8], span: Range<usize>) -> Result<(Range<usize>, Vec<u8>)> {
    let start = span.start;
    let owner = Path::new(xml, span)?;
    if owner.node.local(owner.xml) != b"pic" {
        return Err(ambiguous());
    }
    let blip = owner
        .descend(Presentation, b"blipFill")?
        .descend(Drawing, b"blip")?;
    let scope = element_scope(blip.xml, &blip.node, &blip.inherited)?;
    let mut embed = None;
    for attr in tag(blip.xml, &blip.node)?.checked_attributes() {
        let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
        let (resolved, local) = scope.resolve_attribute(attr.key);
        if local.as_ref() == b"embed" && relationship_namespace(&resolved) {
            if embed.is_some() {
                return Err(ambiguous());
            }
            embed = Some(attr.key.as_ref().to_vec());
        }
    }
    let embed = embed.ok_or_else(|| invalid("the picture's image is not embedded"))?;
    Ok((
        start + blip.node.span.start..start + blip.node.open_end,
        embed,
    ))
}

/// Whether `resolved` names the relationships namespace, as spelled or once
/// the character references in its URI are decoded.
fn decoded_relationship_namespace(
    resolved: &quick_xml::name::ResolveResult<'_>,
    xml: &[u8],
) -> Result<bool> {
    if relationship_namespace(resolved) {
        return Ok(true);
    }
    let quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(uri)) = resolved else {
        return Ok(false);
    };
    if memchr::memchr(b'&', uri).is_none() {
        return Ok(false);
    }
    let decoded = litchi_opc::xml_namespace::decoded_uri(uri, Reader::from_reader(xml).decoder())?;
    Ok(relationship_namespace(
        &quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(decoded.as_bytes())),
    ))
}

fn relationship_namespace(namespace: &quick_xml::name::ResolveResult<'_>) -> bool {
    matches!(
        namespace,
        quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(value))
            if *value == litchi_ooxml_common::relationships::TRANSITIONAL_NAMESPACE
                || *value == litchi_ooxml_common::relationships::STRICT_NAMESPACE
    )
}
