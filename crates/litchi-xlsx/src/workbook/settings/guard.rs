//! Physical ownership and replacement boundaries for workbook settings.

use std::ops::Range;

use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

use super::{Family, Host, Snapshot, calculation, property_error, unsupported};
use crate::Result;
use crate::part_edit::{exclusively_owned, is_referenced};
use crate::raw::namespace::{SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE};

/// A tolerant graph may have discarded physical edges, including a second
/// relationship with the same Id. Check the source manifests before using
/// graph identity, even for equal assignments and proposed new parts.
pub(super) fn exclusive(opc: &OpcPackage, part: &PackURI, present: bool) -> Result<()> {
    let ambiguous = || unsupported("the package does not establish a unique property owner");
    if !opc.tolerance_report().is_clean()
        || opc
            .non_part_members()
            .iter()
            .any(|member| member.name().to_ascii_lowercase().ends_with(".rels"))
    {
        return Err(ambiguous());
    }
    // The OPC writer cannot append members alongside opaque ZIP entries.
    if !present && !opc.non_part_members().is_empty() {
        return Err(unsupported(
            "adding a property part would change opaque ZIP topology",
        ));
    }
    let root = PackURI::new("/").map_err(|_| ambiguous())?;
    for owner in std::iter::once(&root).chain(opc.iter_parts().map(|p| p.partname())) {
        if opc.has_retained_relationship_member(owner) {
            opc.plan_source_relationships(owner, opc.read_limits())
                .map_err(|_| ambiguous())?;
        }
    }
    let unique = if present {
        exclusively_owned(opc, [part]).map_err(|_| ambiguous())?
    } else {
        !is_referenced(opc, part)
    };
    if !unique {
        return Err(ambiguous());
    }
    Ok(())
}

/// Require exactly one package-level office document and one incoming
/// internal edge. The tolerant graph alone cannot prove either fact.
pub(super) fn owner(opc: &OpcPackage) -> Result<&dyn litchi_opc::Part> {
    use litchi_opc::constants::{content_type as ct, relationship_type as rt};
    let main = opc.main_document_part()?;
    let mut links = opc.rels().iter().filter(|link| {
        matches!(
            link.reltype(),
            rt::OFFICE_DOCUMENT | rt::STRICT_OFFICE_DOCUMENT
        )
    });
    let link = links.next().ok_or_else(ambiguous)?;
    if links.next().is_some()
        || link.is_external()
        || link.target_fragment().is_some()
        || link.target_query().is_some()
        || &link.target_partname()? != main.partname()
    {
        return Err(ambiguous());
    }
    exclusive(opc, main.partname(), true)?;
    // A separate metadata assignment can precede or follow these settings
    // in the same atomic batch. Neither endpoint may alias another owner's
    // document properties. The physical relationship audit above covers
    // the entire graph, including edges the tolerant reader discarded.
    let properties = Snapshot::read(opc, Host::Excel).map_err(property_error)?;
    for (family, ty) in [
        (Family::Core, ct::OPC_CORE_PROPERTIES),
        (Family::App, ct::OFC_EXTENDED_PROPERTIES),
        (Family::Custom, ct::OFC_CUSTOM_PROPERTIES),
    ] {
        let mut parts = opc.iter_parts().filter(|part| part.content_type() == ty);
        match (properties.part_name(family), parts.next()) {
            (Some(name), Some(part))
                if part.partname().is_equivalent_to(name)
                    && parts.next().is_none()
                    && exclusively_owned(opc, [name])? => {},
            // The planner can choose a numbered filename when the usual
            // name is occupied. Check its actual destination before use.
            (None, None) if !is_referenced(opc, properties.new_part_name(family)) => {},
            _ => return Err(ambiguous()),
        }
    }
    Ok(main)
}

fn ambiguous() -> crate::Error {
    unsupported("the property has competing or non-navigable XML owners")
}

// The catalog's lexical namespace comparison can disagree with a consumer
// that expands character references. Do not reconstruct namespace scopes
// from decoded attributes. Nor can a selected MCE branch prove ownership.
pub(super) fn direct(tag: &BytesStart<'_>) -> Result<()> {
    check_tag(tag, false)
}

fn check_tag(tag: &BytesStart<'_>, exclude_calculation: bool) -> Result<()> {
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| ambiguous())?;
        let name = attr.key.as_ref();
        if name == b"xmlns" || name.starts_with(b"xmlns:") {
            if attr.value.contains(&b'&') {
                return Err(ambiguous());
            }
        } else if attr.key.local_name().as_ref() == b"ProcessContent"
            || (exclude_calculation
                && calculation::KEYS
                    .iter()
                    .any(|key| key.as_bytes() == attr.key.local_name().as_ref()))
        {
            return Err(ambiguous());
        }
    }
    Ok(())
}

const APP: &[u8] = b"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const STRICT_APP: &[u8] = b"http://purl.oclc.org/ooxml/officeDocument/extendedProperties";
const SCALARS: &[&[u8]] = &[
    b"Application",
    b"Pages",
    b"Words",
    b"Characters",
    b"TotalTime",
];

/// The application codec owns only scalar text. It replaces the complete
/// content range, so a comment or processing instruction inside is material.
pub(super) fn extended(xml: &[u8]) -> Result<()> {
    let mut reader = NsReader::from_reader(xml);
    let mut depth = 0usize;
    let mut namespace = None;
    let mut scalar = false;
    let mut seen = [false; SCALARS.len()];
    loop {
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                direct(&tag)?;
                if tag.local_name().as_ref() == b"AlternateContent" {
                    return Err(ambiguous());
                }
                if scalar {
                    return Err(unsupported(
                        "an application property contains nested markup",
                    ));
                }
                let local = tag.local_name();
                let uri = match binding {
                    ResolveResult::Bound(Namespace(APP)) => Some(APP),
                    ResolveResult::Bound(Namespace(STRICT_APP)) => Some(STRICT_APP),
                    _ => None,
                };
                if depth == 0 {
                    if namespace.is_some() || uri.is_none() || local.as_ref() != b"Properties" {
                        return Err(ambiguous());
                    }
                    namespace = uri;
                } else if let Some(i) = SCALARS.iter().position(|&name| name == local.as_ref()) {
                    if depth != 1 || uri != namespace || std::mem::replace(&mut seen[i], true) {
                        return Err(ambiguous());
                    }
                    for attr in tag.checked_attributes() {
                        let key = attr.map_err(|_| ambiguous())?.key;
                        if key.as_ref() != b"xmlns" && !key.as_ref().starts_with(b"xmlns:") {
                            return Err(unsupported(
                                "an application property has unrecognized attributes",
                            ));
                        }
                    }
                    scalar = start;
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                scalar = false;
            },
            Event::Comment(_) | Event::PI(_) | Event::CData(_) | Event::Decl(_) if scalar => {
                return Err(unsupported(
                    "an application property contains non-text markup",
                ));
            },
            Event::DocType(_) => return Err(ambiguous()),
            Event::Eof if depth == 0 && namespace.is_some() => return Ok(()),
            Event::Eof => return Err(ambiguous()),
            _ => {},
        }
    }
}

/// The workbook part without `defaultThemeVersion` (ECMA-376 §18.2.28), which
/// Excel omits for a theme that is not a default one; `None` without a change.
pub(super) fn own_theme(xml: &[u8]) -> Result<Option<Vec<u8>>> {
    const KEY: &[u8] = b"defaultThemeVersion";
    // Attribute names cannot use character references.
    if memchr::memmem::find(xml, KEY).is_none() {
        return Ok(None);
    }
    let mut reader = NsReader::from_reader(xml);
    let mut depth = 0usize;
    // The depth of the outermost open `AlternateContent`.
    let mut branch = None;
    let mut hidden = false;
    loop {
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let namespace = bound(binding);
        match &event {
            Event::Start(tag) | Event::Empty(tag)
                if tag.local_name().as_ref() == b"workbookPr"
                    && main_namespace(namespace).is_some() =>
            {
                let version = version_attribute(xml, tag, KEY)?;
                if depth == 1 {
                    return version
                        .map(|span| super::splice(xml, vec![(span, String::new())]))
                        .transpose();
                }
                hidden |= branch.is_some() && version.is_some();
            },
            Event::Start(tag)
                if branch.is_none()
                    && namespace == MC
                    && tag.local_name().as_ref() == b"AlternateContent" =>
            {
                branch = Some(depth);
            },
            Event::Eof if hidden => {
                return Err(unsupported(
                    "the workbook states `defaultThemeVersion` in a compatibility branch, so Excel may ignore a changed theme; save the workbook in Excel first",
                ));
            },
            Event::Eof => return Ok(None),
            _ => {},
        }
        match event {
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if branch == Some(depth) {
                    branch = None;
                }
            },
            _ => {},
        }
    }
}

/// The unqualified attribute `key` up to its closing quote, with the space
/// before its name. The value may be empty.
fn version_attribute(xml: &[u8], tag: &BytesStart<'_>, key: &[u8]) -> Result<Option<Range<usize>>> {
    let offset = |bytes: &[u8]| (bytes.as_ptr() as usize).checked_sub(xml.as_ptr() as usize);
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| ambiguous())?;
        if attr.key.as_ref() != key {
            continue;
        }
        let name = offset(attr.key.as_ref()).ok_or_else(ambiguous)?;
        let end = offset(&attr.value).ok_or_else(ambiguous)? + attr.value.len();
        let before = xml.get(..name).ok_or_else(ambiguous)?;
        if !matches!(xml.get(end), Some(b'"' | b'\'')) {
            return Err(ambiguous());
        }
        return Ok(Some(before.trim_ascii_end().len()..end + 1));
    }
    Ok(None)
}

// CT_Workbook sequence. Require one physical slot per kind. Even an insertion
// needs the real successor's namespace and its absolute source offset.
const ORDER: &[&[u8]] = &[
    b"fileVersion",
    b"fileSharing",
    b"workbookPr",
    b"workbookProtection",
    b"bookViews",
    b"sheets",
    b"functionGroups",
    b"externalReferences",
    b"definedNames",
    b"calcPr",
    b"oleSize",
    b"customWorkbookViews",
    b"pivotCaches",
    b"smartTagPr",
    b"smartTagTypes",
    b"webPublishing",
    b"fileRecoveryPr",
    b"webPublishObjects",
    b"extLst",
];

#[derive(Default)]
pub(super) struct Layout {
    pub(super) prefix: String,
    pub(super) calculation: calculation::Attributes,
    pub(super) date: Option<Range<usize>>,
    pub(super) first: Option<Range<usize>>,
    pub(super) mode: Option<Range<usize>>,
    offsets: [Option<usize>; ORDER.len()],
    close: usize,
}

impl Layout {
    pub(super) fn insert_at(&self, name: &[u8]) -> Result<usize> {
        let index = ORDER
            .iter()
            .position(|&n| n == name)
            .ok_or_else(ambiguous)?;
        Ok(self.offsets[index..]
            .iter()
            .flatten()
            .next()
            .copied()
            .unwrap_or(self.close))
    }
}

/// Only the unqualified attribute's quoted value can be replaced. An
/// absent attribute gets a zero-length range just after the tag name.
/// All other bytes, including namespace declarations, stay in place.
pub(super) fn attribute(
    xml: &[u8],
    start: usize,
    tag: &BytesStart<'_>,
    key: &[u8],
) -> Result<Range<usize>> {
    let at = start + 1 + tag.name().as_ref().len();
    let mut value = None;
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| ambiguous())?;
        if attr.key.local_name().as_ref() != key {
            continue;
        }
        if attr.key.as_ref() != key || value.is_some() {
            return Err(ambiguous());
        }
        let offset = (attr.value.as_ptr() as usize)
            .checked_sub(xml.as_ptr() as usize)
            .ok_or_else(ambiguous)?;
        let end = offset.checked_add(attr.value.len()).ok_or_else(ambiguous)?;
        if offset <= at
            || end > start + 1 + tag.as_ref().len()
            || xml.get(offset..end) != Some(attr.value.as_ref())
            || offset == end
        {
            return Err(ambiguous());
        }
        value = Some(offset..end);
    }
    Ok(value.unwrap_or(at..at))
}

pub(super) const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";
const AC: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac";
pub(super) const X14: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
pub(super) const X15: &[u8] = b"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
pub(super) const REVISION: &[u8] =
    b"http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

// Workbook settings and structural edits accept the same SpreadsheetML
// dialects. A missing binding cannot identify a workbook or its extensions.
pub(super) fn bound(binding: ResolveResult<'_>) -> &[u8] {
    match binding {
        ResolveResult::Bound(Namespace(uri)) => uri,
        _ => b"",
    }
}

#[inline(never)]
pub(super) fn main_namespace(uri: &[u8]) -> Option<&'static [u8]> {
    [SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE]
        .into_iter()
        .find(|&known| uri == known)
}

// Excel stores the original folder in a choice between an empty absPath
// and nothing. Admit only that entire physical shape. A fallback, wrapper
// or additional choice could introduce an independent settings owner.
pub(super) fn folder_choice(reader: &mut NsReader<&[u8]>, calculation: bool) -> Result<()> {
    match reader.read_resolved_event().map_err(|_| ambiguous())? {
        (ResolveResult::Bound(Namespace(uri)), Event::Start(tag))
            if uri == MC && tag.local_name().as_ref() == b"Choice" =>
        {
            check_tag(&tag, calculation)?
        },
        _ => return Err(ambiguous()),
    }
    match reader.read_resolved_event().map_err(|_| ambiguous())? {
        (ResolveResult::Bound(Namespace(uri)), Event::Empty(tag))
            if uri == AC && tag.local_name().as_ref() == b"absPath" =>
        {
            check_tag(&tag, calculation)?
        },
        _ => return Err(ambiguous()),
    }
    for name in [b"Choice".as_slice(), b"AlternateContent"] {
        match reader.read_resolved_event().map_err(|_| ambiguous())? {
            (ResolveResult::Bound(Namespace(uri)), Event::End(tag))
                if uri == MC && tag.local_name().as_ref() == name => {},
            _ => return Err(ambiguous()),
        }
    }
    Ok(())
}

pub(super) fn workbook(xml: &[u8], sheets: usize) -> Result<Layout> {
    resolve(xml, sheets, false, None)
}

pub(super) fn calculation(xml: &[u8], sheets: usize) -> Result<Layout> {
    resolve(xml, sheets, true, None)
}

pub(super) fn properties(
    xml: &[u8],
    sheets: usize,
    attrs: &mut super::properties::Attributes,
) -> Result<Layout> {
    resolve(xml, sheets, false, Some(attrs))
}

fn resolve(
    xml: &[u8],
    sheets: usize,
    calculation: bool,
    mut properties: Option<&mut super::properties::Attributes>,
) -> Result<Layout> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut depth = 0usize;
    let mut namespace = None;
    let mut layout = Layout::default();
    let mut previous: Option<usize> = None;
    let mut views = false;
    let mut catalog = false;
    let mut extension = false;
    let mut tabs = 0usize;
    loop {
        let at = origin
            .offset(reader.buffer_position())
            .ok_or_else(ambiguous)?;
        let (binding, event) = reader.read_resolved_event().map_err(|_| ambiguous())?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                check_tag(
                    &tag,
                    calculation && !(depth == 1 && tag.local_name().as_ref() == b"calcPr"),
                )?;
                let local = tag.local_name();
                let name = local.as_ref();
                if depth > 1
                    && ((properties.is_some() && name == b"workbookProtection")
                        || previous.is_some_and(|i| ORDER[i] == b"workbookProtection"))
                {
                    return Err(ambiguous());
                }
                let binding = bound(binding);
                if name == b"AlternateContent" {
                    if depth != 1 || !start || binding != MC {
                        return Err(ambiguous());
                    }
                    folder_choice(&mut reader, calculation)?;
                    continue;
                }
                if depth == 1 && !start && name == b"revisionPtr" && binding == REVISION {
                    continue;
                }
                // Excel also emits an empty x14 marker in Strict documents.
                // Admit only that marker directly under a workbook extension.
                if depth == 3
                    && extension
                    && !start
                    && name == b"workbookPr"
                    && binding == X14
                    && tag
                        .checked_attributes()
                        .all(|a| a.is_ok_and(|a| a.key.as_namespace_binding().is_some()))
                {
                    continue;
                }
                // The x15 workbookPr in a workbook extension carries
                // chart tracking settings, independent of the date system.
                if depth == 3
                    && previous == Some(ORDER.len() - 1)
                    && !start
                    && name == b"workbookPr"
                    && binding == X15
                {
                    continue;
                }
                let uri = main_namespace(binding);
                if depth == 2 {
                    extension = previous == Some(ORDER.len() - 1)
                        && start
                        && name == b"ext"
                        && uri == namespace;
                }
                if depth == 0 {
                    if !start || namespace.is_some() || uri.is_none() || name != b"workbook" {
                        return Err(ambiguous());
                    }
                    namespace = uri;
                    if let Some(prefix) = tag.name().prefix() {
                        layout.prefix = format!(
                            "{}:",
                            std::str::from_utf8(prefix.as_ref()).map_err(|_| ambiguous())?
                        );
                    }
                } else if depth == 1 {
                    let index = ORDER
                        .iter()
                        .position(|&n| n == name)
                        .ok_or_else(ambiguous)?;
                    if uri != namespace || previous.is_some_and(|p| index <= p) {
                        return Err(ambiguous());
                    }
                    previous = Some(index);
                    layout.offsets[index] = Some(at);
                    if let Some(props) = properties.as_deref_mut() {
                        props.collect(xml, at, &tag)?;
                    }
                    match name {
                        b"workbookPr" => layout.date = Some(attribute(xml, at, &tag, b"date1904")?),
                        b"calcPr" => {
                            layout.mode = Some(attribute(xml, at, &tag, b"calcMode")?);
                            if calculation {
                                for (range, key) in
                                    layout.calculation.ranges.iter_mut().zip(calculation::KEYS)
                                {
                                    *range = attribute(xml, at, &tag, key.as_bytes())?;
                                }
                                layout.calculation.parse(xml)?;
                            }
                        },
                        b"bookViews" if start => views = true,
                        b"sheets" if start => catalog = true,
                        // Other protection metadata can be inspected but blocks settings edits.
                        b"workbookProtection" if properties.as_ref().is_none_or(|p| p.editing) => {
                            for attr in tag.checked_attributes() {
                                let key = attr.map_err(|_| ambiguous())?.key;
                                if key.as_namespace_binding().is_none()
                                    && !matches!(key.as_ref(), b"lockStructure" | b"lockWindows")
                                {
                                    return Err(unsupported(
                                        "workbook protection contains other restrictions",
                                    ));
                                }
                            }
                        },
                        b"bookViews" | b"sheets" => return Err(ambiguous()),
                        _ => {},
                    }
                } else if depth == 2 && views {
                    if uri != namespace || name != b"workbookView" || layout.first.is_some() {
                        return Err(ambiguous());
                    }
                    layout.first = Some(attribute(xml, at, &tag, b"firstSheet")?);
                } else if depth == 2 && catalog {
                    if uri != namespace || name != b"sheet" {
                        return Err(ambiguous());
                    }
                    tabs += 1;
                } else if matches!(
                    name,
                    b"workbookPr"
                        | b"bookViews"
                        | b"workbookView"
                        | b"calcPr"
                        | b"sheets"
                        | b"sheet"
                ) {
                    return Err(ambiguous());
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(ambiguous)?;
                if depth == 1 {
                    if views && layout.first.is_none() {
                        return Err(ambiguous());
                    }
                    views = false;
                    catalog = false;
                } else if depth == 0 {
                    layout.close = at;
                }
            },
            Event::DocType(_) => return Err(ambiguous()),
            Event::Eof if depth == 0 && layout.close > 0 && tabs > 0 && tabs == sheets => {
                return Ok(layout);
            },
            Event::Eof => return Err(ambiguous()),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn folder_choice_cannot_hide_a_property_owner() {
        let xml = format!(
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:c="{}" xmlns:x="{}"><workbookPr/><c:AlternateContent><c:Choice Requires="x"><x:absPath url="folder"/></c:Choice></c:AlternateContent><sheets><sheet/></sheets></workbook>"#,
            std::str::from_utf8(MC).unwrap(),
            std::str::from_utf8(AC).unwrap()
        );
        assert!(workbook(xml.as_bytes(), 1).is_ok());
        for replacement in [
            "<calcPr/>",
            "<c:Fallback><workbookPr/></c:Fallback>",
            "<c:Choice Requires='x'><bookViews/></c:Choice>",
        ] {
            let changed = xml.replace(
                "</c:AlternateContent>",
                &format!("{replacement}</c:AlternateContent>"),
            );
            assert!(workbook(changed.as_bytes(), 1).is_err());
        }
    }

    #[test]
    fn a_changed_theme_drops_only_its_version() {
        let book = |inner: &str| {
            format!(
                r#"<x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:c="http://schemas.openxmlformats.org/markup-compatibility/2006">{inner}<x:sheets/></x:workbook>"#
            )
        };
        for (before, after) in [
            (
                "<x:workbookPr defaultThemeVersion='124226'/>",
                Some("<x:workbookPr/>"),
            ),
            (
                "<x:workbookPr date1904=\"1\"\n defaultThemeVersion = \"202300\" codeName=\"A\"></x:workbookPr>",
                Some("<x:workbookPr date1904=\"1\" codeName=\"A\"></x:workbookPr>"),
            ),
            (
                "<x:workbookPr defaultThemeVersion=\"\" codeName='A'/>",
                Some("<x:workbookPr codeName='A'/>"),
            ),
            (
                "<x:workbookPr xmlns:q='urn:q' q:defaultThemeVersion='1'/>",
                None,
            ),
            (
                "<x:workbookPr xmlns:q='urn:q' q:defaultThemeVersion='1' defaultThemeVersion='2'/>",
                Some("<x:workbookPr xmlns:q='urn:q' q:defaultThemeVersion='1'/>"),
            ),
            ("<!-- defaultThemeVersion='1' -->", None),
            ("<x:workbookPr codeName='defaultThemeVersion'/>", None),
            ("<x:workbookPr/>", None),
        ] {
            assert_eq!(
                own_theme(book(before).as_bytes()).unwrap(),
                after.map(|after| book(after).into_bytes()),
                "{before}"
            );
        }
        // Excel may or may not read this branch.
        let hidden = "<c:AlternateContent><c:Choice><x:workbookPr defaultThemeVersion='1'/></c:Choice></c:AlternateContent>";
        assert!(own_theme(book(hidden).as_bytes()).is_err());
    }
}
