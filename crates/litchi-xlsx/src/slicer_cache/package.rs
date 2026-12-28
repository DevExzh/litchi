//! OPC ownership for workbook Slicer Cache parts.
//!
//! The cache definition codec remains in the parent module. This layer owns
//! only the workbook extension, relationship, part, and orphan invariants so
//! callers can use the same cache values for semantic validation and package
//! persistence.

use super::{
    Cache, Result, SLICER_CACHE_CONTENT_TYPE, SLICER_CACHE_RELATIONSHIP_TYPE, invalid, validate,
};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{BlobPart, OpcPackage, PackURI, SourceLimits};
use quick_xml::XmlVersion;
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::collections::HashSet;

const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const SML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SML: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const INTEGRATION_URI: &str = "{BBE1A952-AA13-448E-AADC-164F8A28A991}";
const MAX_REWRITE_BYTES: usize = 32 * 1024 * 1024;
const MAX_REFERENCES: usize = 65_536;
const MAX_DEPTH: usize = 256;

/// Load every Slicer Cache relationship listed by the workbook integration
/// extension. Cache binaries and retained XML remain inert.
pub fn load_slicer_caches(package: &OpcPackage) -> Result<Vec<Cache>> {
    let limits = package.read_limits();
    load_slicer_caches_limited(package, &limits)
}

pub(crate) fn load_slicer_caches_limited(
    package: &OpcPackage,
    limits: &SourceLimits,
) -> Result<Vec<Cache>> {
    reject_root_relationship(package)?;
    let workbook = package.main_document_part()?;
    crate::raw::check_xml_limits(workbook.blob(), limits)?;
    let (core, rel, ids) = integration_ids(workbook.blob())?;
    let _ = (core, rel);
    let mut seen_ids = HashSet::new();
    let mut seen_targets = HashSet::new();
    let mut output = Vec::with_capacity(ids.len());

    for id in ids {
        if !seen_ids.insert(id.clone()) {
            return Err(invalid(format!("duplicate Slicer Cache reference '{id}'")));
        }
        let relationship = workbook
            .rels()
            .get(&id)
            .ok_or_else(|| invalid(format!("missing Slicer Cache relationship '{id}'")))?;
        if relationship.reltype() != SLICER_CACHE_RELATIONSHIP_TYPE || relationship.is_external() {
            return Err(invalid(format!(
                "Slicer Cache reference '{id}' must target an internal Slicer Cache relationship"
            )));
        }
        let target = relationship.target_partname()?;
        if !seen_targets.insert(target.to_string()) {
            return Err(invalid(format!(
                "multiple Slicer Cache references target '{target}'"
            )));
        }
        let part = package.get_part(&target)?;
        if part.content_type() != SLICER_CACHE_CONTENT_TYPE {
            return Err(invalid(format!(
                "Slicer Cache part '{target}' has content type '{}'",
                part.content_type()
            )));
        }
        if !part.rels().is_empty() {
            return Err(invalid(format!(
                "Slicer Cache part '{target}' has forbidden outbound relationships"
            )));
        }
        output.push(Cache {
            relationship_id: id,
            part_name: target.to_string(),
            definition: super::parse_limited(part.blob(), limits)?,
        });
    }

    for relationship in workbook
        .rels()
        .iter()
        .filter(|relationship| relationship.reltype() == SLICER_CACHE_RELATIONSHIP_TYPE)
    {
        if !seen_ids.contains(relationship.r_id()) {
            return Err(invalid(format!(
                "unreferenced Slicer Cache relationship '{}'",
                relationship.r_id()
            )));
        }
    }
    for part in package
        .iter_parts()
        .filter(|part| part.content_type() == SLICER_CACHE_CONTENT_TYPE)
    {
        if !seen_targets.contains(part.partname().as_str())
            && !package
                .inbound(part.partname())
                .excluding(litchi_opc::Exclude::Owners(&[part.partname()]))
                .any()
        {
            return Err(invalid(format!(
                "orphan Slicer Cache part '{}'",
                part.partname()
            )));
        }
    }
    validate_set(&output)?;
    Ok(output)
}

fn preflight_slicer_cache_insertion(
    package: &OpcPackage,
    value: &Cache,
    limits: &SourceLimits,
) -> Result<()> {
    validate(&value.definition)?;
    crate::raw::check_new_part_count(package, 1, limits)?;
    let workbook_name = package.main_document_part()?.partname().clone();
    let uri = crate::slicer::raw::validate_cache_identity_fields(
        &value.relationship_id,
        &value.part_name,
        workbook_name.base_uri(),
        limits,
    )?;
    crate::raw::check_new_relationship_identity(
        package,
        &workbook_name,
        &value.relationship_id,
        &uri,
    )?;
    let existing = load_slicer_caches_limited(package, limits)?;
    validate_set(existing.iter().chain(std::iter::once(value)))?;
    Ok(())
}

/// Add one Slicer Cache part and append its workbook integration reference.
/// The operation is staged on a package clone so malformed graphs cannot
/// partially mutate the caller's package.
///
/// Adding a cache changes the package, so a signed package is refused with
/// [`crate::Error::Signed`]: remove the signature explicitly first
/// ([`OpcPackage::unsign`]).
pub(crate) fn store_slicer_cache(package: &mut OpcPackage, value: &Cache) -> Result<()> {
    let limits = package.read_limits();
    store_slicer_cache_limited(package, value, &limits)
}

pub(crate) fn store_slicer_cache_limited(
    package: &mut OpcPackage,
    value: &Cache,
    limits: &SourceLimits,
) -> Result<()> {
    validate(&value.definition)?;
    preflight_slicer_cache_insertion(package, value, limits)?;
    let workbook_name = package.main_document_part()?.partname().clone();
    let uri = crate::slicer::raw::validate_cache_identity_fields(
        &value.relationship_id,
        &value.part_name,
        workbook_name.base_uri(),
        limits,
    )?;
    let additions = [(
        value.relationship_id.clone(),
        SLICER_CACHE_RELATIONSHIP_TYPE.to_owned(),
        uri.relative_ref(workbook_name.base_uri()),
    )];
    let budget = crate::raw::prepare_package_budget(package, &workbook_name, &additions, limits)?;
    let mut staged = package.clone();
    let prepared = crate::slicer::raw::prepare_cache(
        crate::slicer::raw::Cache {
            relationship_id: value.relationship_id.clone(),
            part_name: value.part_name.clone(),
            definition: value.definition.clone(),
        },
        workbook_name.base_uri(),
        limits,
    )?;
    store_slicer_cache_prepared_in_place_with_budget(&mut staged, &prepared, limits, &budget)?;
    *package = staged;
    Ok(())
}

pub(crate) fn store_slicer_cache_prepared_in_place(
    package: &mut OpcPackage,
    prepared: &crate::slicer::raw::PreparedCache,
    limits: &SourceLimits,
) -> Result<()> {
    let workbook_name = package.main_document_part()?.partname().clone();
    let additions = [(
        prepared.value.relationship_id.clone(),
        SLICER_CACHE_RELATIONSHIP_TYPE.to_owned(),
        prepared.uri.relative_ref(workbook_name.base_uri()),
    )];
    let budget = crate::raw::prepare_package_budget(package, &workbook_name, &additions, limits)?;
    store_slicer_cache_prepared_in_place_with_budget(package, prepared, limits, &budget)
}

pub(crate) fn store_slicer_cache_prepared_in_place_with_budget(
    package: &mut OpcPackage,
    prepared: &crate::slicer::raw::PreparedCache,
    limits: &SourceLimits,
    budget: &crate::raw::PackageBudget,
) -> Result<()> {
    let value = &prepared.value;
    let xml = &prepared.xml;
    let workbook_name = package.main_document_part()?.partname().clone();
    let existing = load_slicer_caches_limited(package, limits)?;
    if existing.iter().any(|cache| {
        cache
            .definition
            .name
            .eq_ignore_ascii_case(&value.definition.name)
    }) {
        return Err(invalid(format!(
            "duplicate Slicer Cache name '{}'",
            value.definition.name
        )));
    }
    validate_set(existing.iter().chain(std::iter::once(value)))?;

    validate_relationship_id(&value.relationship_id)?;
    let uri = prepared.uri.clone();
    crate::raw::check_part_member_name(&uri, limits)?;
    if !uri.as_str().starts_with("/xl/slicerCaches/") || !uri.as_str().ends_with(".xml") {
        return Err(invalid(format!(
            "Slicer Cache part '{uri}' must be under /xl/slicerCaches and end in .xml"
        )));
    }
    let workbook = package.get_part(&workbook_name)?;
    if workbook.rels().get(&value.relationship_id).is_some() {
        return Err(invalid(format!(
            "workbook relationship ID '{}' already exists",
            value.relationship_id
        )));
    }
    match package.get_part(&uri) {
        Ok(_) => {
            return Err(invalid(format!(
                "Slicer Cache target '{uri}' already exists"
            )));
        },
        Err(litchi_opc::OpcError::PartNotFound(_)) => {},
        Err(error) => return Err(error.into()),
    }
    let ids = existing
        .iter()
        .map(|cache| cache.relationship_id.clone())
        .chain(std::iter::once(value.relationship_id.clone()))
        .collect::<Vec<_>>();
    let updated = rewrite_or_insert(
        workbook.blob(),
        &ids,
        INTEGRATION_URI,
        "slicerCaches",
        "slicerCache",
        X14,
        limits,
        |replacement_len| {
            crate::raw::check_part_budget_with_ledger(
                package,
                budget,
                1,
                xml.len(),
                &[(&workbook_name, replacement_len)],
                limits,
            )
        },
    )?;
    crate::signature_policy::ensure_unsigned(package)?;
    package.try_add_part(Box::new(BlobPart::new(
        uri.clone(),
        SLICER_CACHE_CONTENT_TYPE.into(),
        xml.clone(),
    )))?;
    package
        .get_part_mut(&workbook_name)?
        .rels_mut()
        .add_relationship(
            SLICER_CACHE_RELATIONSHIP_TYPE.into(),
            uri.relative_ref(workbook_name.base_uri()),
            value.relationship_id.clone(),
            false,
        );
    package.get_part_mut(&workbook_name)?.set_blob(updated);
    package.source_content_types(*limits)?;
    Ok(())
}

fn validate_set<'a>(caches: impl IntoIterator<Item = &'a Cache>) -> Result<()> {
    let caches = caches.into_iter();
    let (lower, upper) = caches.size_hint();
    if upper.unwrap_or(lower) > MAX_REFERENCES {
        return Err(invalid("Slicer Cache reference count exceeds the limit"));
    }
    let mut names = HashSet::new();
    let mut uids = HashSet::new();
    let caches = caches.collect::<Vec<_>>();
    let all_uids = caches.iter().any(|cache| cache.definition.uid.is_some());
    for cache in caches {
        validate(&cache.definition)?;
        validate_relationship_id(&cache.relationship_id)?;
        if !names.insert(cache.definition.name.to_ascii_lowercase()) {
            return Err(invalid("duplicate Slicer Cache name"));
        }
        match &cache.definition.uid {
            Some(uid) if !uids.insert(uid.to_ascii_lowercase()) => {
                return Err(invalid("duplicate Slicer Cache uid"));
            },
            None if all_uids => {
                return Err(invalid(
                    "Slicer Cache uid must be present on every cache or none",
                ));
            },
            _ => {},
        }
    }
    Ok(())
}

fn reject_root_relationship(package: &OpcPackage) -> Result<()> {
    if package
        .rels()
        .iter()
        .any(|relationship| relationship.reltype() == SLICER_CACHE_RELATIONSHIP_TYPE)
    {
        return Err(invalid(
            "package root cannot source a Slicer Cache relationship",
        ));
    }
    for part in package.iter_parts() {
        if part.partname() == package.main_document_part()?.partname() {
            continue;
        }
        if part
            .rels()
            .iter()
            .any(|relationship| relationship.reltype() == SLICER_CACHE_RELATIONSHIP_TYPE)
        {
            return Err(invalid(format!(
                "non-workbook part '{}' sources a Slicer Cache relationship",
                part.partname()
            )));
        }
    }
    Ok(())
}

fn integration_ids(xml: &[u8]) -> Result<(&'static str, &'static str, Vec<String>)> {
    let (core, rel) = root_namespaces(xml)?;
    let mut reader = NsReader::from_reader(xml);
    let decoder = reader.decoder();
    let mut depth = 0usize;
    let mut in_extension = false;
    let mut in_caches = false;
    let mut extension_seen = false;
    let mut ids = Vec::new();
    loop {
        let event = reader
            .read_resolved_event()
            .map_err(|error| invalid(format!("Slicer Cache integration XML: {error}")))?;
        let (namespace, event) = event;
        match event {
            Event::Start(element) => {
                if depth == 2
                    && exact(&namespace, core)
                    && element.local_name().as_ref() == b"ext"
                    && attribute(&element, b"uri", decoder)?
                        .is_some_and(|value| value.eq_ignore_ascii_case(INTEGRATION_URI))
                {
                    if extension_seen {
                        return Err(invalid("duplicate Slicer Cache integration extension"));
                    }
                    extension_seen = true;
                    in_extension = true;
                } else if in_extension
                    && exact(&namespace, X14)
                    && element.local_name().as_ref() == b"slicerCaches"
                {
                    if in_caches {
                        return Err(invalid("duplicate slicerCaches element"));
                    }
                    in_caches = true;
                } else if in_caches
                    && exact(&namespace, X14)
                    && element.local_name().as_ref() == b"slicerCache"
                {
                    return Err(invalid("non-empty slicerCache element is not supported"));
                }
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| invalid("XML depth overflow"))?;
                if depth > MAX_DEPTH {
                    return Err(invalid("Slicer Cache integration XML is too deep"));
                }
            },
            Event::Empty(element) => {
                if in_caches
                    && exact(&namespace, X14)
                    && element.local_name().as_ref() == b"slicerCache"
                {
                    let id = attribute(&element, b"r:id", reader.decoder())?
                        .ok_or_else(|| invalid("slicerCache is missing r:id"))?;
                    ids.push(id);
                    if ids.len() > MAX_REFERENCES {
                        return Err(invalid("Slicer Cache reference count exceeds the limit"));
                    }
                }
            },
            Event::End(element) => {
                if depth == 0 {
                    return Err(invalid(
                        "unexpected Slicer Cache integration closing element",
                    ));
                }
                depth -= 1;
                if in_caches
                    && exact(&namespace, X14)
                    && element.local_name().as_ref() == b"slicerCaches"
                {
                    in_caches = false;
                } else if in_extension
                    && exact(&namespace, core)
                    && element.local_name().as_ref() == b"ext"
                {
                    in_extension = false;
                }
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
    }
    if depth != 0 || in_extension || in_caches {
        return Err(invalid("incomplete Slicer Cache integration XML"));
    }
    Ok((core, rel, ids))
}

fn rewrite_or_insert(
    xml: &[u8],
    ids: &[String],
    uri: &str,
    list: &str,
    item: &str,
    family_ns: &str,
    limits: &SourceLimits,
    mut admit: impl FnMut(usize) -> Result<()>,
) -> Result<Vec<u8>> {
    let (core, rel) = root_namespaces(xml)?;
    edit_extension(xml, core, uri, limits, &mut admit, &mut |_| {
        integration_fragment(core, rel, uri, family_ns, list, item, ids, limits)
    })
}

// Only the selected extension is replaced. Keep siblings, prefixes and
// unknown payloads even when the list was originally empty.
pub(crate) fn edit_extension(
    xml: &[u8],
    core: &str,
    uri: &str,
    limits: &SourceLimits,
    admit: &mut dyn FnMut(usize) -> Result<()>,
    change: &mut dyn FnMut(Option<&[u8]>) -> Result<Vec<u8>>,
) -> Result<Vec<u8>> {
    let mut inside = false;
    let mut insert = None;
    let mut close = None;
    let mut empty = None;
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let decoder = reader.decoder();
    let mut depth = 0usize;
    let mut start = None;
    let mut end = None;
    loop {
        let offset = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("Slicer Cache XML offset overflow"))?;
        let event = reader
            .read_resolved_event()
            .map_err(|error| invalid(format!("Slicer Cache integration XML: {error}")))?;
        let (namespace, event) = event;
        match event {
            Event::Start(ref tag) | Event::Empty(ref tag)
                if depth == 1
                    && exact(&namespace, core)
                    && tag.local_name().as_ref() == b"extLst" =>
            {
                if insert.is_some() || empty.is_some() {
                    return Err(invalid("duplicate extension list"));
                }
                if matches!(event, Event::Empty(_)) {
                    let at = origin
                        .offset(reader.buffer_position())
                        .ok_or_else(|| invalid("invalid extension offset"))?;
                    empty = Some((at, tag.name().as_ref().to_vec()));
                } else {
                    inside = true;
                    depth += 1;
                }
            },
            Event::Start(element)
                if inside
                    && depth == 2
                    && exact(&namespace, core)
                    && element.local_name().as_ref() == b"ext"
                    && attribute(&element, b"uri", decoder)?
                        .is_some_and(|value| value.eq_ignore_ascii_case(uri)) =>
            {
                if start.is_some() {
                    return Err(invalid("duplicate integration extension"));
                }
                start = Some(offset);
                depth += 1;
            },
            Event::Empty(element)
                if inside
                    && depth == 2
                    && exact(&namespace, core)
                    && element.local_name().as_ref() == b"ext"
                    && attribute(&element, b"uri", decoder)?
                        .is_some_and(|value| value.eq_ignore_ascii_case(uri)) =>
            {
                if start.is_some() {
                    return Err(invalid("duplicate integration extension"));
                }
                start = Some(offset);
                end = Some(
                    origin
                        .offset(reader.buffer_position())
                        .ok_or_else(|| invalid("Slicer Cache XML offset overflow"))?,
                );
            },
            Event::End(element) => {
                if depth == 0 {
                    return Err(invalid("unexpected Slicer Cache XML close"));
                }
                depth -= 1;
                if depth == 0 {
                    close = Some(offset)
                }
                if depth == 1 && inside {
                    insert = Some(offset);
                    inside = false;
                }
                if inside
                    && start.is_some()
                    && end.is_none()
                    && depth == 2
                    && exact(&namespace, core)
                    && element.local_name().as_ref() == b"ext"
                {
                    end = Some(
                        origin
                            .offset(reader.buffer_position())
                            .ok_or_else(|| invalid("Slicer Cache XML offset overflow"))?,
                    );
                }
            },
            Event::Start(_) => depth += 1,
            Event::Empty(_) => {},
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
        if depth > MAX_DEPTH {
            return Err(invalid("Slicer Cache integration XML is too deep"));
        }
    }
    let (range, fragment) = if let (Some(start), Some(end)) = (start, end) {
        (start..end, change(Some(&xml[start..end]))?)
    } else {
        let mut bytes = change(None)?;
        if let Some(at) = insert {
            (at..at, bytes)
        } else if let Some((at, name)) = empty {
            bytes.insert(0, b'>');
            bytes.extend_from_slice(b"</");
            bytes.extend_from_slice(&name);
            bytes.push(b'>');
            (at - 2..at, bytes)
        } else {
            let at = close.ok_or_else(|| invalid("missing XML closing element"))?;
            let mut content = format!(r#"<extLst xmlns="{core}">"#).into_bytes();
            content.extend_from_slice(&bytes);
            content.extend_from_slice(b"</extLst>");
            (at..at, content)
        }
    };
    let size = (xml.len() - range.len())
        .checked_add(fragment.len())
        .ok_or_else(|| invalid("Slicer Cache rewrite size overflow"))?;
    if size > MAX_REWRITE_BYTES || size as u64 > limits.max_part_bytes() {
        return Err(invalid("rewritten Slicer Cache XML exceeds limit"));
    }
    admit(size)?;
    let mut output = Vec::with_capacity(size);
    output.extend_from_slice(&xml[..range.start]);
    output.extend_from_slice(&fragment);
    output.extend_from_slice(&xml[range.end..]);
    Ok(output)
}

fn integration_fragment(
    core: &str,
    rel: &str,
    uri: &str,
    family_ns: &str,
    list: &str,
    item: &str,
    ids: &[String],
    limits: &SourceLimits,
) -> Result<Vec<u8>> {
    let maximum = crate::raw::output_ceiling(limits).min(MAX_REWRITE_BYTES);
    let mut output = super::BoundedXml::new(maximum, "Slicer Cache integration XML");
    output.append(b"<ext xmlns=\"")?;
    output.escape(core)?;
    output.append(b"\" uri=\"")?;
    output.escape(uri)?;
    output.append(b"\"><f:")?;
    output.append(list.as_bytes())?;
    output.append(b" xmlns:f=\"")?;
    output.escape(family_ns)?;
    output.append(b"\" xmlns:r=\"")?;
    output.escape(rel)?;
    output.append(b"\">")?;
    for id in ids {
        output.append(b"<f:")?;
        output.append(item.as_bytes())?;
        output.append(b" r:id=\"")?;
        output.escape(id)?;
        output.append(b"\"/>")?;
    }
    output.append(b"</f:")?;
    output.append(list.as_bytes())?;
    output.append(b"></ext>")?;
    Ok(output.finish())
}

fn root_namespaces(xml: &[u8]) -> Result<(&'static str, &'static str)> {
    let mut reader = NsReader::from_reader(xml);
    loop {
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| invalid(format!("workbook XML: {error}")))?;
        match event {
            Event::Start(element) => {
                if element.local_name().as_ref() != b"workbook" {
                    return Err(invalid("workbook XML has an invalid root"));
                }
                return match namespace {
                    ResolveResult::Bound(Namespace(value)) if value == SML.as_bytes() => {
                        Ok((SML, REL))
                    },
                    ResolveResult::Bound(Namespace(value)) if value == STRICT_SML.as_bytes() => {
                        Ok((STRICT_SML, STRICT_REL))
                    },
                    ResolveResult::Unbound
                    | ResolveResult::Bound(_)
                    | ResolveResult::Unknown(_) => {
                        Err(invalid("unsupported SpreadsheetML workbook namespace"))
                    },
                };
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::Eof => return Err(invalid("workbook XML root is missing")),
            Event::End(_)
            | Event::Empty(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
    }
}

fn attribute(element: &BytesStart<'_>, name: &[u8], decoder: Decoder) -> Result<Option<String>> {
    for item in element.checked_attributes() {
        let item = item.map_err(|error| invalid(error.to_string()))?;
        if item.key.as_ref() == name {
            return Ok(Some(
                item.decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
                    .map_err(|error| invalid(error.to_string()))?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

fn exact(namespace: &ResolveResult<'_>, value: &str) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(namespace)) if *namespace == value.as_bytes())
}

fn validate_relationship_id(value: &str) -> Result<()> {
    if value.is_empty()
        || !value.bytes().enumerate().all(|(index, byte)| {
            (index == 0 && (byte.is_ascii_alphabetic() || byte == b'_'))
                || (index > 0
                    && (byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.')))
        })
    {
        return Err(invalid(format!(
            "invalid Slicer Cache relationship ID '{value}'"
        )));
    }
    Ok(())
}

#[cfg(test)]
mod native_guid_tests {
    use super::*;

    #[test]
    fn mixed_case_guid_is_one_integration_owner_for_reads_and_rewrites() {
        for uri in [
            INTEGRATION_URI.to_owned(),
            INTEGRATION_URI.to_ascii_lowercase(),
            "{BBE1A952-AA13-448e-AADC-164F8A28A991}".into(),
        ] {
            let extension = format!(
                r#"<ext uri="{uri}"><x14:slicerCaches xmlns:x14="{X14}"><x14:slicerCache r:id="one"/></x14:slicerCaches></ext>"#
            );
            let xml = format!(
                r#"<workbook xmlns="{SML}" xmlns:r="{REL}"><sheets/><extLst>{extension}</extLst></workbook>"#
            );
            assert_eq!(integration_ids(xml.as_bytes()).unwrap().2, ["one"]);
            let rewritten = rewrite_or_insert(
                xml.as_bytes(),
                &["two".into()],
                INTEGRATION_URI,
                "slicerCaches",
                "slicerCache",
                X14,
                &SourceLimits::default(),
                |_| Ok(()),
            )
            .unwrap();
            assert_eq!(integration_ids(&rewritten).unwrap().2, ["two"]);
            let duplicate = xml.replace("</extLst>", &format!("{extension}</extLst>"));
            assert!(integration_ids(duplicate.as_bytes()).is_err());
        }
    }

    #[test]
    fn cache_insertion_reuses_the_existing_extension_list() {
        for list in ["<extLst><ext uri='keep'/></extLst>", "<extLst/>"] {
            let xml = format!(r#"<workbook xmlns="{SML}"><sheets/>{list}</workbook>"#);
            let updated = rewrite_or_insert(
                xml.as_bytes(),
                &["two".into()],
                INTEGRATION_URI,
                "slicerCaches",
                "slicerCache",
                X14,
                &SourceLimits::default(),
                |_| Ok(()),
            )
            .unwrap();
            assert_eq!(integration_ids(&updated).unwrap().2, ["two"]);
            let text = String::from_utf8(updated).unwrap();
            assert_eq!(text.matches("<extLst").count(), 1, "{text}");
            if list.contains("keep") {
                assert!(text.contains("<ext uri='keep'/>"));
            }
        }
    }
}
