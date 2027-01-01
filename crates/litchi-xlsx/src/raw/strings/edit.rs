//! Append plain items without rewriting existing shared-string markup.

use super::{MAX_OFFICE_COUNT, encode_spreadsheet_text, is_spreadsheetml_name};
use crate::cell::Text;
use crate::error::{Result, allocation, invalid};
use litchi_core::xml::escape_xml;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use quick_xml::reader::NsReader;
use std::collections::HashMap;
use std::io::Write as _;

/// Visit direct shared items, preserving the exact spans of rich and
/// phonetic payloads. Callers use the physical table to splice, and the
/// selected compatibility projection to compare item identities.
fn visit_items(
    xml: &[u8],
    mut visit: impl FnMut(usize, std::ops::Range<usize>, bool) -> Result<()>,
) -> Result<usize> {
    let mut reader = NsReader::from_reader(xml);
    let mut depth = 0usize;
    let mut items = 0usize;
    let mut current = None;
    loop {
        let start = xml.len() - reader.get_ref().len();
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| invalid(e.to_string()))?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                if depth == 1 && is_spreadsheetml_name(&ns, tag.name(), b"si") {
                    current = Some((start, tag.attributes_raw().is_empty()));
                } else if let Some((_, plain)) = &mut current {
                    *plain &= depth == 2
                        && is_spreadsheetml_name(&ns, tag.name(), b"t")
                        && tag
                            .checked_attributes()
                            .all(|attr| attr.is_ok_and(|a| a.key.as_ref() == b"xml:space"));
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                    continue;
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("invalid shared-string depth"))?
            },
            Event::Eof => break,
            _ => continue,
        }
        if depth == 1
            && let Some((begin, plain)) = current.take()
        {
            visit(items, begin..xml.len() - reader.get_ref().len(), plain)?;
            items += 1;
        }
    }
    Ok(items)
}

/// Index only simple items. Rich runs, phonetic text and extensions belong
/// to the existing cell and must never be adopted by a plain string set.
pub(crate) fn plain_index(xml: &[u8], values: &[Text]) -> Result<HashMap<Text, usize>> {
    let mut index = HashMap::new();
    let items = visit_items(xml, |position, _, plain| {
        if plain && let Some(value) = values.get(position) {
            index
                .try_reserve(1)
                .map_err(|e| allocation("plain shared-string index", e))?;
            index.entry(value.clone()).or_insert(position);
        }
        Ok(())
    })?;
    // A compatibility wrapper can change the relationship between direct
    // physical items and selected indices.
    if items != values.len() {
        index.clear();
    }
    Ok(index)
}

pub(crate) fn matching_items(before: &[u8], current: &[u8], indexes: &[usize]) -> Result<bool> {
    fn selected<'a>(
        xml: &'a [u8],
        projected: &'a [u8],
        indexes: &[usize],
    ) -> Result<Vec<Option<&'a [u8]>>> {
        let mut result = Vec::new();
        let mut requested = indexes.iter().copied().peekable();
        let count = visit_items(xml, |position, span, plain| {
            if requested.next_if_eq(&position).is_some() {
                result
                    .try_reserve(1)
                    .map_err(|e| allocation("shared-string item dependencies", e))?;
                // The caller has already compared decoded text. Plain strings
                // can differ in spelling, whereas formatting is significant.
                result.push((!plain).then(|| &xml[span]));
            }
            Ok(())
        })?;
        // Preserve extension content in direct items, even when this
        // reader ignores it. A compatibility wrapper can also introduce
        // additional items, in which case only projected positions are valid.
        if !std::ptr::eq(xml, projected) && count != visit_items(projected, |_, _, _| Ok(()))? {
            return selected(projected, projected, indexes);
        }
        Ok(result)
    }
    let left = litchi_ooxml_common::mce::process_ooxml(before)?;
    let right = litchi_ooxml_common::mce::process_ooxml(current)?;
    Ok(selected(before, &left, indexes)? == selected(current, &right, indexes)?)
}

/// Remove the plain suffix created by an append while preserving the
/// recipient's own prefix and extension bytes.
pub(crate) fn remove_appended(xml: &[u8], keep: usize, total: usize) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(xml.len())
        .map_err(|e| allocation("shared-string prefix", e))?;
    let mut copied = 0;
    let items = visit_items(xml, |index, span, plain| {
        if index >= keep {
            if !plain {
                return Err(invalid("expected a plain appended string"));
            }
            output.extend_from_slice(&xml[copied..span.start]);
            copied = span.end;
        }
        Ok(())
    })?;
    if items != total {
        return Err(invalid("shared-string item count mismatch"));
    }
    output.extend_from_slice(&xml[copied..]);
    Ok(output)
}

/// Reference statistics for an immutable table.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub(crate) struct References {
    pub(crate) count: usize,
    /// First index that cannot be assigned safely, including an unproven
    /// dependency inside discarded compatibility markup.
    pub(crate) first_missing: Option<usize>,
}

impl References {
    pub(crate) fn include(&mut self, other: Self) -> Result<()> {
        self.count = self
            .count
            .checked_add(other.count)
            .ok_or_else(|| invalid("shared-string reference count overflow"))?;
        if let Some(index) = other.first_missing {
            self.first_missing = Some(self.first_missing.map_or(index, |old| old.min(index)));
        }
        Ok(())
    }
}

pub(crate) fn scan_references(xml: &[u8], table_len: usize) -> Result<References> {
    scan_grid(xml, table_len, None, false)
}

/// A reference is identified by the sheet part, the physical cell coordinate
/// and the index in its value, including an index that does not yet resolve.
#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub(crate) struct Reference {
    pub(crate) cell: litchi_sheet::Cell,
    pub(crate) index: usize,
}

pub(crate) fn grid_references(xml: &[u8], from: usize) -> Result<Vec<Reference>> {
    selected_references(xml, from, false)
}

pub(crate) fn append_references(xml: &[u8], from: usize) -> Result<Vec<Reference>> {
    selected_references(xml, from, true)
}

fn selected_references(xml: &[u8], from: usize, require_complete: bool) -> Result<Vec<Reference>> {
    let mut selected = Vec::new();
    scan_grid(xml, from, Some(&mut selected), require_complete)?;
    selected.sort_unstable();
    Ok(selected)
}

fn scan_grid(
    xml: &[u8],
    table_len: usize,
    selected: Option<&mut Vec<Reference>>,
    require_complete: bool,
) -> Result<References> {
    let decoded = crate::raw::worksheet::encoding::utf8(xml)?;
    let semantic = litchi_ooxml_common::mce::process_markup_compatibility(
        &decoded,
        &Default::default(),
        &Default::default(),
    )?;
    let mut result = visit_grid(semantic.xml.as_ref(), table_len, selected, |_, _| Ok(()))?;
    // A different consumer may select the discarded cells. Keep new text
    // inline when their dependencies cannot be proved from this projection.
    if semantic.report.alternate_content_count != 0 || semantic.report.ignored_elements != 0 {
        if require_complete {
            return Err(invalid("unproven references in compatibility markup"));
        }
        result.first_missing = Some(table_len);
    }
    Ok(result)
}

/// Relocate only the shared-string values selected by the patch. Splice
/// into the physical XML so other cells, namespace prefixes and row metadata
/// keep their exact spelling. A projected grid must give the same references.
pub(crate) fn relocate(
    xml: &[u8],
    floor: usize,
    shift: impl Fn(usize) -> Option<usize>,
    limits: &litchi_opc::SourceLimits,
) -> Result<Option<Vec<u8>>> {
    let decoded = crate::raw::worksheet::encoding::utf8(xml)?;
    let xml = decoded.as_ref();
    let mut output = Vec::new();
    let mut copied = 0;
    visit_grid(xml, floor, None, |index, span| {
        if let Some(new) = shift(index) {
            let bytes = &xml[copied..span.start];
            output
                .try_reserve(bytes.len().saturating_add(20))
                .map_err(|e| allocation("relocated worksheet", e))?;
            output.extend_from_slice(bytes);
            write!(output, "{new}").expect("write to Vec");
            crate::raw::check_source_bytes(output.len(), limits)?;
            copied = span.end;
        }
        Ok(())
    })?;
    if copied == 0 {
        if append_references(xml, floor)?
            .iter()
            .any(|r| shift(r.index).is_some())
        {
            return Err(invalid(
                "cannot relocate a projected shared-string reference",
            ));
        }
        return Ok(None);
    }
    crate::raw::check_source_bytes(output.len().saturating_add(xml.len() - copied), limits)?;
    output
        .try_reserve(xml.len() - copied)
        .map_err(|e| allocation("relocated worksheet", e))?;
    output.extend_from_slice(&xml[copied..]);

    let mut expected = append_references(xml, floor)?;
    for reference in &mut expected {
        if let Some(new) = shift(reference.index) {
            reference.index = new;
        }
    }
    expected.sort_unstable();
    if expected != append_references(&output, floor)? {
        return Err(invalid(
            "relocated worksheet failed shared-string verification",
        ));
    }
    Ok(Some(output))
}

fn visit_grid(
    xml: &[u8],
    table_len: usize,
    mut selected: Option<&mut Vec<Reference>>,
    mut visit: impl FnMut(usize, std::ops::Range<usize>) -> Result<()>,
) -> Result<References> {
    let mut reader = NsReader::from_reader(xml);
    let mut depth = 0usize;
    let mut path = 0usize;
    let names: [&[u8]; 5] = [b"worksheet", b"sheetData", b"row", b"c", b"v"];
    let mut result = References::default();
    let mut start = 0;
    let mut value = String::new();
    let (mut row, mut column) = (0u32, 0u32);
    loop {
        let event_start = xml.len() - reader.get_ref().len();
        let decoder = reader.decoder();
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| invalid(e.to_string()))?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let matches_path = if depth == 0 {
                    is_spreadsheetml_name(&ns, tag.name(), b"worksheet")
                        || is_spreadsheetml_name(&ns, tag.name(), b"dialogsheet")
                        || (tag.local_name().as_ref() == b"macrosheet"
                            && matches!(&ns, quick_xml::name::ResolveResult::Bound(uri) if uri.as_ref() == crate::raw::web::XM_NAMESPACE.as_bytes()))
                } else {
                    names
                        .get(depth)
                        .is_some_and(|name| is_spreadsheetml_name(&ns, tag.name(), name))
                };
                if depth == path && matches_path {
                    if selected.is_some() && matches!(depth, 2 | 3) {
                        let reference = litchi_ooxml_common::xml::unqualified_attribute_value(
                            tag, b"r", decoder,
                        )?;
                        if depth == 2 {
                            row = match reference {
                                Some(r) => crate::raw::worksheet::parse_one_based_row(&r)?,
                                None => row
                                    .checked_add(1)
                                    .ok_or_else(|| invalid("worksheet row overflow"))?,
                            };
                            column = 0;
                        } else {
                            column = match reference {
                                Some(at) => {
                                    let (r, c) = crate::raw::worksheet::parse_a1(&at)?;
                                    if row != r {
                                        return Err(invalid(
                                            "cell reference outside worksheet row",
                                        ));
                                    }
                                    c
                                },
                                None => column
                                    .checked_add(1)
                                    .ok_or_else(|| invalid("worksheet column overflow"))?,
                            };
                        }
                    }
                    let shared = depth != 3
                        || litchi_ooxml_common::xml::unqualified_attribute_value(
                            tag, b"t", decoder,
                        )?
                        .as_deref()
                            == Some("s");
                    if shared {
                        if depth == 4 {
                            start = xml.len() - reader.get_ref().len();
                            value.clear();
                        }
                        if matches!(event, Event::Start(_)) {
                            path += 1;
                        }
                    }
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                }
            },
            Event::Text(text) if depth == 5 && path == 5 => append_index_text(
                &mut value,
                &text.decode().map_err(|e| invalid(e.to_string()))?,
            )?,
            Event::CData(text) if depth == 5 && path == 5 => append_index_text(
                &mut value,
                &text.decode().map_err(|e| invalid(e.to_string()))?,
            )?,
            Event::GeneralRef(reference) if depth == 5 && path == 5 => append_index_text(
                &mut value,
                &litchi_ooxml_common::xml::decode_xml_reference(reference)?,
            )?,
            Event::End(_) => {
                if depth == 5 && path == 5 && !value.trim().is_empty() {
                    let index = value
                        .trim()
                        .parse::<usize>()
                        .map_err(|_| invalid("invalid shared-string reference index"))?;
                    if index < table_len {
                        result.count += 1;
                    } else {
                        visit(index, start..event_start)?;
                        if let Some(refs) = selected.as_deref_mut() {
                            refs.try_reserve(1)
                                .map_err(|e| allocation("worksheet string references", e))?;
                            refs.push(Reference {
                                cell: litchi_sheet::Cell::at(row - 1, column - 1)?,
                                index,
                            });
                        }
                        result.first_missing =
                            Some(result.first_missing.map_or(index, |old| old.min(index)));
                    }
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("invalid worksheet depth"))?;
                path = path.min(depth);
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(result)
}

fn append_index_text(value: &mut String, text: &str) -> Result<()> {
    if value.len().saturating_add(text.len()) > super::MAX_ENCODED_TEXT_BYTES {
        return Err(invalid(
            "shared-string reference exceeds the worksheet value limit",
        ));
    }
    value
        .try_reserve(text.len())
        .map_err(|e| allocation("shared-string reference", e))?;
    value.push_str(text);
    Ok(())
}

/// Missing hints are optional; compare each present hint with the actual
/// number of referenced cells or vocabulary entries.
pub(crate) fn counts_match(xml: &[u8], count: usize, items: usize) -> Result<bool> {
    let mut reader = NsReader::from_reader(xml);
    loop {
        let decoder = reader.decoder();
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| invalid(e.to_string()))?;
        match event {
            Event::Start(root) | Event::Empty(root)
                if is_spreadsheetml_name(&ns, root.name(), b"sst") =>
            {
                for (name, expected) in [(b"count".as_slice(), count), (b"uniqueCount", items)] {
                    if let Some(value) =
                        litchi_ooxml_common::xml::unqualified_attribute_value(&root, name, decoder)?
                        && super::parse_count_hint_value(&value, name).ok() != Some(expected)
                    {
                        return Ok(false);
                    }
                }
                return Ok(true);
            },
            Event::Start(_) | Event::Empty(_) | Event::Eof => return Ok(false),
            _ => {},
        }
    }
}

/// Reuse complete plain items from the exact original whose values the
/// workbook has already checked. Arbitrary producer markup takes a full readback.
pub(crate) fn publish(
    xml: &[u8],
    count: usize,
    values: &[Text],
    original: usize,
    limits: &litchi_opc::SourceLimits,
    validated_original: bool,
) -> Result<(Vec<u8>, bool)> {
    if validated_original
        && xml.len() > 16 * 1024
        && let Some(body) = plain_body(xml, original)
    {
        let envelope = [&xml[..body.start], &xml[body.end..]].concat();
        let changed = rewrite(&envelope, count, values, original, limits)?;
        let start =
            content_start(&changed).ok_or_else(|| invalid("invalid edited shared-string root"))?;
        let clean = check_values(&changed, &values[original..])?;
        let length = changed.len().saturating_add(body.len());
        crate::raw::check_source_bytes(length, limits)?;
        let mut published = Vec::new();
        published
            .try_reserve_exact(length)
            .map_err(|error| allocation("edited shared-string table", error))?;
        published.extend_from_slice(&changed[..start]);
        published.extend_from_slice(&xml[body]);
        published.extend_from_slice(&changed[start..]);
        // Preserve whole-part MCE byte and processing limits. A transformed
        // document requires the complete semantic readback.
        if matches!(
            litchi_ooxml_common::mce::process_ooxml(&published)?,
            std::borrow::Cow::Owned(_)
        ) {
            check_values(&published, values)?;
            return Ok((published, false));
        }
        // Only this exact plain prefix and independently checked suffix
        // prove both the decoded values and the simple-item lookup.
        return Ok((published, clean));
    }
    let published = rewrite(xml, count, values, original, limits)?;
    check_values(&published, values)?;
    Ok((published, false))
}

fn check_values(xml: &[u8], expected: &[Text]) -> Result<bool> {
    let mut report = crate::leniency::ToleranceReport::default();
    if super::parse_repairing(xml, &mut report)?.as_ref() != expected {
        return Err(invalid(
            "shared-string table failed edited value verification",
        ));
    }
    Ok(report.is_clean())
}

fn content_start(xml: &[u8]) -> Option<usize> {
    let mut reader = NsReader::from_reader(xml);
    loop {
        let (ns, event) = reader.read_resolved_event().ok()?;
        match event {
            Event::Decl(_) => {},
            Event::Text(text) if text.as_ref().iter().all(u8::is_ascii_whitespace) => {},
            Event::Start(tag)
                if tag.name().as_ref() == b"sst"
                    && is_spreadsheetml_name(&ns, tag.name(), b"sst")
                    && tag.checked_attributes().all(|attr| {
                        attr.is_ok_and(|attr| {
                            matches!(attr.key.as_ref(), b"xmlns" | b"count" | b"uniqueCount")
                        })
                    }) =>
            {
                return Some(xml.len() - reader.get_ref().len());
            },
            _ => return None,
        }
    }
}

/// Only exact, closed si/t siblings in the unchanged default namespace are
/// independent. Markup inside the text or an extension at either end declines.
fn plain_body(xml: &[u8], expected: usize) -> Option<std::ops::Range<usize>> {
    let start = content_start(xml)?;
    let end = xml.strip_suffix(b"</sst>")?.len();
    let mut tail = xml.get(start..end)?;
    let mut items = 0;
    while !tail.is_empty() {
        let text = tail
            .strip_prefix(b"<si><t>")
            .or_else(|| tail.strip_prefix(br#"<si><t xml:space="preserve">"#))?;
        tail = text[memchr::memchr(b'<', text)?..].strip_prefix(b"</t></si>")?;
        items += 1;
    }
    (items == expected).then_some(start..end)
}

/// The slice reader lends the original attribute values. Replace just their
/// spans so extension attributes, quoting and every untouched item survive.
pub(crate) fn rewrite(
    xml: &[u8],
    count: usize,
    values: &[Text],
    original: usize,
    limits: &litchi_opc::SourceLimits,
) -> Result<Vec<u8>> {
    if count as u64 > MAX_OFFICE_COUNT || values.len() as u64 > MAX_OFFICE_COUNT {
        return Err(invalid("shared-string counts exceed Office limits"));
    }
    let mut reader = NsReader::from_reader(xml);
    let mut output = Vec::new();
    output
        .try_reserve_exact(xml.len())
        .map_err(|e| allocation("edited shared-string table", e))?;
    let mut copied = 0;
    let mut depth = 0usize;
    let mut name = String::new();
    let mut insert = None;
    let mut empty_root = false;
    loop {
        let before = xml.len() - reader.get_ref().len();
        let event = reader.read_event().map_err(|e| invalid(e.to_string()))?;
        let after = xml.len() - reader.get_ref().len();
        let (ns, event) = reader.resolver().resolve_event(event);
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let empty = matches!(event, Event::Empty(_));
                if depth == 0 {
                    if !name.is_empty() || !is_spreadsheetml_name(&ns, tag.name(), b"sst") {
                        return Err(invalid("expected a SpreadsheetML shared-string root"));
                    }
                    name = std::str::from_utf8(tag.name().as_ref())
                        .map_err(|e| invalid(e.to_string()))?
                        .to_owned();
                    empty_root = empty;
                    let at = after - if empty { 2 } else { 1 };
                    let mut counts = [
                        ("count", count, false),
                        ("uniqueCount", values.len(), false),
                    ];
                    for attr in tag.checked_attributes() {
                        let attr = attr.map_err(|e| invalid(e.to_string()))?;
                        if let Some((_, n, seen)) = counts
                            .iter_mut()
                            .find(|(key, _, _)| key.as_bytes() == attr.key.as_ref())
                        {
                            let value = attr.value.as_ref();
                            let start = (value.as_ptr() as usize)
                                .checked_sub(xml.as_ptr() as usize)
                                .ok_or_else(|| invalid("unborrowed shared-string count"))?;
                            let end = start
                                .checked_add(value.len())
                                .filter(|end| *end <= at && start >= copied)
                                .ok_or_else(|| invalid("invalid shared-string count span"))?;
                            output.extend_from_slice(&xml[copied..start]);
                            write!(output, "{n}").expect("write to Vec");
                            copied = end;
                            *seen = true;
                        }
                    }
                    output.extend_from_slice(&xml[copied..at]);
                    copied = at;
                    for (key, n, seen) in counts {
                        if !seen {
                            write!(output, " {key}=\"{n}\"").expect("write to Vec");
                        }
                    }
                    if empty {
                        insert = Some(at);
                    }
                } else if depth == 1
                    && insert.is_none()
                    && is_spreadsheetml_name(&ns, tag.name(), b"extLst")
                {
                    insert = Some(before);
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("invalid shared-string depth"))?;
                if depth == 0 && insert.is_none() {
                    insert = Some(before);
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if original < values.len() {
        let at = insert.ok_or_else(|| invalid("shared-string table has no closing tag"))?;
        let prefix = name
            .strip_suffix("sst")
            .ok_or_else(|| invalid("invalid shared-string root name"))?;
        output.extend_from_slice(&xml[copied..at]);
        if empty_root {
            output.push(b'>');
        }
        for value in &values[original..] {
            let text = escape_xml(&encode_spreadsheet_text(value.as_str()));
            let item = format!(
                "<{prefix}si><{prefix}t xml:space=\"preserve\">{text}</{prefix}t></{prefix}si>"
            );
            crate::raw::check_source_bytes(output.len().saturating_add(item.len()), limits)?;
            output
                .try_reserve(item.len())
                .map_err(|error| allocation("appended shared string", error))?;
            output.extend_from_slice(item.as_bytes());
        }
        copied = at;
        if empty_root {
            write!(output, "</{name}>").expect("write to Vec");
            copied += 2;
        }
    }
    let tail = &xml[copied..];
    crate::raw::check_source_bytes(output.len().saturating_add(tail.len()), limits)?;
    output
        .try_reserve(tail.len())
        .map_err(|error| allocation("edited shared-string table", error))?;
    output.extend_from_slice(tail);
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::*;
    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    #[test]
    fn append_to_empty_qualified_table_preserves_escaped_text() {
        let raw = format!(r#"<s:sst xmlns:s="{NS}" />"#);
        let values = [Text::new("  _x0041_ & 雪  ")];
        let updated = rewrite(
            raw.as_bytes(),
            2,
            &values,
            0,
            &litchi_opc::SourceLimits::default(),
        )
        .unwrap();
        let xml = std::str::from_utf8(&updated).unwrap();
        assert!(xml.contains(r#"count="2" uniqueCount="1"><s:si>"#));
        assert_eq!(
            super::super::parse_repairing(&updated, &mut Default::default())
                .unwrap()
                .as_ref(),
            &values
        );
        assert_eq!(
            plain_index(&updated, &values).unwrap().get(&values[0]),
            Some(&0)
        );
    }

    #[test]
    fn large_plain_table_splice_matches_complete_verification() {
        let item = "<si><t xml:space=\"preserve\">a &amp; b</t></si>";
        let input = format!(
            r#"<sst xmlns="{NS}" uniqueCount='4200' count="4200">{}</sst>"#,
            item.repeat(4200)
        );
        let mut values = vec![Text::new("a & b"); 4200];
        values.push(Text::new(" 雪 & _x0041_ "));
        let limits = litchi_opc::SourceLimits::default();
        assert!(plain_body(input.as_bytes(), 4200).is_some());
        let (expected, _) = publish(input.as_bytes(), 4300, &values, 4200, &limits, false).unwrap();
        assert_eq!(
            publish(input.as_bytes(), 4300, &values, 4200, &limits, true).unwrap(),
            (expected.clone(), true)
        );
        assert_eq!(super::super::parse(&expected).unwrap().as_ref(), values);
        for unknown in ["<extLst/>", "<si><r><t>other</t></r></si>"] {
            assert!(
                plain_body(
                    input
                        .replace("</sst>", &format!("{unknown}</sst>"))
                        .as_bytes(),
                    4200
                )
                .is_none()
            );
        }
    }

    #[test]
    fn reuse_skips_items_with_ignored_metadata() {
        let raw = format!(
            r#"<sst xmlns="{NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a="urn:extra" mc:Ignorable="a"><si><t>same</t><a:extra/></si><si><t>same</t></si></sst>"#
        );
        let values = [Text::new("same"), Text::new("same")];
        assert_eq!(
            plain_index(raw.as_bytes(), &values)
                .unwrap()
                .get(&values[0]),
            Some(&1)
        );
    }
    #[test]
    fn relocate_changes_only_shared_values_in_the_grid() {
        let xml = format!(
            r#"<x:worksheet xmlns:x="{NS}"><x:sheetData><x:row>
            <x:c t="s"><x:v>8</x:v></x:c><x:c><x:v>9</x:v></x:c>
            <x:c t="s"><x:v>&#57;</x:v></x:c><x:c t="s"><x:v><![CDATA[10]]></x:v></x:c>
            <x:c t="s"><x:v>11</x:v></x:c></x:row></x:sheetData>
            <x:extLst><x:c t="s"><x:v>9</x:v></x:c></x:extLst></x:worksheet>"#
        );
        let moved = relocate(
            xml.as_bytes(),
            9,
            |i| (9..11).contains(&i).then_some(i + 3),
            &litchi_opc::SourceLimits::default(),
        )
        .unwrap()
        .unwrap();
        assert_eq!(
            moved,
            xml.replace("&#57;", "12")
                .replace("<![CDATA[10]]>", "13")
                .as_bytes()
        );
    }

    #[test]
    fn reference_census_counts_resolved_values_in_the_grid() {
        let xml = format!(
            r#"<x:worksheet xmlns:x="{NS}" xmlns:y="urn:other"><x:sheetData><x:row r="1"><x:c r="A1" t="s"/><x:c r="B1" t="s"><x:v/></x:c><x:c r="C1" t="s"><x:v> <![CDATA[+]]>&#49; </x:v></x:c><x:c r="D1" t="s"><x:v>2</x:v></x:c><x:c r="E1" t="s"><y:v>0</y:v></x:c></x:row></x:sheetData><x:extLst><x:c t="s"><x:v>0</x:v></x:c></x:extLst></x:worksheet>"#
        );
        let census = scan_references(xml.as_bytes(), 2).unwrap();
        assert_eq!(census.count, 1);
        assert_eq!(census.first_missing, Some(2));
        let wide = std::iter::once(0xfeff)
            .chain(xml.encode_utf16())
            .flat_map(u16::to_be_bytes)
            .collect::<Vec<_>>();
        assert_eq!(scan_references(&wide, 2).unwrap(), census);
    }
}
