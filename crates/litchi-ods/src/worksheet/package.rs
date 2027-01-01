//! Package-boundary replacement of direct spreadsheet tables.
//!
//! The package layer edits only the table spans owned by
//! `office:spreadsheet`.  Unmodelled spreadsheet children make a semantic
//! replacement unsafe, so the operation rejects them instead of silently
//! discarding producer data.

mod cell_text;
mod wrapped;

use super::{Cell, CellValue, Sheet, codec, validation};
use crate::model::structure::Visibility;
use litchi_core::{Error, Result, xml::escape_xml};
use litchi_odf_common::{
    constants,
    core::{AuthoredXmlFragment, OwnedPackage, XmlSourcePart, XmlSplicePublication},
};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
    reader::NsReader,
};

const MAX_SPANS: usize = 1_048_576;
const OFFICE_NAMESPACE: &str = codec::OFFICE_NAMESPACE;
const TABLE_NAMESPACE: &str = codec::TABLE_NAMESPACE;
const XML_NAMESPACE: &str = "http://www.w3.org/XML/1998/namespace";
/// LibreOffice's Calc extension namespace: it restates every typed cell's
/// `office:value-type` as `calcext:value-type`.
const CALCEXT_NAMESPACE: &str = codec::CALCEXT_NAMESPACE;

#[derive(Clone, Debug)]
struct Span {
    namespace: Option<String>,
    local: String,
    qname: String,
    start: usize,
    tag_end: usize,
    close_start: usize,
    end: usize,
    parent: Option<usize>,
    empty: bool,
}

#[derive(Clone, Debug)]
struct RowEdit {
    start: usize,
    end: usize,
    replacement: String,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum RowRewriteMode {
    Owned,
    SourceBacked,
    SourceBackedHyperlinks,
}

/// One row-local result retaining both assembled content and its exact source
/// range proofs for package publication.
pub(crate) struct ChangedRows {
    pub(crate) content: String,
    pub(crate) publication: XmlSplicePublication,
}

/// Replace the direct table children of `office:spreadsheet` in one bounded
/// XML pass.  The returned content is structurally and semantically rechecked
/// before publication by the caller.
pub(crate) fn replace_tables(xml: &str, sheets: &[Sheet]) -> Result<String> {
    replace_tables_bounded(xml, sheets, validation::MAX_CONTENT_XML_BYTES)
}

fn replace_tables_bounded(xml: &str, sheets: &[Sheet], max_output_bytes: usize) -> Result<String> {
    validation::validate_content_xml_size(xml)?;
    validation::validate_sheets(sheets)?;
    let mut source_sheets = None;
    if sheets.iter().any(|sheet| {
        sheet
            .rows
            .iter()
            .any(|row| row.cells.iter().any(|cell| !cell.hyperlinks.is_empty()))
    }) {
        let source = codec::parse(xml)?;
        validate_owned_link_delta(&source, sheets)?;
        source_sheets = Some(source);
    }
    let spans = scan(xml)?;
    let spreadsheet = one_spreadsheet(&spans)?;
    let mut tables = direct_children(&spans, spreadsheet, TABLE_NAMESPACE, "table");
    tables.sort_unstable_by_key(|index| spans[*index].start);

    // Sheet title/description edits do not need to rebuild a complete table.
    // Keep this narrow path ahead of the canonical table writer so a metadata
    // edit retains unrelated cell markup, entity spelling, attribute order,
    // and producer extensions byte-for-byte.  A full table replacement below
    // remains deliberately strict for edits that change modeled worksheet
    // content.
    let source_sheets = match source_sheets {
        Some(source) => source,
        None => codec::parse(xml)?,
    };
    if let Some(updated) = replace_table_metadata(
        xml,
        &spans,
        &tables,
        &source_sheets,
        sheets,
        max_output_bytes,
    )? {
        return Ok(updated);
    }

    for table in &tables {
        validate_rewritable_table_content(xml, &spans, *table)?;
        for child in direct_children_any(&spans, *table) {
            if !is_element(&spans[child], TABLE_NAMESPACE, "table-row")
                && !is_element(&spans[child], TABLE_NAMESPACE, "title")
                && !is_element(&spans[child], TABLE_NAMESPACE, "desc")
            {
                return Err(Error::InvalidFormat(
                    "ODS worksheet edit cannot replace a table containing unmodeled direct children"
                        .to_string(),
                ));
            }
        }
        for row in direct_children(&spans, *table, TABLE_NAMESPACE, "table-row") {
            validate_rewritable_row(xml, &spans, row, RowRewriteMode::Owned, None)?;
        }
    }

    let removed_bytes = tables.iter().try_fold(0usize, |total, table| {
        total
            .checked_add(spans[*table].end - spans[*table].start)
            .ok_or_else(|| invalid("flat ODS removed table size overflows usize"))
    })?;
    let mut retained_bytes = xml
        .len()
        .checked_sub(removed_bytes)
        .ok_or_else(|| invalid("flat ODS retained table size underflows usize"))?;
    let expands_empty_spreadsheet = sheets.len() > tables.len() && spans[spreadsheet].empty;
    let empty_opening = if expands_empty_spreadsheet {
        let opening = xml
            .get(spans[spreadsheet].start..spans[spreadsheet].tag_end)
            .ok_or_else(|| invalid("invalid spreadsheet start span"))?;
        let opening = opening
            .trim_end()
            .strip_suffix("/>")
            .ok_or_else(|| invalid("empty spreadsheet has no self-closing tag"))?;
        let expanded_shell_bytes = opening
            .len()
            .checked_add(spans[spreadsheet].qname.len())
            .and_then(|value| value.checked_add(4))
            .ok_or_else(|| invalid("flat ODS spreadsheet expansion size overflows usize"))?;
        retained_bytes = retained_bytes
            .checked_sub(spans[spreadsheet].tag_end - spans[spreadsheet].start)
            .and_then(|value| value.checked_add(expanded_shell_bytes))
            .ok_or_else(|| invalid("flat ODS spreadsheet expansion size overflows usize"))?;
        Some(opening.to_string())
    } else {
        None
    };
    if retained_bytes > max_output_bytes {
        return Err(Error::InvalidFormat(format!(
            "flat ODS output exceeds the {max_output_bytes} byte limit"
        )));
    }

    let mut edits = Vec::<RowEdit>::with_capacity(tables.len().max(sheets.len()).saturating_add(1));
    let mut rendered_bytes = 0usize;
    let mut extras = String::new();
    for (position, sheet) in sheets.iter().enumerate() {
        let remaining = max_output_bytes
            .checked_sub(retained_bytes)
            .and_then(|value| value.checked_sub(rendered_bytes))
            .ok_or_else(|| invalid("flat ODS worksheet output budget underflows usize"))?;
        let replacement = codec::write_sheet_bounded(sheet, remaining)?;
        rendered_bytes = rendered_bytes
            .checked_add(replacement.len())
            .ok_or_else(|| invalid("flat ODS rendered table size overflows usize"))?;
        if let Some(table) = tables.get(position) {
            edits.push(RowEdit {
                start: spans[*table].start,
                end: spans[*table].end,
                replacement,
            });
        } else {
            extras
                .try_reserve_exact(replacement.len())
                .map_err(|_error| invalid("flat ODS extra table allocation failed"))?;
            extras.push_str(&replacement);
        }
    }
    for table in tables.iter().skip(sheets.len()) {
        edits.push(RowEdit {
            start: spans[*table].start,
            end: spans[*table].end,
            replacement: String::new(),
        });
    }

    if !extras.is_empty() {
        if spans[spreadsheet].empty {
            let opening = empty_opening
                .as_deref()
                .ok_or_else(|| invalid("empty spreadsheet opening is missing"))?;
            let prefix = format!("{opening}>");
            let suffix = format!("</{}>", spans[spreadsheet].qname);
            extras
                .try_reserve_exact(prefix.len().saturating_add(suffix.len()))
                .map_err(|_error| invalid("flat ODS spreadsheet expansion allocation failed"))?;
            extras.insert_str(0, &prefix);
            extras.push_str(&suffix);
            edits.push(RowEdit {
                start: spans[spreadsheet].start,
                end: spans[spreadsheet].tag_end,
                replacement: extras,
            });
        } else {
            let insertion = direct_children_any(&spans, spreadsheet)
                .into_iter()
                .filter(|child| !is_element(&spans[*child], TABLE_NAMESPACE, "table"))
                .map(|child| spans[child].start)
                .min()
                .unwrap_or(spans[spreadsheet].close_start);
            edits.push(RowEdit {
                start: insertion,
                end: insertion,
                replacement: extras,
            });
        }
    }

    declare_formula_prefix(xml, &spans, &mut edits);
    let updated = apply_edits_bounded(xml, edits, max_output_bytes)?;
    crate::authoring::validate_content_xml(&updated)?;
    codec::parse(&updated)?;
    Ok(updated)
}

/// Patch only direct `table:title` and `table:desc` children when they are the
/// complete semantic delta.  Returning `None` asks the ordinary table writer
/// to handle a structural or cell edit.
fn replace_table_metadata(
    xml: &str,
    spans: &[Span],
    tables: &[usize],
    source: &[Sheet],
    candidate: &[Sheet],
    max_output_bytes: usize,
) -> Result<Option<String>> {
    if source.len() != candidate.len() || source.len() != tables.len() {
        return Ok(None);
    }

    let mut changed = false;
    for (before, after) in source.iter().zip(candidate) {
        let mut expected = before.clone();
        expected.title = after.title.clone();
        expected.description = after.description.clone();
        if expected != *after {
            return Ok(None);
        }
        changed |= before.title != after.title || before.description != after.description;
    }
    if !changed {
        return Ok(Some(xml.to_owned()));
    }

    let mut edits = Vec::new();
    for ((before, after), table_index) in source.iter().zip(candidate).zip(tables) {
        let table = spans
            .get(*table_index)
            .ok_or_else(|| invalid("ODS metadata table span is invalid"))?;
        let title = direct_metadata_child(spans, *table_index, "title");
        let description = direct_metadata_child(spans, *table_index, "desc");

        if before.title != after.title {
            if let Some(title) = title {
                validate_rewritable_table_metadata(xml, spans, title)?;
            }
        }
        if before.description != after.description {
            if let Some(description) = description {
                validate_rewritable_table_metadata(xml, spans, description)?;
            }
        }

        let prefix = table.qname.split_once(':').map_or("", |(prefix, _)| prefix);
        let mut additions = String::new();
        patch_metadata_child(
            spans,
            title,
            "title",
            prefix,
            before.title != after.title,
            after.title.as_deref(),
            &mut additions,
            &mut edits,
        )?;
        patch_metadata_child(
            spans,
            description,
            "desc",
            prefix,
            before.description != after.description,
            after.description.as_deref(),
            &mut additions,
            &mut edits,
        )?;
        if !additions.is_empty() {
            if table.empty {
                let opening = xml
                    .get(table.start..table.tag_end)
                    .ok_or_else(|| invalid("ODS metadata table opening span is invalid"))?
                    .trim_end()
                    .strip_suffix("/>")
                    .ok_or_else(|| invalid("ODS metadata table self-closing span is invalid"))?;
                edits.push(RowEdit {
                    start: table.start,
                    end: table.end,
                    replacement: format!("{opening}>{additions}</{}>", table.qname),
                });
            } else {
                let insertion = match (title, after.title.as_ref(), description) {
                    (None, Some(_), Some(description)) => spans[description].start,
                    _ => direct_children_any(spans, *table_index)
                        .into_iter()
                        .filter(|child| {
                            !is_element(&spans[*child], TABLE_NAMESPACE, "title")
                                && !is_element(&spans[*child], TABLE_NAMESPACE, "desc")
                        })
                        .map(|child| spans[child].start)
                        .min()
                        .unwrap_or(table.close_start),
                };
                edits.push(RowEdit {
                    start: insertion,
                    end: insertion,
                    replacement: additions,
                });
            }
        }
    }

    let updated = apply_edits_bounded(xml, edits, max_output_bytes)?;
    crate::authoring::validate_content_xml(&updated)?;
    codec::parse(&updated)?;
    Ok(Some(updated))
}

fn direct_metadata_child(spans: &[Span], table: usize, local: &str) -> Option<usize> {
    spans.iter().enumerate().find_map(|(index, span)| {
        (span.parent == Some(table) && is_element(span, TABLE_NAMESPACE, local)).then_some(index)
    })
}

fn patch_metadata_child(
    spans: &[Span],
    existing: Option<usize>,
    local: &str,
    prefix: &str,
    changed: bool,
    value: Option<&str>,
    additions: &mut String,
    edits: &mut Vec<RowEdit>,
) -> Result<()> {
    if !changed {
        return Ok(());
    }
    if let Some(index) = existing {
        let span = spans
            .get(index)
            .ok_or_else(|| invalid("ODS metadata child span is invalid"))?;
        let replacement = value
            .map(|value| render_metadata_element(&span.qname, value))
            .unwrap_or_default();
        edits.push(RowEdit {
            start: span.start,
            end: span.end,
            replacement,
        });
        return Ok(());
    }
    let Some(value) = value else {
        return Ok(());
    };
    let qname = if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{prefix}:{local}")
    };
    additions.push_str(&render_metadata_element(&qname, value));
    Ok(())
}

fn render_metadata_element(qname: &str, value: &str) -> String {
    format!("<{qname}>{}</{qname}>", escape_xml(value))
}

fn validate_rewritable_table_content(xml: &str, spans: &[Span], span_index: usize) -> Result<()> {
    let table = spans
        .get(span_index)
        .ok_or_else(|| invalid("flat ODS table span is invalid"))?;
    validate_rewritable_table_attributes(xml, spans, span_index)?;
    if table.empty {
        return Ok(());
    }
    let mut children = direct_children_any(spans, span_index);
    children.sort_unstable_by_key(|child| spans[*child].start);
    let mut cursor = table.tag_end;
    for child in children {
        validate_ignorable_table_gap(xml, cursor, spans[child].start)?;
        if is_element(&spans[child], TABLE_NAMESPACE, "title")
            || is_element(&spans[child], TABLE_NAMESPACE, "desc")
        {
            validate_rewritable_table_metadata(xml, spans, child)?;
        }
        cursor = spans[child].end;
    }
    validate_ignorable_table_gap(xml, cursor, table.close_start)
}

/// Canonical worksheet serialization owns the title/description text but does
/// not retain the source lexical children.  Refuse a table rewrite whenever a
/// title or description contains lexical markup or a local namespace binding
/// that the typed `Sheet` model cannot carry losslessly.
fn validate_rewritable_table_metadata(xml: &str, spans: &[Span], span_index: usize) -> Result<()> {
    let span = spans
        .get(span_index)
        .ok_or_else(|| invalid("flat ODS table metadata span is invalid"))?;
    if span.empty {
        return Err(invalid(
            "flat ODS table metadata rewrite would normalize an empty title or description",
        ));
    }
    let source = xml
        .get(span.start..span.end)
        .ok_or_else(|| invalid("flat ODS table metadata source span is invalid"))?;
    let mut reader = NsReader::from_str(source);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    loop {
        let (_, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| invalid(&format!("invalid flat ODS table metadata: {error}")))?;
        match event {
            Event::Start(element) => {
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| invalid("flat ODS table metadata depth overflows"))?;
                if depth == 1 {
                    for attribute in element.attributes().with_checks(true) {
                        let attribute = attribute.map_err(|error| {
                            invalid(&format!(
                                "invalid flat ODS table metadata attribute: {error}"
                            ))
                        })?;
                        if attribute.key.as_ref() == b"xmlns"
                            || attribute.key.as_ref().starts_with(b"xmlns:")
                        {
                            return Err(invalid(
                                "flat ODS table metadata rewrite would discard a local namespace binding",
                            ));
                        }
                    }
                } else {
                    return Err(invalid(
                        "flat ODS table metadata rewrite would discard nested markup",
                    ));
                }
            },
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("flat ODS table metadata element stack underflow"))?;
            },
            Event::Text(_) => {},
            Event::GeneralRef(_) => {},
            Event::Empty(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_) => {
                return Err(invalid(
                    "flat ODS table metadata rewrite would discard lexical markup",
                ));
            },
            Event::Eof => break,
        }
        buffer.clear();
    }
    if depth != 0 {
        return Err(invalid(
            "flat ODS table metadata has an unfinished XML element",
        ));
    }
    Ok(())
}

fn validate_rewritable_table_attributes(
    xml: &str,
    spans: &[Span],
    span_index: usize,
) -> Result<()> {
    let table = spans
        .get(span_index)
        .ok_or_else(|| invalid("flat ODS table span is invalid"))?;
    let mut ancestors = Vec::new();
    let mut parent = table.parent;
    while let Some(index) = parent {
        let ancestor = spans
            .get(index)
            .ok_or_else(|| invalid("flat ODS table ancestor span is invalid"))?;
        if ancestor.empty {
            return Err(invalid("flat ODS table ancestor cannot be empty"));
        }
        ancestors.push(ancestor);
        parent = ancestor.parent;
    }
    if ancestors.is_empty() {
        return Err(invalid("flat ODS table has no document ancestors"));
    }

    let mut source = String::new();
    for ancestor in ancestors.iter().rev() {
        source.push_str(
            xml.get(ancestor.start..ancestor.tag_end)
                .ok_or_else(|| invalid("flat ODS table ancestor opening span is invalid"))?,
        );
    }
    let opening = xml
        .get(table.start..table.tag_end)
        .ok_or_else(|| invalid("flat ODS table opening span is invalid"))?;
    if table.empty {
        source.push_str(opening);
    } else {
        source.push_str(
            opening
                .strip_suffix('>')
                .ok_or_else(|| invalid("flat ODS table opening tag is invalid"))?,
        );
        source.push_str("/>");
    }
    for ancestor in &ancestors {
        source.push_str("</");
        source.push_str(&ancestor.qname);
        source.push('>');
    }

    let mut reader = NsReader::from_str(&source);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid flat ODS table XML: {error}"))
            })?;
        match event {
            Event::Empty(element) => {
                let namespace = resolve_namespace(&namespace)?;
                let local = decode(element.local_name().as_ref(), "table element local name")?;
                if is_element_name(namespace.as_deref(), &local, TABLE_NAMESPACE, "table") {
                    for attribute in element.attributes().with_checks(true) {
                        let attribute = attribute.map_err(|error| {
                            Error::InvalidFormat(format!(
                                "invalid flat ODS table attribute: {error}"
                            ))
                        })?;
                        let name = attribute.key.as_ref();
                        if name == b"xmlns" || name.starts_with(b"xmlns:") {
                            continue;
                        }
                        let (attribute_namespace, attribute_local) =
                            reader.resolver().resolve_attribute(attribute.key);
                        let attribute_namespace = resolve_namespace(&attribute_namespace)?;
                        let attribute_local =
                            decode(attribute_local.as_ref(), "table attribute local name")?;
                        if attribute_namespace.as_deref() != Some(TABLE_NAMESPACE)
                            || !matches!(
                                attribute_local.as_str(),
                                "name"
                                    | "style-name"
                                    | "template-name"
                                    | "use-first-row-styles"
                                    | "use-last-row-styles"
                                    | "use-first-column-styles"
                                    | "use-last-column-styles"
                                    | "use-banding-rows-styles"
                                    | "use-banding-columns-styles"
                            )
                        {
                            return Err(Error::InvalidFormat(format!(
                                "flat ODS edit would discard unmodeled table attribute '{attribute_local}'"
                            )));
                        }
                    }
                    return Ok(());
                }
            },
            Event::Eof => return Err(invalid("flat ODS table opening element is missing")),
            _ => {},
        }
        buffer.clear();
    }
}

fn validate_ignorable_table_gap(xml: &str, start: usize, end: usize) -> Result<()> {
    let gap = xml
        .get(start..end)
        .ok_or_else(|| invalid("flat ODS table content span is invalid"))?;
    if gap
        .bytes()
        .all(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r'))
    {
        return Ok(());
    }
    Err(invalid(
        "flat ODS edit would discard unmodeled table-level markup",
    ))
}

/// The scanned element layout of one immutable `content.xml` projection.
///
/// Spans are owned offsets into the scanned XML, and `tables`/`rows` are the
/// spreadsheet's direct table children and each table's ordered
/// table-row children, derived deterministically from the spans. A layout
/// computed for one document must only be reused with byte-identical input.
/// The `SourceBackedSpreadsheet` owner satisfies this by construction: its
/// retained `content_xml` never changes for the owner's lifetime.
#[derive(Debug)]
pub(crate) struct ContentLayout {
    spans: Vec<Span>,
    tables: Vec<usize>,
    rows: Vec<Vec<usize>>,
}

/// Patch only changed physical row runs in flat spreadsheet XML.
///
/// Direct table children outside the changed rows remain byte-exact. A row
/// whose attributes or descendants are not completely represented by the
/// compact worksheet model is refused before any bytes are published.
pub(crate) fn replace_changed_rows(
    xml: &str,
    original: &[Sheet],
    candidate: &[Option<&Sheet>],
    max_output_bytes: usize,
) -> Result<String> {
    let edits = changed_row_edits(
        xml,
        None,
        original,
        candidate,
        max_output_bytes,
        RowRewriteMode::Owned,
        false,
    )?
    .0
    .ok_or_else(|| invalid("flat ODS row transaction is not eligible for row-local publication"))?;
    apply_edits_bounded(xml, edits, max_output_bytes)
}

/// Rewrite only the changed physical rows of a source-backed package using a
/// previously scanned layout of the same `xml`.
///
/// The layout must come from a successful scan of byte-identical `xml`
/// (see [`replace_changed_rows_from_content_xml_retaining_layout`]); the
/// per-call gates still run before the layout is consulted, in the same order
/// as the scanning variant.
/// Rewrite changed source-backed rows with an explicit row-shape policy.
pub(crate) fn replace_changed_rows_from_content_xml_with_layout_mode(
    xml: &str,
    layout: &ContentLayout,
    original: &[Sheet],
    candidate: &[Option<&Sheet>],
    max_output_bytes: usize,
    mode: RowRewriteMode,
) -> Result<Option<String>> {
    let (edits, _layout) = changed_row_edits(
        xml,
        Some(layout),
        original,
        candidate,
        max_output_bytes,
        mode,
        true,
    )?;
    edits
        .map(|edits| apply_edits_bounded(xml, edits, max_output_bytes))
        .transpose()
}

/// Rewrite only the changed physical rows of a source-backed package,
/// retaining the scanned layout so the caller can cache it for later
/// transactions over the same immutable `xml`.
///
/// The layout is returned only when the scan actually ran and succeeded; a
/// gate refusal before the scan returns `(None, None)` and a scan failure
/// propagates the error without a layout, so errors are never cached.
/// Rewrite changed source-backed rows and retain the layout under an explicit
/// row-shape policy.
pub(crate) fn replace_changed_rows_from_content_xml_retaining_layout_mode(
    xml: &str,
    original: &[Sheet],
    candidate: &[Option<&Sheet>],
    max_output_bytes: usize,
    mode: RowRewriteMode,
) -> Result<(Option<String>, Option<ContentLayout>)> {
    let (edits, layout) =
        changed_row_edits(xml, None, original, candidate, max_output_bytes, mode, true)?;
    let content = edits
        .map(|edits| apply_edits_bounded(xml, edits, max_output_bytes))
        .transpose()?;
    Ok((content, layout))
}

/// Try a provenance-bearing row-local packaged worksheet publication without
/// changing the established structural-edit fallback.
pub(crate) fn try_replace_changed_rows_spliced(
    source: &OwnedPackage,
    original: &[Sheet],
    candidate: &[Sheet],
    max_output_bytes: usize,
) -> Result<Option<ChangedRows>> {
    let source_bytes = source.get_file(constants::ODF_CONTENT)?;
    let xml = std::str::from_utf8(&source_bytes)
        .map_err(|error| Error::InvalidFormat(format!("invalid ODS content.xml UTF-8: {error}")))?;
    if original.len() != candidate.len() {
        return Ok(None);
    }
    let changed = original
        .iter()
        .zip(candidate)
        .map(|(before, after)| (before != after).then_some(after))
        .collect::<Vec<_>>();
    let (Some(edits), _layout) = changed_row_edits(
        xml,
        None,
        original,
        &changed,
        max_output_bytes,
        RowRewriteMode::Owned,
        true,
    )?
    else {
        return Ok(None);
    };
    let content = apply_edits_bounded(xml, edits.clone(), max_output_bytes)?;
    let source_part = XmlSourcePart::load(source, constants::ODF_CONTENT)?;
    let mut publication = XmlSplicePublication::new(source_part.clone());
    for edit in edits {
        let expected = source_part
            .bytes()
            .get(edit.start..edit.end)
            .ok_or_else(|| {
                Error::InvalidFormat("ODS row splice source range is invalid".to_string())
            })?;
        let proof = source_part.checked_range(edit.start..edit.end, expected)?;
        let fragment = if edit.replacement.is_empty() {
            AuthoredXmlFragment::deletion()
        } else if edit.replacement.ends_with(FORMULA_PREFIX) {
            AuthoredXmlFragment::start_tag(edit.replacement.into_bytes())?
        } else {
            AuthoredXmlFragment::markup(edit.replacement.into_bytes())?
        };
        publication.replace(proof, fragment)?;
    }
    Ok(Some(ChangedRows {
        content,
        publication,
    }))
}

fn changed_row_edits(
    xml: &str,
    layout: Option<&ContentLayout>,
    original: &[Sheet],
    candidate: &[Option<&Sheet>],
    max_output_bytes: usize,
    mode: RowRewriteMode,
    allow_ineligible: bool,
) -> Result<(Option<Vec<RowEdit>>, Option<ContentLayout>)> {
    validation::validate_content_xml_size(xml)?;
    if candidate.len() > validation::MAX_PHYSICAL_RUNS {
        return Err(Error::InvalidFormat(format!(
            "flat ODS sheet count exceeds the {} safety limit",
            validation::MAX_PHYSICAL_RUNS
        )));
    }
    for sheet in candidate.iter().flatten() {
        validation::validate_sheet(sheet)?;
    }
    if matches!(
        mode,
        RowRewriteMode::Owned | RowRewriteMode::SourceBackedHyperlinks
    ) {
        validate_owned_link_delta_partial(original, candidate)?;
    }
    if original.len() != candidate.len() {
        if allow_ineligible {
            return Ok((None, None));
        }
        return Err(invalid(
            "flat ODS row transaction cannot add or remove worksheets",
        ));
    }

    // Scan and derive the table/row topology only when no cached layout was
    // supplied; the gates above always run first, preserving the established
    // error ordering on both paths. `owned_layout` stays empty (no
    // allocation) when a cached layout is used.
    let mut owned_layout = None;
    let layout: &ContentLayout = match layout {
        Some(layout) => layout,
        None => {
            owned_layout = Some(build_layout(scan(xml)?)?);
            owned_layout
                .as_ref()
                .ok_or_else(|| invalid("flat ODS layout is missing"))?
        },
    };
    let spans: &[Span] = &layout.spans;
    if layout.tables.len() != original.len() {
        return Err(invalid("flat ODS table inventory changed since parsing"));
    }
    let mut edits = Vec::new();
    for (sheet_index, ((before, after), rows)) in
        original.iter().zip(candidate).zip(&layout.rows).enumerate()
    {
        let Some(after) = after else { continue };
        if before.name != after.name || before.style_name != after.style_name {
            if allow_ineligible {
                return Ok((None, None));
            }
            return Err(invalid("flat ODS row transaction cannot rename worksheets"));
        }
        if before.template_name != after.template_name
            || before.style_usage != after.style_usage
            || before.title != after.title
            || before.description != after.description
        {
            if allow_ineligible {
                return Ok((None, None));
            }
            return Err(invalid(
                "flat ODS row transaction cannot combine row edits with table metadata changes",
            ));
        }
        if rows.len() != before.rows.len() {
            return Err(Error::InvalidFormat(format!(
                "flat ODS sheet {sheet_index} row inventory changed since parsing"
            )));
        }

        if rows
            .iter()
            .any(|&i| spans[i].parent != Some(layout.tables[sheet_index]))
        {
            edits.extend(wrapped::changes(
                xml,
                spans,
                rows,
                before,
                after,
                mode,
                max_output_bytes,
            )?);
            continue;
        }
        let prefix = before
            .rows
            .iter()
            .zip(&after.rows)
            .take_while(|(left, right)| left == right)
            .count();
        let suffix = before.rows[prefix..]
            .iter()
            .rev()
            .zip(after.rows[prefix..].iter().rev())
            .take_while(|(left, right)| left == right)
            .count();
        let old_end = before.rows.len() - suffix;
        let new_end = after.rows.len() - suffix;
        if prefix == old_end {
            // A pure insertion (a cell set below the last physical row, or
            // into a sheet without rows): splice the new rows after the
            // preceding row, before the following one, or at the end of a
            // table whose only children are column declarations. Every
            // source byte stays where it was.
            let anchor = if prefix > 0 {
                Some(spans[rows[prefix - 1]].end)
            } else if let Some(next) = rows.get(old_end) {
                Some(spans[*next].start)
            } else {
                layout.tables.get(sheet_index).and_then(|table| {
                    let span = &spans[*table];
                    let only_columns = direct_children_any(spans, *table).iter().all(|child| {
                        let child = &spans[*child];
                        child.namespace.as_deref() == Some(TABLE_NAMESPACE)
                            && matches!(
                                child.local.as_str(),
                                "table-column"
                                    | "table-columns"
                                    | "table-header-columns"
                                    | "table-column-group"
                            )
                    });
                    (!span.empty && only_columns).then_some(span.close_start)
                })
            };
            let Some(anchor) = anchor else {
                if allow_ineligible {
                    return Ok((None, None));
                }
                return Err(invalid(
                    "flat ODS row insertion requires an existing physical row anchor",
                ));
            };
            edits.push(RowEdit {
                start: anchor,
                end: anchor,
                replacement: codec::write_rows_bounded(
                    &after.rows[prefix..new_end],
                    max_output_bytes,
                )?,
            });
            continue;
        }

        if allow_ineligible
            && before.rows[prefix..old_end]
                .iter()
                .flat_map(|row| &row.cells)
                .any(|cell| matches!(cell.value, CellValue::Unknown { .. }))
        {
            return Err(invalid(
                "ODS source row span contains an unknown value that cannot be regenerated",
            ));
        }

        // When row boundaries are stable, replace only the affected cells.
        // Keep the row writer for structural changes or a whole-row rewrite.
        if new_end == old_end
            && before.rows[prefix..old_end]
                .iter()
                .zip(&after.rows[prefix..new_end])
                .all(|(old, new)| old.repeat() == new.repeat())
        {
            let checkpoint = edits.len();
            for (i, &row) in rows.iter().enumerate().take(old_end).skip(prefix) {
                if before.rows[i] == after.rows[i] {
                    continue;
                }
                let Some(edit) = cell_text::splice(
                    xml,
                    spans,
                    row,
                    &before.rows[i],
                    &after.rows[i],
                    mode,
                    max_output_bytes,
                )?
                else {
                    edits.truncate(checkpoint);
                    break;
                };
                edits.push(edit);
            }
            if edits.len() != checkpoint {
                continue;
            }
        }

        // A whole-row replacement in a batch must not regenerate untouched
        // rows in the gap. Keep their validation bindings and other markup
        // with the same per-run splices used for grouped rows.
        if old_end - prefix > 1
            && xml[spans[rows[prefix]].start..spans[rows[old_end - 1]].end]
                .contains("content-validation-name")
            && before.logical_row_count() <= after.logical_row_count()
        {
            edits.extend(wrapped::changes(
                xml,
                spans,
                rows,
                before,
                after,
                mode,
                max_output_bytes,
            )?);
            continue;
        }

        // Cell edits can split a repeated row. Map visibility by logical
        // position within the splice, leaving unrelated rows untouched.
        let mut attrs = RowAttributes::default();
        let mut visibility = Vec::new();
        let mut start = 0;
        for (&span, row) in rows[prefix..old_end]
            .iter()
            .zip(&before.rows[prefix..old_end])
        {
            validate_rewritable_row(xml, spans, span, mode, Some(&mut attrs))?;
            let end = start + row.repeat();
            if let Some(value) = attrs.visibility.take() {
                visibility.push((start..end, value));
            }
            start = end;
        }
        edits.push(RowEdit {
            start: spans[rows[prefix]].start,
            end: spans[rows[old_end - 1]].end,
            replacement: codec::write_rows_with_calcext_bounded(
                &after.rows[prefix..new_end],
                max_output_bytes,
                attrs.source,
                &visibility,
            )?,
        });
    }

    declare_formula_prefix(xml, spans, &mut edits);

    // `owned_layout` is `Some` exactly when this call ran the scan; cached
    // calls return `None`, matching the established retention contract.
    Ok((Some(edits), owned_layout))
}

/// The end of a start tag that declares the prefix of formulas.
const FORMULA_PREFIX: &str = r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2">"#;

/// Declare the prefix of new `of:=` formulas on the body, because the root of
/// a flat document must not change. Without the declaration, LibreOffice reads
/// such a formula as an error. A body with attributes of its own stays.
#[inline(never)]
fn declare_formula_prefix(xml: &str, spans: &[Span], edits: &mut Vec<RowEdit>) {
    let Some(body) = spans.iter().find(|span| span.local == "body") else {
        return;
    };
    let name = body.start + 1 + body.qname.len();
    if name + 1 == body.tag_end
        && edits
            .iter()
            .any(|edit| edit.replacement.contains(" table:formula=\"of:"))
        && !xml[spans[0].start..spans[0].tag_end].contains("xmlns:of=")
    {
        edits.push(RowEdit {
            start: body.start,
            end: body.tag_end,
            replacement: [&xml[body.start..name], FORMULA_PREFIX].concat(),
        });
    }
}

pub(crate) fn validate_owned_link_delta(source: &[Sheet], candidate: &[Sheet]) -> Result<()> {
    for after in candidate {
        let before = source.iter().find(|sheet| sheet.name == after.name);
        validate_owned_sheet_links(before, after)?;
    }
    Ok(())
}

pub(crate) fn validate_owned_link_delta_partial(
    source: &[Sheet],
    candidate: &[Option<&Sheet>],
) -> Result<()> {
    for after in candidate.iter().flatten() {
        let before = source.iter().find(|sheet| sheet.name == after.name);
        validate_owned_sheet_links(before, after)?;
    }
    Ok(())
}

fn validate_owned_sheet_links(before: Option<&Sheet>, after: &Sheet) -> Result<()> {
    let mut row_start = 0usize;
    for row in &after.rows {
        let row_end = row_start.checked_add(row.repeat()).ok_or_else(|| {
            Error::InvalidFormat("ODS owned link row address overflows".to_string())
        })?;
        let mut column_start = 0usize;
        for cell in &row.cells {
            let column_end = column_start.checked_add(cell.repeat()).ok_or_else(|| {
                Error::InvalidFormat("ODS owned link column address overflows".to_string())
            })?;
            if !cell.hyperlinks.is_empty() {
                for logical_row in row_start..row_end {
                    for logical_column in column_start..column_end {
                        let source_cell =
                            before.and_then(|sheet| sheet.cell(logical_row, logical_column));
                        validate_owned_cell_links(source_cell, cell)?;
                    }
                }
            }
            column_start = column_end;
        }
        row_start = row_end;
    }
    Ok(())
}

fn validate_owned_cell_links(source: Option<&Cell>, candidate: &Cell) -> Result<()> {
    let mut matched = Vec::new();
    if let Some(source) = source {
        matched
            .try_reserve(source.hyperlinks.len())
            .map_err(|_| invalid("ODS owned hyperlink delta allocation failed"))?;
        matched.resize(source.hyperlinks.len(), false);
    }
    for link in &candidate.hyperlinks {
        let source_index = source.and_then(|source| {
            source
                .hyperlinks
                .iter()
                .enumerate()
                .find_map(|(index, source_link)| {
                    (!matched[index] && source_link == link).then_some(index)
                })
        });
        if let Some(source_index) = source_index {
            matched[source_index] = true;
            link.validate_storage()?;
        } else {
            link.validate_for_authoring()?;
        }
    }
    Ok(())
}

fn build_layout(spans: Vec<Span>) -> Result<ContentLayout> {
    let spreadsheet = one_spreadsheet(&spans)?;
    let mut tables = direct_children(&spans, spreadsheet, TABLE_NAMESPACE, "table");
    tables.sort_unstable_by_key(|index| spans[*index].start);
    let mut rows = Vec::with_capacity(tables.len());
    for table in &tables {
        rows.push(wrapped::rows(&spans, *table));
    }
    Ok(ContentLayout {
        spans,
        tables,
        rows,
    })
}

fn apply_edits_bounded(
    xml: &str,
    mut edits: Vec<RowEdit>,
    max_output_bytes: usize,
) -> Result<String> {
    edits.sort_unstable_by_key(|edit| edit.start);
    let mut cursor = 0usize;
    let mut removed = 0usize;
    let mut added = 0usize;
    for edit in &edits {
        if edit.start < cursor || edit.end < edit.start || edit.end > xml.len() {
            return Err(invalid("overlapping or out-of-bounds flat ODS edit"));
        }
        removed = removed
            .checked_add(edit.end - edit.start)
            .ok_or_else(|| invalid("flat ODS removed-byte count overflow"))?;
        added = added
            .checked_add(edit.replacement.len())
            .ok_or_else(|| invalid("flat ODS replacement-byte count overflow"))?;
        cursor = edit.end;
    }
    let output_len = xml
        .len()
        .checked_sub(removed)
        .and_then(|value| value.checked_add(added))
        .ok_or_else(|| invalid("flat ODS output size overflow"))?;
    if output_len > max_output_bytes {
        return Err(Error::InvalidFormat(format!(
            "flat ODS output exceeds the {max_output_bytes} byte limit"
        )));
    }
    let mut output = String::new();
    output
        .try_reserve_exact(output_len)
        .map_err(|_error| invalid("flat ODS output allocation failed"))?;
    cursor = 0;
    for edit in edits {
        output.push_str(&xml[cursor..edit.start]);
        output.push_str(&edit.replacement);
        cursor = edit.end;
    }
    output.push_str(&xml[cursor..]);
    Ok(output)
}

/// Whether a cell's `calcext:value-type` attribute equals the cell's own
/// `office:value-type` and is a type the row writer re-emits.
fn restates_office_value_type(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    attribute: &quick_xml::events::attributes::Attribute<'_>,
) -> Result<bool> {
    let value = attribute
        .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
        .map_err(|error| Error::InvalidFormat(format!("invalid ODS calcext attribute: {error}")))?;
    if codec::calcext_value_type_token(&value).is_none() {
        return Ok(false);
    }
    for other in element.attributes().with_checks(true) {
        let other = other.map_err(|error| {
            Error::InvalidFormat(format!("invalid flat ODS attribute: {error}"))
        })?;
        let (namespace, other_local) = reader.resolver().resolve_attribute(other.key);
        if resolve_namespace(&namespace)?.as_deref() == Some(OFFICE_NAMESPACE)
            && other_local.as_ref() == b"value-type"
        {
            let office = other
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid ODS office:value-type: {error}"))
                })?;
            return Ok(office == value);
        }
    }
    Ok(false)
}

#[derive(Default)]
struct RowAttributes {
    source: codec::SourceAttributes,
    visibility: Option<Visibility>,
}

/// Only the row splice writer can preserve the source visibility and
/// matching calcext value type. Whole-table replacements pass no attributes.
fn validate_rewritable_row(
    xml: &str,
    spans: &[Span],
    span_index: usize,
    mode: RowRewriteMode,
    mut attrs: Option<&mut RowAttributes>,
) -> Result<()> {
    let span = spans
        .get(span_index)
        .ok_or_else(|| invalid("flat ODS row span is invalid"))?;
    for child in spans
        .iter()
        .skip(span_index.saturating_add(1))
        .take_while(|child| child.start < span.end)
    {
        if matches!(mode, RowRewriteMode::SourceBacked)
            && is_element(child, codec::TEXT_NAMESPACE, "a")
        {
            return Err(invalid(
                "ODS source row edits refuse rows containing hyperlinks",
            ));
        }
        if child.parent == Some(span_index) {
            if is_element(child, TABLE_NAMESPACE, "table-cell")
                || is_element(child, TABLE_NAMESPACE, "covered-table-cell")
            {
                continue;
            }
            return Err(Error::InvalidFormat(format!(
                "flat ODS edit would discard unmodeled row element '{}'",
                child.local
            )));
        }
        let parent_index = child
            .parent
            .ok_or_else(|| invalid("flat ODS row descendant has no parent"))?;
        let parent = spans
            .get(parent_index)
            .ok_or_else(|| invalid("flat ODS row descendant parent is invalid"))?;
        if allows_direct_hyperlinks(mode)
            && is_element(child, codec::TEXT_NAMESPACE, "a")
            && is_element(parent, codec::TEXT_NAMESPACE, "p")
            && parent.parent.is_some_and(|cell_index| {
                spans.get(cell_index).is_some_and(|cell| {
                    cell.parent == Some(span_index)
                        && (is_element(cell, TABLE_NAMESPACE, "table-cell")
                            || is_element(cell, TABLE_NAMESPACE, "covered-table-cell"))
                })
            })
        {
            continue;
        }
        if child.namespace.as_deref() == Some(codec::TEXT_NAMESPACE)
            && matches!(child.local.as_str(), "s" | "tab" | "line-break")
            && parent.namespace.as_deref() == Some(codec::TEXT_NAMESPACE)
            && matches!(parent.local.as_str(), "p" | "a")
        {
            continue;
        }
        // A cell may hold several paragraphs: its text joins them with LF
        // and the row writer starts a paragraph at each LF.
        if parent.parent != Some(span_index) || !is_element(child, codec::TEXT_NAMESPACE, "p") {
            if is_element(child, TABLE_NAMESPACE, "cell-range-source")
                && parent.parent == Some(span_index)
                && (is_element(parent, TABLE_NAMESPACE, "table-cell")
                    || is_element(parent, TABLE_NAMESPACE, "covered-table-cell"))
            {
                validate_cell_range_source_lexical(xml, child)?;
                continue;
            }
            if child.namespace.as_deref() == Some(codec::TEXT_NAMESPACE) && child.local != "p" {
                return Err(invalid(&format!(
                    "flat ODS edit would discard unsupported inline content '{}'",
                    child.qname
                )));
            }
            return Err(invalid(
                "flat ODS edit would discard cell content other than direct text paragraphs",
            ));
        }
    }
    let row = xml
        .get(span.start..span.end)
        .ok_or_else(|| invalid("flat ODS row span is invalid"))?;
    let mut ancestors = Vec::new();
    let mut parent = span.parent;
    while let Some(index) = parent {
        let ancestor = spans
            .get(index)
            .ok_or_else(|| invalid("flat ODS row ancestor span is invalid"))?;
        if ancestor.empty {
            return Err(invalid("flat ODS row ancestor cannot be empty"));
        }
        ancestors.push(ancestor);
        parent = ancestor.parent;
    }
    if ancestors.is_empty() {
        return Err(invalid("flat ODS row has no document ancestors"));
    }
    let mut source = String::new();
    for ancestor in ancestors.iter().rev() {
        source.push_str(
            xml.get(ancestor.start..ancestor.tag_end)
                .ok_or_else(|| invalid("flat ODS row ancestor opening span is invalid"))?,
        );
    }
    source.push_str(row);
    for ancestor in &ancestors {
        source.push_str("</");
        source.push_str(&ancestor.qname);
        source.push('>');
    }
    let mut reader = NsReader::from_str(&source);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    let mut row_depth = 0usize;
    let mut in_paragraph = false;
    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid flat ODS row XML: {error}")))?;
        match event {
            Event::Start(element) => {
                let namespace = resolve_namespace(&namespace)?;
                let local = decode(element.local_name().as_ref(), "row element local name")?;
                if namespace.as_deref() == Some(TABLE_NAMESPACE) && local == "cell-range-source" {
                    return Err(invalid(
                        "flat ODS cell-range-source must be an empty direct cell child",
                    ));
                }
                if row_depth == 0 {
                    if is_element_name(namespace.as_deref(), &local, TABLE_NAMESPACE, "table-row") {
                        validate_modeled_attributes(
                            &reader,
                            &element,
                            namespace.as_deref(),
                            &local,
                            mode,
                            attrs.as_deref_mut(),
                        )?;
                        row_depth = 1;
                    }
                    buffer.clear();
                    continue;
                }
                row_depth = row_depth.saturating_add(1);
                if !is_modeled_row_element(namespace.as_deref(), &local, mode) {
                    return Err(Error::InvalidFormat(format!(
                        "flat ODS edit would discard unmodeled row element '{local}'"
                    )));
                }
                validate_modeled_attributes(
                    &reader,
                    &element,
                    namespace.as_deref(),
                    &local,
                    mode,
                    attrs.as_deref_mut(),
                )?;
                if is_element_name(namespace.as_deref(), &local, codec::TEXT_NAMESPACE, "p") {
                    in_paragraph = true;
                }
                if is_element_name(namespace.as_deref(), &local, codec::TEXT_NAMESPACE, "a")
                    && !in_paragraph
                {
                    return Err(invalid(
                        "flat ODS hyperlink must be inside a direct text paragraph",
                    ));
                }
            },
            Event::Empty(element) => {
                let namespace = resolve_namespace(&namespace)?;
                let local = decode(element.local_name().as_ref(), "row element local name")?;
                if row_depth == 0 {
                    if is_element_name(namespace.as_deref(), &local, TABLE_NAMESPACE, "table-row") {
                        validate_modeled_attributes(
                            &reader,
                            &element,
                            namespace.as_deref(),
                            &local,
                            mode,
                            attrs.as_deref_mut(),
                        )?;
                    }
                    buffer.clear();
                    continue;
                }
                if !is_modeled_row_element(namespace.as_deref(), &local, mode) {
                    return Err(Error::InvalidFormat(format!(
                        "flat ODS edit would discard unmodeled row element '{local}'"
                    )));
                }
                validate_modeled_attributes(
                    &reader,
                    &element,
                    namespace.as_deref(),
                    &local,
                    mode,
                    attrs.as_deref_mut(),
                )?;
                if is_element_name(namespace.as_deref(), &local, codec::TEXT_NAMESPACE, "a")
                    && !in_paragraph
                {
                    return Err(invalid(
                        "flat ODS hyperlink must be inside a direct text paragraph",
                    ));
                }
            },
            Event::Text(text) if row_depth > 0 => {
                let bytes: &[u8] = text.as_ref();
                if !in_paragraph
                    && !bytes
                        .iter()
                        .all(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r'))
                {
                    return Err(invalid(
                        "flat ODS edit would discard text outside a cell paragraph",
                    ));
                }
            },
            Event::CData(_) if row_depth > 0 && allows_direct_hyperlinks(mode) && in_paragraph => {
            },
            // The worksheet codec decodes these into the paragraph text.
            Event::GeneralRef(reference)
                if in_paragraph && crate::xml_reference::decode(reference.as_ref()).is_ok() => {},
            Event::CData(_) | Event::GeneralRef(_) if row_depth > 0 => {
                return Err(invalid(
                    "flat ODS edit would discard unsupported cell text markup",
                ));
            },
            Event::Decl(_) | Event::Comment(_) | Event::PI(_) | Event::DocType(_)
                if row_depth > 0 =>
            {
                return Err(invalid("flat ODS edit would discard unmodeled row markup"));
            },
            Event::End(element) if row_depth > 0 => {
                let local = decode(element.local_name().as_ref(), "row element local name")?;
                if local == "p" && in_paragraph {
                    in_paragraph = false;
                }
                row_depth -= 1;
            },
            Event::Eof => break,
            Event::Decl(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::GeneralRef(_)
            | Event::Comment(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::End(_) => {},
        }
        buffer.clear();
    }
    Ok(())
}

/// Validate that a modeled cell-range-source is already in the exact lexical
/// form emitted by the worksheet writer.  The model intentionally does not
/// retain namespace aliases, attribute order, quote style, or entity spelling;
/// a row rewrite therefore refuses a source fragment that would be normalized.
fn validate_cell_range_source_lexical(xml: &str, span: &Span) -> Result<()> {
    let source = xml
        .get(span.start..span.end)
        .ok_or_else(|| invalid("flat ODS cell-range-source span is invalid"))?;
    let mut wrapped = String::new();
    wrapped
        .try_reserve(source.len().saturating_add(192))
        .map_err(|_| invalid("flat ODS cell-range-source wrapper allocation failed"))?;
    wrapped.push_str("<wrapper xmlns:table=\"");
    wrapped.push_str(TABLE_NAMESPACE);
    wrapped.push_str("\" xmlns:xlink=\"");
    wrapped.push_str(codec::XLINK_NAMESPACE);
    wrapped.push_str("\">");
    wrapped.push_str(source);
    wrapped.push_str("</wrapper>");

    let mut reader = NsReader::from_str(&wrapped);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut parsed = None;
    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| {
                invalid(&format!(
                    "invalid ODS cell-range-source lexical fragment: {error}"
                ))
            })?;
        match event {
            Event::Empty(element)
                if namespace_matches(&namespace, TABLE_NAMESPACE)
                    && element.local_name().as_ref() == b"cell-range-source" =>
            {
                parsed = Some(codec::parse_cell_range_source(
                    &element,
                    reader.resolver(),
                    reader.decoder(),
                )?);
            },
            Event::Eof => break,
            _ => {},
        }
        buffer.clear();
    }
    let Some(source_model) = parsed else {
        return Err(invalid(
            "flat ODS cell-range-source lexical fragment has no empty source element",
        ));
    };
    let mut canonical = String::new();
    crate::model::source::write_cell_range_source(&mut canonical, &source_model);
    if canonical != source {
        return Err(invalid(
            "flat ODS row rewrite would normalize table:cell-range-source lexical markup",
        ));
    }
    Ok(())
}

fn namespace_matches(namespace: &ResolveResult<'_>, expected: &str) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == expected.as_bytes())
}

fn is_element_name(
    namespace: Option<&str>,
    local: &str,
    expected_namespace: &str,
    expected_local: &str,
) -> bool {
    namespace == Some(expected_namespace) && local == expected_local
}

fn is_modeled_row_element(namespace: Option<&str>, local: &str, mode: RowRewriteMode) -> bool {
    (namespace == Some(TABLE_NAMESPACE)
        && matches!(
            local,
            "table-row" | "table-cell" | "covered-table-cell" | "cell-range-source"
        ))
        || (namespace == Some(codec::TEXT_NAMESPACE)
            && (matches!(local, "p" | "s" | "tab" | "line-break")
                || (allows_direct_hyperlinks(mode) && local == "a")))
}

fn allows_direct_hyperlinks(mode: RowRewriteMode) -> bool {
    matches!(
        mode,
        RowRewriteMode::Owned | RowRewriteMode::SourceBackedHyperlinks
    )
}

fn validate_modeled_attributes(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    element_namespace: Option<&str>,
    local: &str,
    mode: RowRewriteMode,
    mut attrs: Option<&mut RowAttributes>,
) -> Result<()> {
    if element_namespace == Some(TABLE_NAMESPACE) && local == "cell-range-source" {
        codec::parse_cell_range_source(element, reader.resolver(), reader.decoder())?;
        return Ok(());
    }
    for attribute in element.attributes().with_checks(true) {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid flat ODS attribute: {error}"))
        })?;
        let name = attribute.key.as_ref();
        if name == b"xmlns" || name.starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, attribute_local) = reader.resolver().resolve_attribute(attribute.key);
        let namespace = resolve_namespace(&namespace)?;
        let attribute_local = decode(attribute_local.as_ref(), "row attribute local name")?;
        let modeled = match (element_namespace, local, namespace.as_deref()) {
            (
                Some(TABLE_NAMESPACE),
                "table-cell" | "covered-table-cell",
                Some(CALCEXT_NAMESPACE),
            ) if attribute_local == "value-type" && attrs.is_some() => {
                let restated = restates_office_value_type(reader, element, &attribute)?;
                if restated && let Some(seen) = attrs.as_deref_mut() {
                    seen.source.calcext = true;
                }
                restated
            },
            (Some(TABLE_NAMESPACE), "table-row", Some(TABLE_NAMESPACE))
                if attribute_local == "visibility"
                    && let Some(owner) = attrs.as_deref_mut() =>
            {
                let value = attribute
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        reader.decoder(),
                    )
                    .map_err(|_| invalid("invalid ODS row visibility"))?;
                owner.visibility = Some(Visibility::parse(&value)?);
                true
            },
            (Some(TABLE_NAMESPACE), "table-row", Some(TABLE_NAMESPACE)) => matches!(
                attribute_local.as_str(),
                "number-rows-repeated" | "style-name" | "default-cell-style-name"
            ),
            (Some(TABLE_NAMESPACE), "table-cell" | "covered-table-cell", Some(TABLE_NAMESPACE)) => {
                matches!(
                    attribute_local.as_str(),
                    "number-columns-repeated"
                        | "number-rows-spanned"
                        | "number-columns-spanned"
                        | "formula"
                        | "style-name"
                )
            },
            (
                Some(TABLE_NAMESPACE),
                "table-cell" | "covered-table-cell",
                Some(OFFICE_NAMESPACE),
            ) => {
                if let Some(seen) = attrs.as_deref_mut()
                    && attribute_local == "string-value"
                {
                    seen.source.string_value = true;
                    continue;
                }
                matches!(
                    attribute_local.as_str(),
                    "value-type"
                        | "value"
                        | "date-value"
                        | "time-value"
                        | "boolean-value"
                        | "currency"
                )
            },
            (Some(codec::TEXT_NAMESPACE), "s", Some(codec::TEXT_NAMESPACE)) => {
                attribute_local == "c"
            },
            (Some(codec::TEXT_NAMESPACE), "p", Some(XML_NAMESPACE)) => attribute_local == "space",
            (Some(codec::TEXT_NAMESPACE), "p", _) => false,
            (Some(codec::TEXT_NAMESPACE), "a", Some(codec::XLINK_NAMESPACE))
                if allows_direct_hyperlinks(mode) =>
            {
                matches!(
                    attribute_local.as_str(),
                    "href" | "type" | "show" | "actuate"
                )
            },
            (Some(codec::TEXT_NAMESPACE), "a", Some(OFFICE_NAMESPACE))
                if allows_direct_hyperlinks(mode) =>
            {
                matches!(
                    attribute_local.as_str(),
                    "name" | "title" | "target-frame-name"
                )
            },
            (Some(codec::TEXT_NAMESPACE), "a", Some(codec::TEXT_NAMESPACE))
                if allows_direct_hyperlinks(mode) =>
            {
                matches!(
                    attribute_local.as_str(),
                    "style-name" | "visited-style-name"
                )
            },
            _ => false,
        };
        if !modeled {
            return Err(Error::InvalidFormat(format!(
                "flat ODS edit would discard unmodeled attribute '{attribute_local}'"
            )));
        }
        if allows_direct_hyperlinks(mode)
            && element_namespace == Some(codec::TEXT_NAMESPACE)
            && local == "a"
            && namespace.as_deref() == Some(codec::XLINK_NAMESPACE)
            && attribute_local == "type"
        {
            if attribute.value.len() > validation::MAX_TEXT_BYTES {
                return Err(Error::InvalidFormat(
                    "ODS text:a attribute value exceeds the worksheet text safety limit"
                        .to_string(),
                ));
            }
            let value = attribute
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid ODS text:a attribute value: {error}"))
                })?;
            if value.len() > validation::MAX_TEXT_BYTES {
                return Err(Error::InvalidFormat(
                    "ODS text:a attribute value exceeds the worksheet text safety limit"
                        .to_string(),
                ));
            }
            if value != "simple" {
                return Err(Error::InvalidFormat(
                    "ODS text:a requires xlink:type='simple'".to_string(),
                ));
            }
        }
        if element_namespace == Some(codec::TEXT_NAMESPACE)
            && local == "p"
            && namespace.as_deref() == Some(XML_NAMESPACE)
            && attribute_local == "space"
        {
            if attribute.value.len() > validation::MAX_TEXT_BYTES {
                return Err(Error::InvalidFormat(
                    "ODS text:p xml:space value exceeds the worksheet text safety limit"
                        .to_string(),
                ));
            }
            let value = attribute
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid ODS text:p xml:space value: {error}"))
                })?;
            if !matches!(value.as_ref(), "default" | "preserve") {
                return Err(Error::InvalidFormat(
                    "ODS text:p xml:space must be 'default' or 'preserve'".to_string(),
                ));
            }
        }
    }
    Ok(())
}

fn scan(xml: &str) -> Result<Vec<Span>> {
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut spans = Vec::new();
    let mut open = Vec::<usize>::new();

    loop {
        let event_start = position(&reader)?;
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid ODS XML: {error}")))?;
        match event {
            Event::Start(element) => {
                let element = element.into_owned();
                let parent = open.last().copied();
                let namespace = resolve_namespace(&namespace)?;
                let local = decode(element.local_name().as_ref(), "element local name")?;
                let qname = decode(element.name().as_ref(), "element qualified name")?;
                let index = push_span(
                    xml,
                    &mut spans,
                    &reader,
                    namespace,
                    local,
                    qname,
                    parent,
                    false,
                    event_start,
                )?;
                open.push(index);
            },
            Event::Empty(element) => {
                let element = element.into_owned();
                let parent = open.last().copied();
                let namespace = resolve_namespace(&namespace)?;
                let local = decode(element.local_name().as_ref(), "element local name")?;
                let qname = decode(element.name().as_ref(), "element qualified name")?;
                push_span(
                    xml,
                    &mut spans,
                    &reader,
                    namespace,
                    local,
                    qname,
                    parent,
                    true,
                    event_start,
                )?;
            },
            Event::End(_) => {
                let index = open.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODS XML element stack underflow".to_string())
                })?;
                let end = position(&reader)?;
                if xml
                    .as_bytes()
                    .get(event_start..event_start.saturating_add(2))
                    != Some(b"</")
                {
                    return Err(Error::InvalidFormat(
                        "ODS XML closing tag start is missing".to_string(),
                    ));
                }
                spans[index].close_start = event_start;
                spans[index].end = end;
            },
            Event::Eof => break,
            Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::Comment(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }

    if !open.is_empty() {
        return Err(Error::InvalidFormat(
            "ODS XML contains unclosed elements".to_string(),
        ));
    }
    Ok(spans)
}

fn push_span(
    xml: &str,
    spans: &mut Vec<Span>,
    reader: &NsReader<&[u8]>,
    namespace: Option<String>,
    local: String,
    qname: String,
    parent: Option<usize>,
    empty: bool,
    start: usize,
) -> Result<usize> {
    if spans.len() >= MAX_SPANS {
        return Err(Error::InvalidFormat(
            "ODS content contains too many XML elements".to_string(),
        ));
    }
    let tag_end = position(reader)?;
    if xml.as_bytes().get(start) != Some(&b'<') || start >= tag_end {
        return Err(Error::InvalidFormat(
            "ODS XML element start is missing".to_string(),
        ));
    }
    let index = spans.len();
    spans.push(Span {
        namespace,
        local,
        qname,
        start,
        tag_end,
        close_start: tag_end,
        end: tag_end,
        parent,
        empty,
    });
    Ok(index)
}

fn position(reader: &NsReader<&[u8]>) -> Result<usize> {
    usize::try_from(reader.buffer_position())
        .map_err(|_error| Error::InvalidFormat("ODS XML position overflows usize".to_string()))
}

fn resolve_namespace(namespace: &ResolveResult<'_>) -> Result<Option<String>> {
    match namespace {
        ResolveResult::Bound(Namespace(uri)) => Ok(Some(decode(uri, "element namespace")?)),
        ResolveResult::Unbound => Ok(None),
        ResolveResult::Unknown(prefix) => Err(Error::InvalidFormat(format!(
            "unbound ODS element prefix '{}'",
            String::from_utf8_lossy(prefix.as_ref())
        ))),
    }
}

fn decode(bytes: &[u8], label: &str) -> Result<String> {
    String::from_utf8(bytes.to_vec())
        .map_err(|_error| Error::InvalidFormat(format!("ODS {label} is not valid UTF-8")))
}

fn one_spreadsheet(spans: &[Span]) -> Result<usize> {
    let mut matches = spans
        .iter()
        .enumerate()
        .filter(|(_, span)| is_element(span, OFFICE_NAMESPACE, "spreadsheet"));
    let spreadsheet = matches
        .next()
        .map(|(index, _)| index)
        .ok_or_else(|| invalid("ODS content has no office:spreadsheet"))?;
    if matches.next().is_some() {
        return Err(Error::InvalidFormat(
            "ODS content has more than one office:spreadsheet".to_string(),
        ));
    }
    Ok(spreadsheet)
}

fn is_element(span: &Span, namespace: &str, local: &str) -> bool {
    span.namespace.as_deref() == Some(namespace) && span.local == local
}

fn direct_children(spans: &[Span], parent: usize, namespace: &str, local: &str) -> Vec<usize> {
    spans
        .iter()
        .enumerate()
        .filter_map(|(index, span)| {
            (span.parent == Some(parent) && is_element(span, namespace, local)).then_some(index)
        })
        .collect()
}

fn direct_children_any(spans: &[Span], parent: usize) -> Vec<usize> {
    spans
        .iter()
        .enumerate()
        .filter_map(|(index, span)| (span.parent == Some(parent)).then_some(index))
        .collect()
}

fn invalid(message: &str) -> Error {
    Error::InvalidFormat(message.to_string())
}

#[cfg(test)]
mod fallback_bound_tests {
    use super::replace_tables_bounded;
    use crate::worksheet::{Sheet, codec};

    const EMPTY_CONTENT: &str = concat!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content "#,
        r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
        r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">"#,
        r#"<office:body><office:spreadsheet/></office:body></office:document-content>"#,
    );

    #[test]
    fn cumulative_sheet_budget_rejects_before_combined_publication() {
        let sheets = [
            Sheet::new("First").expect("test sheet should be valid"),
            Sheet::new("Second").expect("test sheet should be valid"),
        ];
        let complete = replace_tables_bounded(EMPTY_CONTENT, &sheets, usize::MAX)
            .expect("small replacement should render");
        let limit = complete.len() - 1;
        assert!(codec::write_sheet_bounded(&sheets[0], limit).is_ok());
        assert!(codec::write_sheet_bounded(&sheets[1], limit).is_ok());

        let error = replace_tables_bounded(EMPTY_CONTENT, &sheets, limit)
            .expect_err("cumulative output must honor the shared byte budget");
        assert!(error.to_string().contains("byte limit"));
    }
}
