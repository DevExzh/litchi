//! Checked presentation edits of a single existing worksheet pivot.

use super::{Layout, Settings, Tag, cache_name, table_names, visit};
use crate::error::{Result, invalid, malformed};
use crate::part_edit::{Staged, exclusively_owned};
use crate::sheet::settings::{Commit, attrs};
use crate::source_limits::validate_xml_limits;
use litchi_opc::constants::{content_type as ct, relationship_type as rt};
use litchi_opc::{OpcPackage, PackURI};

impl crate::Package {
    /// Update one existing PivotTable by zero-based worksheet and report index.
    /// Changes to the rendered grid request a refresh of its shared cache on load.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous owners, dependent renames and refreshes without
    /// a refreshable internal worksheet source.
    pub fn set_pivot_settings(
        &self,
        sheet: usize,
        index: usize,
        change: &Settings,
        options: crate::EditOptions,
    ) -> Result<Commit> {
        let mut stage = Staged::new_with_options(self, "set_pivot_settings", options)?;
        let pkg = stage.opc();
        let names = table_names(pkg.get_part(&stage.worksheet(sheet)?)?.rels())?;
        let uri = names
            .get(index)
            .ok_or_else(|| invalid("missing pivot table"))?;
        let part = pkg.get_part(uri)?;
        if part.content_type() != ct::SML_PIVOT_TABLE || !exclusively_owned(pkg, [uri])? {
            return Err(invalid("expected a worksheet-owned pivot table"));
        }
        let xml = part.blob();
        let limits = pkg.read_limits();
        validate_xml_limits(xml, limits)?;
        let table = crate::workbook::worksheet::parse_pivot(xml)?;
        if let Some(name) = &change.name
            && *name != table.name
        {
            for other in pkg.iter_parts() {
                if other.content_type() == ct::SML_PIVOT_TABLE && other.partname() != uri {
                    let bytes = pkg.get_part(other.partname())?.blob();
                    validate_xml_limits(bytes, limits)?;
                    if crate::sheet::equivalent(
                        &crate::workbook::worksheet::parse_pivot(bytes)?.name,
                        name,
                    ) {
                        return Err(invalid("pivot table name already in use"));
                    }
                }
                let ty = other.content_type().to_ascii_lowercase();
                if ["chart", "slicer", "timeline"]
                    .iter()
                    .any(|s| ty.contains(s))
                {
                    return Err(invalid(
                        "pivot rename requires updating charts, slicers or timelines",
                    ));
                }
            }
        }
        let output = rewrite(xml, change)?;
        validate_xml_limits(&output, limits)?;
        if output != xml
            && (change.row_grand_totals.is_some()
                || change.col_grand_totals.is_some()
                || change.layout.is_some()
                || change.grand_total_caption.is_some()
                || change.blank_rows.is_some()
                || change.subtotals.is_some())
        {
            let cache = cache_name(part.rels()).ok_or_else(|| invalid("missing pivot cache"))?;
            let bytes = refresh(pkg, &cache, table.cache_id)?;
            validate_xml_limits(&bytes, limits)?;
            stage.replace_blob(&cache, bytes)?;
        }
        stage.replace_blob(uri, output)?;
        Ok(Commit::new(stage.commit()?))
    }
}

fn refresh(pkg: &OpcPackage, uri: &PackURI, id: u32) -> Result<Vec<u8>> {
    let book = pkg.main_document_part()?;
    let limits = pkg.read_limits();
    let catalog = crate::raw::parse_catalog(book.blob(), &limits)?;
    let link = catalog
        .pivot_caches
        .iter()
        .find(|c| c.cache_id == id)
        .and_then(|c| book.rels().get(&c.relationship_id))
        .filter(|r| {
            !r.is_external()
                && matches!(
                    r.reltype(),
                    rt::PIVOT_CACHE_DEFINITION | rt::STRICT_PIVOT_CACHE_DEFINITION
                )
        })
        .ok_or_else(|| invalid("missing workbook pivot cache"))?;
    let part = pkg.get_part(uri)?;
    if link.target_partname()? != *uri || part.content_type() != ct::SML_PIVOT_CACHE_DEFINITION {
        return Err(invalid("inconsistent pivot cache relationship"));
    }
    let xml = part.blob();
    validate_xml_limits(xml, limits)?;
    let (definition, start) = super::cache_metadata(xml)?;
    if definition.source_type != "worksheet"
        || !definition.enable_refresh
        || definition.source_relationship_id.is_some()
        || definition.source_connection_id.is_some()
        || definition.source_name.is_some()
        || !catalog
            .sheets
            .iter()
            .any(|s| Some(&s.name) == definition.source_worksheet.as_ref())
    {
        return Err(invalid(
            "pivot layout requires a refreshable local worksheet range",
        ));
    }
    let range = definition
        .source_ref
        .as_deref()
        .ok_or_else(|| invalid("missing pivot source range"))?;
    super::super::validation::validate_cell_range(range, "pivot source")?;
    if definition.refresh_on_load {
        return Ok(xml.to_vec());
    }
    let mut out = xml[..start].to_vec();
    out.extend(attrs(
        &xml[start..],
        &[("refreshOnLoad", Some("1".into()))],
    )?);
    Ok(out)
}

fn rewrite(xml: &[u8], change: &Settings) -> Result<Vec<u8>> {
    let flag = |v: Option<bool>| v.map(|b| u8::from(b).to_string());
    // [MS-OI29500] 2.1.787 limits PivotTable captions to 255 characters.
    let string = |v: &Option<String>| -> Result<Option<String>> {
        if let Some(s) = v
            && (s.trim().is_empty()
                || s.chars().any(char::is_control)
                || s.encode_utf16().count() > 255)
        {
            return Err(invalid(
                "expected a pivot name or caption of 1 to 255 characters",
            ));
        }
        Ok(v.as_deref()
            .map(crate::raw::strings::encode_spreadsheet_text))
    };
    let compact = change.layout.map(|l| l == Layout::Compact);
    let outline = change.layout.map(|l| l != Layout::Tabular);
    let style = &change.style;
    let present = |v: &(&str, Option<String>)| v.1.is_some();
    let root: Vec<_> = [
        ("name", string(&change.name)?),
        ("rowGrandTotals", flag(change.row_grand_totals)),
        ("colGrandTotals", flag(change.col_grand_totals)),
        ("grandTotalCaption", string(&change.grand_total_caption)?),
        ("compact", flag(compact)),
        ("outline", flag(outline)),
        ("compactData", flag(compact)),
        ("outlineData", flag(outline)),
    ]
    .into_iter()
    .filter(present)
    .collect();
    let fields: Vec<_> = [
        ("compact", flag(compact)),
        ("outline", flag(outline)),
        ("insertBlankRow", flag(change.blank_rows)),
        ("defaultSubtotal", flag(change.subtotals)),
    ]
    .into_iter()
    .filter(present)
    .collect();
    let style: Vec<_> = [
        ("name", string(&style.name)?),
        ("showRowHeaders", flag(style.show_row_headers)),
        ("showColHeaders", flag(style.show_col_headers)),
        ("showRowStripes", flag(style.show_row_stripes)),
        ("showColStripes", flag(style.show_col_stripes)),
        ("showLastColumn", flag(style.show_last_column)),
    ]
    .into_iter()
    .filter(present)
    .collect();
    let mut output = Vec::with_capacity(xml.len());
    let mut cursor = 0;
    let mut styled = false;
    let mut insert = None;
    let mut prefix = String::new();
    let mut axis = false;
    let decoder = quick_xml::Reader::from_reader(xml).decoder();
    let end = visit(xml, &mut |tag, e, span| {
        let changes = match tag {
            Tag::Alternate => return Err(invalid("ambiguous pivot settings")),
            Tag::Root => {
                if let Some(p) = e.name().prefix() {
                    prefix = format!("{}:", std::str::from_utf8(p.as_ref()).map_err(malformed)?);
                }
                &root
            },
            Tag::Field if !fields.is_empty() => {
                if !matches!(
                    litchi_ooxml_common::xml::unqualified_attribute_value(e, b"axis", decoder)?
                        .as_deref(),
                    Some("axisRow" | "axisCol")
                ) {
                    return Ok(());
                }
                axis = true;
                &fields
            },
            Tag::Style => {
                if styled || insert.is_some() {
                    return Err(invalid("duplicate or misplaced pivot style"));
                }
                styled = true;
                &style
            },
            // ECMA-376 Part 1 §18.10.1.73 places pivotTableStyleInfo
            // before filters, hierarchy usage and the extension list.
            Tag::Tail if !styled && !style.is_empty() => {
                insert.get_or_insert(span.start);
                return Ok(());
            },
            _ => return Ok(()),
        };
        if !changes.is_empty() {
            output.extend_from_slice(&xml[cursor..span.start]);
            cursor = span.end;
            output.extend(attrs(&xml[span], changes)?);
        }
        Ok(())
    })?;
    if !axis && (change.blank_rows.is_some() || change.subtotals.is_some()) {
        return Err(invalid("pivot has no axis fields"));
    }
    if !styled && !style.is_empty() {
        let at = insert.unwrap_or(end);
        if at < cursor {
            return Err(invalid("out-of-order pivot table elements"));
        }
        output.extend_from_slice(&xml[cursor..at]);
        output.extend(attrs(
            format!("<{prefix}pivotTableStyleInfo/>").as_bytes(),
            &style,
        )?);
        cursor = at;
    }
    output.extend_from_slice(&xml[cursor..]);
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::pivot::styles::Style;

    #[test]
    fn inserts_prefixed_style_before_filters_and_preserves_extensions() {
        let xml = br#"<s:pivotTableDefinition xmlns:s="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:x="urn:other"><s:filters/><s:extLst><x:pivotTableStyleInfo name="Other"/></s:extLst></s:pivotTableDefinition>"#;
        let settings = Settings {
            style: Style {
                name: Some("A & B".into()),
                ..Style::default()
            },
            ..Settings::default()
        };
        let edited = rewrite(xml, &settings).unwrap();
        let expected = std::str::from_utf8(xml).unwrap().replace(
            "<s:filters/>",
            r#"<s:pivotTableStyleInfo name="A &amp; B"/><s:filters/>"#,
        );
        assert_eq!(edited, expected.as_bytes());
        assert_eq!(rewrite(&edited, &settings).unwrap(), edited);
    }
}
