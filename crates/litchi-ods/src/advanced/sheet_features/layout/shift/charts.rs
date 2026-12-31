//! A packaged chart holds its data addresses in the drawing, the chart
//! elements and Calc's descriptions in the cached data table.

use super::{Change, Grid, Origin, Result, Span, Splice, database, invalid, put, sf};
use crate::advanced::{DRAW, TABLE, XLINK, attribute_field, is_element, resolved_attribute};
use litchi_odf_common::{
    core::{XmlSourcePart, XmlSplicePublication},
    namespace::{CHARTNS, LOEXTNS},
    package::{edit::is_chart, resolve_package_path},
};
use std::collections::BTreeSet;

pub(in crate::advanced) fn chart_member(package: &sf::Archive, path: &str) -> Result<bool> {
    let Some((root, file)) = path.rsplit_once('/') else {
        return Ok(false);
    };
    let object = match (root, file) {
        ("ObjectReplacements", name) => name,
        (folder, "content.xml" | "meta.xml" | "styles.xml") => folder,
        _ => return Ok(false),
    };
    Ok(is_chart(package.package().package()?.manifest(), object))
}

impl Grid<'_> {
    /// Update the chart's refresh ranges even on a different sheet.
    /// The enclosing frame shares the picture anchor rules for line edits.
    pub(super) fn chart_frame(
        &self,
        frame: usize,
        change: Change<'_>,
        selected: bool,
        edits: &mut Vec<Splice>,
    ) -> Result<bool> {
        let mut object = None;
        for (i, child) in sf::drawing::descendants(self.spans, frame) {
            if child.parent == object
                && is_element(child, LOEXTNS, "p")
                && child.tag_end == child.end
            {
                continue;
            }
            if child.parent != Some(frame) {
                return Ok(false);
            }
            match (child.namespace.as_deref(), child.local.as_str()) {
                (Some(DRAW), "object") if object.is_none() => object = Some(i),
                (Some(DRAW), "image") | (Some(sf::SVG), "title" | "desc") => {},
                _ => return Ok(false),
            }
        }
        let Some(object) = object else {
            return Ok(false);
        };
        let path = self.chart_path(object)?;
        if !chart_member(self.package, &path)? || !self.package.package().has_file(&path)? {
            return invalid(format!(
                "cannot locate the embedded chart '{path}'. Restore the chart or remove its frame before editing sheets"
            ));
        }
        if selected && matches!(change, Change::Copy(_)) {
            return invalid(
                "copying a sheet with its own embedded chart would share the chart. Copy the cells and add a separate chart",
            );
        }
        if let Change::Rename(_) = change {
            self.chart_addresses(self.xml, self.spans, frame, change, edits)?;
        }
        if matches!(change, Change::Rename(_)) || change.rows().is_some() {
            self.chart_addresses(self.xml, self.spans, object, change, edits)?;
        }
        Ok(true)
    }

    fn chart_path(&self, i: usize) -> Result<String> {
        let Some(href) = resolved_attribute(self.xml, self.spans, i, XLINK, "href")? else {
            return invalid("save the inline chart as a packaged ODS chart before editing sheets");
        };
        Ok(format!("{}/content.xml", resolve_package_path(&href)?))
    }

    fn chart_addresses(
        &self,
        xml: &str,
        spans: &[Span],
        index: usize,
        change: Change<'_>,
        edits: &mut Vec<Splice>,
    ) -> Result<()> {
        let s = &spans[index];
        let original = &xml[s.start..s.tag_end];
        let mut tag = None;
        for (key, value) in sf::tag_parts(original)?.1 {
            let Some((_, local)) = key.split_once(':') else {
                continue;
            };
            let ns = match local {
                "notify-on-update-of-ranges" => DRAW,
                "end-cell-address" | "cell-range-address" => TABLE,
                _ if local.ends_with("-address") || local.ends_with("-range") => CHARTNS,
                _ => continue,
            };
            if attribute_field(xml, spans, index, ns, local, true)?.as_ref() != Some(&key) {
                continue;
            }
            let new = self.addresses(&value, change, Origin::default(), false)?;
            if new != value {
                tag = Some(database::replace(
                    tag.as_deref().unwrap_or(original),
                    &key,
                    &new,
                )?);
            }
        }
        if let Some(tag) = tag {
            put(edits, s.start..s.tag_end, tag);
        }
        Ok(())
    }

    /// A chart can occur in several frames. Publish its changes just once.
    pub(super) fn update_charts(
        &self,
        change: Change<'_>,
        parts: &mut Vec<XmlSplicePublication>,
    ) -> Result<()> {
        let mut seen = BTreeSet::new();
        // Objects in the document preamble do not belong to the sheets.
        let spreadsheet = self.spans[self.table]
            .parent
            .ok_or_else(|| sf::invalid_error("missing spreadsheet"))?;
        for (i, object) in sf::drawing::descendants(self.spans, spreadsheet) {
            if !is_element(object, DRAW, "object")
                || !object
                    .parent
                    .is_some_and(|p| is_element(&self.spans[p], DRAW, "frame"))
            {
                continue;
            }
            let path = self.chart_path(i)?;
            if !chart_member(self.package, &path)? || !seen.insert(path.clone()) {
                continue;
            }
            let part = XmlSourcePart::load(self.package.package(), path)?;
            let xml = std::str::from_utf8(part.bytes())
                .map_err(|_| sf::invalid_error("invalid embedded ODS chart encoding"))?;
            let spans = sf::scan(xml)?;
            let chart = crate::advanced::one(&spans, CHARTNS, "chart")?;
            let link = resolved_attribute(xml, &spans, chart, XLINK, "href")?;
            if link.as_deref().is_some_and(|link| link != "..") {
                continue;
            }
            // Excel can omit the link on both local and worksheet charts.
            // A chart's own table supplies its series when there is no
            // link or plot range pointing back to the workbook.
            let mut local = None;
            let mut workbook = link.is_some();
            let mut edits = Vec::new();
            for (i, s) in spans.iter().enumerate() {
                if s.parent == Some(chart) && is_element(s, TABLE, "table") {
                    local = resolved_attribute(xml, &spans, i, TABLE, "name")?;
                }
                if !workbook && is_element(s, CHARTNS, "plot-area") {
                    workbook =
                        resolved_attribute(xml, &spans, i, TABLE, "cell-range-address")?.is_some();
                }
                let tag = &xml[s.start..s.tag_end];
                if tag.contains("-address") || tag.contains("-range") {
                    self.chart_addresses(xml, &spans, i, change, &mut edits)?;
                }
                if is_element(s, sf::SVG, "desc")
                    && let Some(g) = s.parent.filter(|&g| is_element(&spans[g], DRAW, "g"))
                    && spans[g]
                        .parent
                        .is_some_and(|p| is_element(&spans[p], TABLE, "table-cell"))
                    && !xml[s.tag_end..s.close_start].contains('<')
                    && let Ok(value) = quick_xml::escape::unescape(&xml[s.tag_end..s.close_start])
                    && sf::parse_address(&value).is_some()
                {
                    let new = self.addresses(&value, change, Origin::default(), false)?;
                    if new != value {
                        let desc = format!(
                            "{tag}{}{}",
                            sf::escape_xml(&new),
                            &xml[s.close_start..s.end]
                        );
                        put(&mut edits, s.start..s.end, desc);
                    }
                }
            }
            if !edits.is_empty() {
                if let Some(name) = local
                    && (self.is_sheet(&name)
                        || matches!(change, Change::Rename(to) if name.to_lowercase() == to.to_lowercase()))
                {
                    if !workbook && self.is_sheet(&name) {
                        continue;
                    }
                    // Calc resolves the sheet and Excel resolves the cache.
                    return invalid(format!(
                        "the worksheet name '{name}' conflicts with the data table in '{}'. Give the chart and worksheet distinct table names",
                        part.path()
                    ));
                }
                parts.push(sf::publication(&part, edits)?);
            }
        }
        Ok(())
    }
}
