//! Table-cell styles and column defaults (OpenDocument 1.3 Part 3
//! §3.15.2–3.15.3, §9.1.6 and §17.18).

use std::collections::BTreeMap;
use std::ops::Range;

use litchi_odf_common::{Error, XmlStreamLimits, core::ResolvedReader};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
};

use super::{
    CellProperties, CellStyleNode, FO, OFFICE, STYLE, TABLE, TextProperties,
    cell_style_node_markup, invalid_error, merge_cell_properties, merge_text_properties,
    parse_style_switch, push_optional_attribute,
};
use crate::model::protection::optional_attribute_resolved;

#[derive(Debug)]
struct Style {
    node: CellStyleNode,
    padding: String,
    range: Range<usize>,
}

impl Style {
    // Refuse to flatten extensions, maps or any other unmodeled markup.
    // Calc normally binds the style and fo prefixes at the root and
    // serializes a style with no properties as an empty element.
    fn reproducible(&self, xml: &str) -> litchi_core::Result<bool> {
        let Some(source) = xml.get(self.range.clone()) else {
            return Ok(false);
        };
        let authored = cell_style_node_markup(&self.node, &self.padding)?;
        if source == authored {
            return Ok(true);
        }
        let Some(rest) = source.strip_prefix("<style:style style:name=") else {
            return Ok(false);
        };
        let Some((_, body)) = authored.split_once(" style:name=") else {
            return Ok(false);
        };
        Ok(rest == body
            || rest
                .strip_suffix("/>")
                .is_some_and(|attrs| body.strip_suffix("></style:style>") == Some(attrs)))
    }
}

/// Common and automatic cell styles, indexed by ODF name.
#[derive(Debug, Default)]
pub struct CellFormats {
    automatic: BTreeMap<String, usize>,
    common: BTreeMap<String, usize>,
    styles: Vec<Style>,
    columns: Vec<Vec<(usize, Option<String>)>>,
}

impl CellFormats {
    /// Read the style header of one content part.
    ///
    /// # Errors
    /// Returns an error for invalid XML, duplicate styles or exceeded limits.
    pub fn parse(xml: &str, limits: XmlStreamLimits) -> Result<Self, Error> {
        Self::read(xml, None, limits, 0)
    }

    /// Read the available style parts and column headers. A zero sheet count
    /// stops the reader before the spreadsheet body.
    ///
    /// # Errors
    /// Returns an error for malformed style or column declarations or exceeded limits.
    pub fn read(
        xml: &str,
        common: Option<&str>,
        limits: XmlStreamLimits,
        sheets: usize,
    ) -> Result<Self, Error> {
        let mut formats = Self::default();
        if let Some(common) = common {
            formats.collect_package_cell_styles(common, limits, 0)?;
        }
        formats.collect_package_cell_styles(xml, limits, sheets)?;
        if formats.columns.len() != sheets {
            return Err(invalid_error("ODS column headers do not match the sheet catalog").into());
        }
        Ok(formats)
    }

    // This scanner is shared by Package::effective_cell_style and the
    // property adapter. Neither read path expands a repeated column.
    fn collect_package_cell_styles(
        &mut self,
        xml: &str,
        limits: XmlStreamLimits,
        sheets: usize,
    ) -> Result<(), Error> {
        let mut reader = ResolvedReader::from_xml_document(xml, limits)?;
        let mut depth = 0usize;
        let mut family = None;
        let mut styles_part = false;
        let mut current = false;
        let mut spreadsheet = false;
        let mut column_depth = 0;
        let offset = |pos| {
            usize::try_from(pos).map_err(|_| invalid_error("ODS style offset overflows usize"))
        };
        loop {
            let at = reader.buffer_position();
            let (ns, event) = reader.read_resolved_event()?;
            let office = ns == ResolveResult::Bound(Namespace(OFFICE.as_bytes()));
            let style = ns == ResolveResult::Bound(Namespace(STYLE.as_bytes()));
            let table = ns == ResolveResult::Bound(Namespace(TABLE.as_bytes()));
            let open = matches!(event, Event::Start(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let get = |uri: &str, name: &[u8]| {
                        optional_attribute_resolved(
                            reader.resolver(),
                            reader.decoder(),
                            &tag,
                            uri.as_bytes(),
                            name,
                        )
                    };
                    let local = tag.local_name();
                    let local = local.as_ref();
                    if office && depth == 0 {
                        styles_part = local == b"document-styles";
                    } else if office && depth == 1 {
                        if local == b"body" && sheets == 0 {
                            break;
                        }
                        family = match local {
                            b"automatic-styles" if open && !styles_part => Some(true),
                            b"styles" if open => Some(false),
                            _ => None,
                        };
                    } else if depth == 2
                        && style
                        && local == b"style"
                        && let Some(automatic) = family
                        && get(STYLE, b"family")?.as_deref() == Some("table-cell")
                    {
                        let name = get(STYLE, b"name")?.ok_or_else(|| {
                            invalid_error("ODS package table-cell style has no name")
                        })?;
                        let index = if automatic {
                            &mut self.automatic
                        } else {
                            &mut self.common
                        };
                        if index.insert(name.clone(), self.styles.len()).is_some() {
                            return Err(invalid_error("duplicate ODS cell style").into());
                        }
                        let node = CellStyleNode {
                            name,
                            parent: get(STYLE, b"parent-style-name")?,
                            data_style: get(STYLE, b"data-style-name")?,
                            cell: CellProperties::default(),
                            text: TextProperties::default(),
                        };
                        self.styles.push(Style {
                            node,
                            padding: String::new(),
                            range: offset(at)?..offset(reader.buffer_position())?,
                        });
                        current = open;
                    } else if current
                        && style
                        && depth == 3
                        && let Some(entry) = self.styles.last_mut()
                    {
                        match local {
                            b"table-cell-properties" => {
                                let cell = &mut entry.node.cell;
                                cell.background = get(FO, b"background-color")?;
                                cell.wrap = parse_style_switch(
                                    get(FO, b"wrap-option")?.as_deref(),
                                    "wrap",
                                    "no-wrap",
                                );
                                cell.vertical_align = get(STYLE, b"vertical-align")?;
                                cell.horizontal_align = get(FO, b"text-align")?;
                                cell.border = get(FO, b"border")?;
                                for key in [
                                    "fo:padding",
                                    "fo:padding-bottom",
                                    "fo:padding-left",
                                    "fo:padding-right",
                                    "fo:padding-top",
                                ] {
                                    push_optional_attribute(
                                        &mut entry.padding,
                                        key,
                                        get(FO, &key.as_bytes()[3..])?.as_deref(),
                                    );
                                }
                            },
                            b"text-properties" => {
                                let text = &mut entry.node.text;
                                let weight = get(FO, b"font-weight")?;
                                text.bold = parse_style_switch(weight.as_deref(), "bold", "normal")
                                    .or_else(|| weight?.parse::<u16>().ok().map(|w| w >= 600));
                                text.italic = parse_style_switch(
                                    get(FO, b"font-style")?.as_deref(),
                                    "italic",
                                    "normal",
                                );
                                text.underline = parse_style_switch(
                                    get(STYLE, b"text-underline-style")?.as_deref(),
                                    "solid",
                                    "none",
                                );
                                text.color = get(FO, b"color")?;
                                text.font_family =
                                    get(FO, b"font-family")?.or(get(STYLE, b"font-name")?);
                                text.font_size_pt = get(FO, b"font-size")?
                                    .and_then(|s| {
                                        if let Some(n) = s.strip_suffix("pt") {
                                            n.parse::<f64>().ok()
                                        } else {
                                            Some(
                                                super::sheet_features::length_cm(&s)? * 72.0 / 2.54,
                                            )
                                        }
                                    })
                                    .filter(|v| v.is_finite() && *v > 0.0);
                            },
                            _ => {},
                        }
                    } else if office && depth == 2 && local == b"spreadsheet" {
                        spreadsheet = open;
                    } else if spreadsheet && table {
                        if depth == 3 && local == b"table" {
                            self.columns.push(Vec::new());
                            column_depth = if open { 4 } else { 0 };
                        } else if depth == column_depth {
                            match local {
                                b"table-column-group"
                                | b"table-columns"
                                | b"table-header-columns"
                                    if open =>
                                {
                                    column_depth += 1
                                },
                                b"table-column" => {
                                    let runs = self
                                        .columns
                                        .last_mut()
                                        .ok_or_else(|| invalid_error("ODS column has no sheet"))?;
                                    let repeat = get(TABLE, b"number-columns-repeated")?
                                        .map_or(Some(1), |v| v.trim().parse().ok());
                                    let start = runs.last().map_or(0, |r| r.0);
                                    let end = repeat
                                        .filter(|&n| n > 0)
                                        .and_then(|n| start.checked_add(n))
                                        .ok_or_else(|| {
                                            invalid_error("invalid ODS column repetition")
                                        })?;
                                    runs.push((end, get(TABLE, b"default-cell-style-name")?));
                                },
                                b"table-row" | b"table-rows" | b"table-row-group"
                                | b"table-header-rows"
                                    if self.columns.len() == sheets =>
                                {
                                    break;
                                },
                                _ => {},
                            }
                        }
                    }
                    depth += usize::from(open);
                },
                Event::End(_) => {
                    depth -= 1;
                    if depth == 2
                        && current
                        && let Some(entry) = self.styles.last_mut()
                    {
                        entry.range.end = offset(reader.buffer_position())?;
                        current = false;
                    }
                    if depth == 1 {
                        family = None;
                    }
                    if depth == 2 {
                        spreadsheet = false;
                    }
                    if depth < column_depth {
                        column_depth = if depth < 4 { 0 } else { depth };
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(())
    }

    /// Direct cell style, with automatic styles taking precedence.
    pub fn get(&self, name: &str) -> Option<&CellStyleNode> {
        let i = self.automatic.get(name).or_else(|| self.common.get(name))?;
        Some(&self.styles[*i].node)
    }

    /// Direct column default at a zero-based sheet and logical column.
    pub fn column_default(&self, sheet: usize, column: usize) -> Option<&str> {
        let runs = self.columns.get(sheet)?;
        runs.get(runs.partition_point(|r| r.0 <= column))?
            .1
            .as_deref()
    }

    /// The selected style and its parents, nearest first. A malformed
    /// cycle cannot extend the search beyond the number of declarations.
    pub fn lineage(&self, name: &str) -> impl Iterator<Item = &CellStyleNode> {
        std::iter::successors(self.get(name), |style| {
            let parent = style.parent.as_ref()?;
            let index = self
                .common
                .get(parent)
                .or_else(|| self.automatic.get(parent))?;
            Some(&self.styles[*index].node)
        })
        .take(self.styles.len())
    }

    pub(crate) fn derive(
        &self,
        xml: &str,
        base: Option<&str>,
        cell: &CellProperties,
        text: &TextProperties,
    ) -> litchi_core::Result<(String, Option<String>)> {
        super::validate_cell_properties(cell)?;
        super::validate_text_properties(text)?;
        let mut node = CellStyleNode {
            name: String::new(),
            parent: None,
            data_style: None,
            cell: CellProperties::default(),
            text: TextProperties::default(),
        };
        let mut padding = "";
        if let Some(name) = base {
            if let Some(&i) = self.automatic.get(name) {
                let base = &self.styles[i];
                if !base.reproducible(xml)? {
                    return super::refuse_style_replacement("unmodeled automatic cell style");
                }
                node = base.node.clone();
                padding = &base.padding;
            } else if self.common.contains_key(name) {
                node.parent = Some(name.to_owned());
            } else {
                return super::refuse_style_replacement("unresolved cell style");
            }
        } else if self.common.contains_key("Default") {
            node.parent = Some("Default".to_owned());
        }
        merge_cell_properties(&mut node.cell, cell);
        merge_text_properties(&mut node.text, text);
        for &i in self.automatic.values() {
            let held = &self.styles[i];
            if held.node.cell == node.cell
                && held.node.text == node.text
                && held.node.parent == node.parent
                && held.node.data_style == node.data_style
                && held.padding == padding
                && held.reproducible(xml)?
            {
                return Ok((held.node.name.clone(), None));
            }
        }
        for i in 1..=self.styles.len() + 1 {
            node.name = format!("LitchiCell{i}");
            if self.get(&node.name).is_none() {
                break;
            }
        }
        let markup = cell_style_node_markup(&node, padding)?;
        Ok((node.name, Some(markup)))
    }
}
