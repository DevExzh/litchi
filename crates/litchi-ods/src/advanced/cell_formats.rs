//! Direct cell formatting in office:automatic-styles (OpenDocument 1.3
//! Part 3 §3.15.3, §17.18). Stop before the spreadsheet body.

use super::{
    CellProperties, CellStyleNode, FO, OFFICE, STYLE, TextProperties, cell_style_node_markup,
    invalid_error, merge_cell_properties, merge_text_properties, parse_style_switch,
};
use crate::model::protection::optional_attribute_resolved;
use litchi_odf_common::{Error, XmlStreamLimits, core::ResolvedReader};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
};
use std::collections::BTreeMap;

/// Direct automatic table-cell styles. Only exact, fully modeled styles
/// can be used as bases for a new style.
#[derive(Debug, Default)]
pub struct CellFormats {
    names: BTreeMap<String, usize>,
    styles: Vec<(CellStyleNode, bool)>,
}

impl CellFormats {
    /// Read direct automatic formatting from a content part.
    ///
    /// # Errors
    /// Returns an error for invalid XML, duplicate styles or exceeded limits.
    pub fn parse(xml: &str, limits: XmlStreamLimits) -> Result<Self, Error> {
        Self::collect(xml, limits, false)
    }

    pub(crate) fn collect(
        xml: &str,
        limits: XmlStreamLimits,
        for_edit: bool,
    ) -> Result<Self, Error> {
        let offset = |pos| {
            usize::try_from(pos).map_err(|_| invalid_error("ODS style offset overflows usize"))
        };
        let mut reader = ResolvedReader::from_xml_document(xml, limits)?;
        let mut formats = Self::default();
        let mut depth = 0;
        let mut automatic = false;
        let mut current = None;
        loop {
            let at = offset(reader.buffer_position())?;
            let (ns, event) = reader.read_resolved_event()?;
            let style = ns == ResolveResult::Bound(Namespace(STYLE.as_bytes()));
            let office = ns == ResolveResult::Bound(Namespace(OFFICE.as_bytes()));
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
                    if depth == 1 && office {
                        if local.as_ref() == b"body" {
                            break;
                        }
                        automatic = open && local.as_ref() == b"automatic-styles";
                    } else if automatic
                        && style
                        && depth == 2
                        && local.as_ref() == b"style"
                        && get(STYLE, b"family")?.as_deref() == Some("table-cell")
                        && let Some(name) = get(STYLE, b"name")?
                    {
                        let node = CellStyleNode {
                            name: name.clone(),
                            parent: get(STYLE, b"parent-style-name")?,
                            data_style: get(STYLE, b"data-style-name")?,
                            cell: CellProperties::default(),
                            text: TextProperties::default(),
                        };
                        if formats.names.insert(name, formats.styles.len()).is_some() {
                            return Err(invalid_error("duplicate ODS cell style").into());
                        }
                        formats.styles.push((node, false));
                        if open {
                            current = Some(at);
                        }
                    } else if depth == 3
                        && style
                        && current.is_some()
                        && let Some((node, _)) = formats.styles.last_mut()
                    {
                        match local.as_ref() {
                            b"table-cell-properties" => {
                                node.cell.background = get(FO, b"background-color")?;
                                node.cell.wrap = parse_style_switch(
                                    get(FO, b"wrap-option")?.as_deref(),
                                    "wrap",
                                    "no-wrap",
                                );
                                node.cell.vertical_align = get(STYLE, b"vertical-align")?;
                            },
                            b"text-properties" => {
                                node.text.bold = parse_style_switch(
                                    get(FO, b"font-weight")?.as_deref(),
                                    "bold",
                                    "normal",
                                );
                                node.text.italic = parse_style_switch(
                                    get(FO, b"font-style")?.as_deref(),
                                    "italic",
                                    "normal",
                                );
                                node.text.color = get(FO, b"color")?;
                                node.text.font_family =
                                    get(FO, b"font-family")?.or(get(STYLE, b"font-name")?);
                                node.text.font_size_pt = get(FO, b"font-size")?
                                    .and_then(|s| s.strip_suffix("pt")?.parse::<f64>().ok())
                                    .filter(|n| n.is_finite() && *n > 0.0);
                            },
                            _ => {},
                        }
                    }
                    depth += usize::from(open);
                },
                Event::End(_) => {
                    depth -= 1;
                    if depth == 1 && automatic {
                        break;
                    }
                    if depth == 2
                        && let Some(start) = current.take()
                        && for_edit
                        && let Some((node, reusable)) = formats.styles.last_mut()
                    {
                        // A round trip through the writer must preserve every byte.
                        // In particular a style with maps or extensions is never flattened.
                        let source = &xml[start..offset(reader.buffer_position())?];
                        let authored = cell_style_node_markup(node)?;
                        // Calc usually declares style and fo on the document root.
                        *reusable = source == authored
                            || source.strip_prefix("<style:style style:name=").is_some_and(
                                |rest| {
                                    authored
                                        .split_once(" style:name=")
                                        .is_some_and(|(_, body)| body == rest)
                                },
                            );
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(formats)
    }

    /// The direct attributes of one automatic style.
    pub fn get(&self, name: &str) -> Option<&CellStyleNode> {
        self.styles
            .get(*self.names.get(name)?)
            .map(|(node, _)| node)
    }

    /// Derive a style without mutating any cells sharing its base. Return
    /// the reference and a definition only if one needs to be inserted.
    ///
    /// # Errors
    /// Refuses a base whose complete markup cannot be reproduced.
    pub(crate) fn derive(
        &self,
        common: Option<&str>,
        base: Option<&str>,
        cell: &CellProperties,
        text: &TextProperties,
    ) -> litchi_core::Result<(String, Option<String>)> {
        super::validate_cell_properties(cell)?;
        super::validate_text_properties(text)?;
        let mut style = match base {
            Some(name) => match self.names.get(name).and_then(|&i| self.styles.get(i)) {
                Some((node, true)) => node.clone(),
                _ => {
                    return Err(litchi_core::Error::Refused(
                        litchi_core::edit::Refusal::new(
                            litchi_core::edit::RefusalKind::UnsupportedOperation,
                            "ods.cell.format",
                            "direct formatting would replace an imported style. Clear the style first or select a named style",
                        ),
                    ));
                },
            },
            None => CellStyleNode {
                name: String::new(),
                parent: None,
                data_style: None,
                cell: CellProperties::default(),
                text: TextProperties::default(),
            },
        };
        merge_cell_properties(&mut style.cell, cell);
        merge_text_properties(&mut style.text, text);
        for (held, reusable) in &self.styles {
            if *reusable
                && held.cell == style.cell
                && held.text == style.text
                && held.parent == style.parent
                && held.data_style == style.data_style
            {
                return Ok((held.name.clone(), None));
            }
        }
        // Use a fresh name even if styles.xml has a common style with the same prefix.
        let mut named = BTreeMap::new();
        if let Some(xml) = common {
            super::collect_package_cell_styles(xml, &mut named)?;
        }
        for i in 1..=self.styles.len() + named.len() + 1 {
            style.name = format!("LitchiCell{i}");
            if !self.names.contains_key(&style.name) && !named.contains_key(&style.name) {
                break;
            }
        }
        Ok((style.name.clone(), Some(cell_style_node_markup(&style)?)))
    }
}
