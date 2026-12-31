//! Edit only the selected sheet entry of Calc's first view.

use super::{
    Archive, OFFICE, Result, children, escape_xml, invalid, invalid_error, scan, splice_part,
};

pub(super) const CONFIG: &str = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";

/// Per-sheet Calc view changes in settings.xml.
#[derive(Default, Debug, PartialEq)]
pub struct ViewChange {
    /// Percentage zoom.
    pub zoom: Option<u16>,
    /// Display grid lines.
    pub grid: Option<bool>,
    /// Frozen columns and rows. Zeroes remove fixed splits.
    pub freeze: Option<(u32, u32)>,
}

impl ViewChange {
    fn items(&self) -> Result<Vec<(&'static str, &'static str, String)>> {
        let mut items = Vec::new();
        if let Some(zoom) = self.zoom {
            if !(10..=400).contains(&zoom) {
                return invalid("invalid Calc zoom");
            }
            items.push(("ZoomType", "short", "0".to_owned()));
            items.push(("ZoomValue", "int", zoom.to_string()));
        }
        if let Some(show) = self.grid {
            items.push(("ShowGrid", "boolean", show.to_string()));
        }
        if let Some((x, y)) = self.freeze {
            if x >= super::MAX_COLUMNS || y >= super::MAX_ROWS {
                return invalid("Calc freeze is outside the grid");
            }
            // Calc measures each fixed split from the origin of its leading pane.
            if x != 0 {
                items.push(("PositionLeft", "int", "0".to_owned()));
            }
            if y != 0 {
                items.push(("PositionTop", "int", "0".to_owned()));
            }
            for (key, ty, n) in [
                ("HorizontalSplitMode", "short", if x == 0 { 0 } else { 2 }),
                ("VerticalSplitMode", "short", if y == 0 { 0 } else { 2 }),
                ("HorizontalSplitPosition", "int", x),
                ("VerticalSplitPosition", "int", y),
                ("PositionRight", "int", x),
                ("PositionBottom", "int", y),
                ("ActiveSplitRange", "short", if x == 0 { 2 } else { 3 }),
            ] {
                items.push((key, ty, n.to_string()));
            }
        }
        Ok(items)
    }
}

pub(crate) fn set(source: &[u8], sheet: &str, view: &ViewChange, max: usize) -> Result<Vec<u8>> {
    use litchi_odf_common::package::{Addition, rebuild_package};
    let package = Archive::from_bytes(source.to_vec())?;
    let path = "settings.xml";
    let exists = package.package().has_file(path)?;
    let xml = if exists {
        String::from_utf8(package.package().get_file(path)?)
            .map_err(|_| invalid_error("invalid ODS settings encoding"))?
    } else {
        format!(
            r#"<office:document-settings xmlns:office="{OFFICE}" xmlns:config="{CONFIG}" xmlns:ooo="http://openoffice.org/2004/office" office:version="1.3"><office:settings xmlns:office="{OFFICE}"></office:settings></office:document-settings>"#
        )
    };
    let spans = scan(&xml)?;
    let mut parent = super::super::one(&spans, OFFICE, "settings")?;
    let path_to_sheet = [
        ("config-item-set", "ooo:view-settings"),
        ("config-item-map-indexed", "Views"),
        ("config-item-map-entry", ""),
        ("config-item-map-named", "Tables"),
        ("config-item-map-entry", sheet),
    ];
    let mut remaining = &path_to_sheet[..];
    while let Some(&(tag, name)) = remaining.first() {
        let mut found = None;
        for i in children(&spans, parent, CONFIG, tag) {
            if name.is_empty() {
                found = Some(i);
                break;
            }
            if super::super::resolved_attribute(&xml, &spans, i, CONFIG, "name")?.as_deref()
                == Some(name)
                && found.replace(i).is_some()
            {
                return invalid("ambiguous Calc view");
            }
        }
        let Some(i) = found else { break };
        parent = i;
        remaining = &remaining[1..];
    }
    let mut edits = Vec::new();
    let mut extra = String::new();
    let mut existing = Vec::new();
    if remaining.is_empty() {
        for i in children(&spans, parent, CONFIG, "config-item") {
            if let Some(key) = super::super::resolved_attribute(&xml, &spans, i, CONFIG, "name")? {
                existing.push((key, i));
            }
        }
    }
    for (name, ty, value) in view.items()? {
        let item = format!(
            r#"<config:config-item xmlns:config="{CONFIG}" config:name="{name}" config:type="{ty}">{value}</config:config-item>"#
        );
        let mut found = false;
        for (key, i) in &existing {
            if key == name {
                let span = &spans[*i];
                if span.tag_end == span.end || xml[span.tag_end..span.close_start].trim() != value {
                    edits.push((span.start..span.end, item.as_bytes().to_vec()));
                }
                found = true;
            }
        }
        if !found {
            extra.push_str(&item);
        }
    }
    for &(tag, name) in remaining.iter().rev() {
        let attr = if name.is_empty() {
            String::new()
        } else {
            format!(" config:name=\"{}\"", escape_xml(name))
        };
        extra = format!("<config:{tag} xmlns:config=\"{CONFIG}\"{attr}>{extra}</config:{tag}>");
    }
    let owner = &spans[parent];
    if !exists {
        let mut xml = xml;
        xml.insert_str(owner.close_start, &extra);
        return rebuild_package(
            package.package(),
            package.content_xml(),
            vec![Addition {
                path: path.to_owned(),
                bytes: xml.into_bytes(),
                media_type: "text/xml".to_owned(),
            }],
            vec![],
            vec![],
            Vec::<String>::new(),
        );
    }
    if !extra.is_empty() {
        if super::is_self_closing_span(&xml, owner)? {
            let head = &xml[owner.start..owner.tag_end - 2];
            let tag = super::super::start_qname(&xml, owner)?;
            edits.push((
                owner.start..owner.end,
                format!("{head}>{extra}</{tag}>").into_bytes(),
            ));
        } else {
            edits.push((owner.close_start..owner.close_start, extra.into_bytes()));
        }
    }
    if edits.is_empty() {
        return Ok(source.to_vec());
    }
    splice_part(source, path, edits, max)
}
