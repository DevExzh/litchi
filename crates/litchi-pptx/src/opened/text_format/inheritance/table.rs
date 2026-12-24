//! Text defaults from DrawingML table style regions.

use super::{Drawing, Element, NamespaceResolver, RunProperties, element_scope, root};
use crate::table::Properties;
use litchi_drawingml::{
    color,
    text::body::{Font, TextFill},
};

type Regions = Vec<(String, RunProperties)>;

/// Text defaults indexed by table style ID and region.
#[derive(Default)]
pub struct TableTextStyles(Vec<(String, Regions)>);

impl TableTextStyles {
    /// Read the table style part, or the inline style of a self-contained graphic frame.
    ///
    /// # Errors
    /// Reports malformed XML. Unavailable definitions do not supply text defaults.
    pub fn read(xml: &[u8]) -> crate::Result<Self> {
        let node = root(xml)?;
        let scope = element_scope(xml, &node, &NamespaceResolver::default())?;
        let owner = Element { xml, node, scope };
        let mut entries = Vec::new();
        if owner.node.local(xml) == b"graphicFrame" {
            if let Some(style) = owner
                .a(b"graphic")
                .and_then(|g| g.a(b"graphicData"))
                .and_then(|g| g.a(b"tbl"))
                .and_then(|t| t.a(b"tblPr"))
                .and_then(|p| p.a(b"tableStyle"))
            {
                entries.push((String::new(), regions(&style)));
            }
        } else if owner.node.local(xml) == b"tblStyleLst" {
            for style in owner.kids(Drawing) {
                if style.node.local(xml) == b"tblStyle"
                    && let Some(id) = style.attr(b"styleId")
                {
                    entries.push((id, regions(&style)));
                }
            }
        }
        Ok(Self(entries))
    }

    /// Applicable region names and character properties in priority order.
    /// A missing or ambiguous definition has no reliable fallback.
    pub fn cell(
        &self,
        properties: &Properties,
        position: (usize, usize),
        size: (usize, usize),
    ) -> Option<impl Iterator<Item = (&'static str, &RunProperties)>> {
        let id = properties.style_id.as_deref().unwrap_or_default().trim();
        let mut found = self
            .0
            .iter()
            .filter(|(key, _)| key.eq_ignore_ascii_case(id));
        let (_, regions) = found.next()?;
        if found.next().is_some() {
            return None;
        }
        Some(
            properties
                .regions(position.0, position.1, size.0, size.1)
                .into_iter()
                .filter_map(move |(name, active)| {
                    if !active {
                        return None;
                    }
                    let (_, props) = regions.iter().find(|(key, _)| key == name)?;
                    Some((name, props))
                }),
        )
    }
}

fn regions(style: &Element<'_>) -> Regions {
    let mut regions = Vec::new();
    for region in style.kids(Drawing) {
        let Some(text) = region.a(b"tcTxStyle") else {
            continue;
        };
        let flag = |key: &[u8]| match text.attr(key)?.trim() {
            "on" | "1" | "true" => Some(true),
            "off" | "0" | "false" => Some(false),
            _ => None,
        };
        let font = text.a(b"font");
        let reference = text.a(b"fontRef").and_then(|r| r.attr(b"idx"));
        let face = |key: &[u8], major: &str, minor: &str| {
            let typeface = font
                .as_ref()
                .and_then(|f| f.a(key))
                .and_then(|f| f.attr(b"typeface"))
                .or_else(|| match reference.as_deref() {
                    Some("major") => Some(major.to_owned()),
                    Some("minor") => Some(minor.to_owned()),
                    _ => None,
                })?;
            Some(Font {
                typeface,
                ..Default::default()
            })
        };
        let fill = text
            .kids(Drawing)
            .find(|e| {
                matches!(
                    e.node.local(e.xml),
                    b"srgbClr" | b"schemeClr" | b"sysClr" | b"prstClr" | b"hslClr" | b"scrgbClr"
                )
            })
            .map(|e| {
                TextFill::Solid(color::read(&e.xml[e.node.span], &color::Limits::DEFAULT).ok())
            });
        let name = String::from_utf8_lossy(region.node.local(region.xml)).into_owned();
        regions.push((
            name,
            RunProperties {
                bold: flag(b"b"),
                italic: flag(b"i"),
                latin: face(b"latin", "+mj-lt", "+mn-lt"),
                east_asian: face(b"ea", "+mj-ea", "+mn-ea"),
                complex_script: face(b"cs", "+mj-cs", "+mn-cs"),
                fill,
                ..Default::default()
            },
        ));
    }
    regions
}
