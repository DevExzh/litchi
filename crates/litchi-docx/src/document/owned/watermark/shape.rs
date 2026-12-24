//! Word's VML watermark shapes. Keep offsets into the original header so that
//! changing one attribute never regenerates a paragraph, run or shape.
use super::super::stories;
use crate::document::{Error, Refusal, Result};
use crate::part_scan::{self, Element, Tree};
use crate::picture_spans::with_attribute;
use crate::writer::{ImageWatermark, Watermark};

const VML: &str = "urn:schemas-microsoft-com:vml";
const PICTURE: &str = "WordPictureWatermark";
const TEXT: &str = "PowerPlusWaterMarkObject";

/// Watermark attributes in VML units. An absent attribute in an edit is left alone.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct WatermarkShape {
    /// Text path string, absent on a picture.
    pub text: Option<String>,
    /// VML fill colour.
    pub color: Option<String>,
    /// Text path font family.
    pub font: Option<String>,
    /// Rotation in degrees.
    pub rotation: Option<i32>,
    /// Fractional opacity.
    pub opacity: Option<String>,
    /// Font size in points, including its unit.
    pub size: Option<String>,
    /// Shape width including its unit.
    pub width: Option<String>,
    /// Shape height including its unit.
    pub height: Option<String>,
    /// Header-local picture relationship, obtained on read.
    pub image_id: Option<String>,
}

impl WatermarkShape {
    /// Read the first watermark in a header without loading image data.
    ///
    /// # Errors
    /// Returns an error for unreadable XML.
    pub fn first(xml: &[u8]) -> Result<Option<Self>> {
        if !xml.windows(5).any(|s| s == b"shape") {
            return Ok(None);
        }
        let tree = scan(xml)?;
        Ok(find(&tree).next().map(|m| m.values))
    }
}

pub(super) fn invalid() -> Error {
    Error::Refused {
        position: 0,
        reason: Refusal::InvalidPropertyValue,
    }
}

pub(super) fn scan(xml: &[u8]) -> Result<Tree> {
    Ok(part_scan::scan_qualified(xml, 256, |_| true)?)
}

fn namespace<'a>(tree: &'a Tree, mut index: usize, prefix: &[u8]) -> Option<&'a [u8]> {
    loop {
        let element = &tree.elements[index];
        for (key, value) in &element.declarations {
            if key.as_deref().unwrap_or_default() == prefix {
                return Some(value);
            }
        }
        index = element.parent?;
    }
}

fn style<'a>(e: &'a Element, key: &str) -> Option<&'a str> {
    e.attribute(b"style")?.split(';').rev().find_map(|s| {
        let (name, value) = s.split_once(':')?;
        name.trim().eq_ignore_ascii_case(key).then(|| value.trim())
    })
}

pub(super) struct Mark<'a> {
    shape: &'a Element,
    child: &'a Element,
    fill: Option<&'a Element>,
    id: Option<&'a str>,
    pub(super) values: WatermarkShape,
}

pub(super) fn find(tree: &Tree) -> impl Iterator<Item = Mark<'_>> {
    let vml = move |i: usize| namespace(tree, i, &tree.elements[i].prefix) == Some(VML.as_bytes());
    tree.elements
        .iter()
        .enumerate()
        .filter_map(move |(i, shape)| {
            if !shape.is(b"shape") || !vml(i) {
                return None;
            }
            let id = shape.attribute(b"id").unwrap_or_default();
            let named = id.starts_with(TEXT) || id.starts_with(PICTURE);
            let background = shape.attribute(b"type") == Some("#_x0000_t136")
                && style(shape, "z-index").is_some_and(|s| s.starts_with('-'))
                && style(shape, "mso-position-horizontal") == Some("center")
                && style(shape, "mso-position-vertical") == Some("center");
            if !named && !background {
                return None;
            }
            let child = |local: &[u8]| {
                tree.children(i)
                    .find(|&j| tree.elements[j].is(local) && vml(j))
            };
            let fill = child(b"fill").map(|j| &tree.elements[j]);
            let mut values = WatermarkShape {
                width: style(shape, "width").map(str::to_owned),
                height: style(shape, "height").map(str::to_owned),
                rotation: Some(
                    style(shape, "rotation")
                        .and_then(|s| s.parse::<i32>().ok())
                        .unwrap_or_default()
                        .rem_euclid(360),
                ),
                ..Default::default()
            };
            let (child, attr) = if let Some(j) = child(b"textpath") {
                let path = &tree.elements[j];
                values.text = Some(path.attribute(b"string")?.to_owned());
                values.font = Some(
                    style(path, "font-family")
                        .unwrap_or("Cambria")
                        .trim_matches(['"', '\''])
                        .to_owned(),
                );
                values.size = Some(style(path, "font-size").unwrap_or("1pt").to_owned());
                let color = fill
                    .and_then(|e| e.attribute(b"color"))
                    .or_else(|| shape.attribute(b"fillcolor"));
                values.color = Some(match color {
                    Some(color) if !color.eq_ignore_ascii_case("black") => {
                        color.to_ascii_uppercase()
                    },
                    _ => "#000000".to_owned(),
                });
                values.opacity = Some(
                    fill.and_then(|e| e.attribute(b"opacity"))
                        .unwrap_or("1")
                        .to_owned(),
                );
                (path, None)
            } else {
                let j = child(b"imagedata")?;
                let data = &tree.elements[j];
                let (key, value) = data.attributes.iter().find(|(name, _)| {
                    name.strip_suffix(b":id")
                        .and_then(|p| namespace(tree, j, p))
                        .is_some_and(|ns| {
                            ns == stories::relationships_namespace(false).as_bytes()
                                || ns == stories::relationships_namespace(true).as_bytes()
                        })
                })?;
                values.image_id = Some(value.clone());
                (data, Some(std::str::from_utf8(key).ok()?))
            };
            Some(Mark {
                shape,
                child,
                fill,
                id: attr,
                values,
            })
        })
}

fn set_style(style: &mut String, key: &str, value: &str) {
    let mut offset = 0;
    let mut ranges = Vec::new();
    for item in style.split(';') {
        if let Some((k, _)) = item.split_once(':')
            && k.trim().eq_ignore_ascii_case(key)
        {
            ranges.push(offset + k.len() + 1..offset + item.len());
        }
        offset += item.len() + 1;
    }
    if !ranges.is_empty() {
        for range in ranges.into_iter().rev() {
            style.replace_range(range, value)
        }
        return;
    }
    if !style.is_empty() && !style.ends_with(';') {
        style.push(';')
    }
    style.push_str(key);
    style.push(':');
    style.push_str(value);
}

impl Mark<'_> {
    pub(super) fn rewrite(
        &self,
        xml: &[u8],
        change: Option<&WatermarkShape>,
        image_id: Option<&str>,
    ) -> Result<Vec<u8>> {
        let Some(p) = change else {
            return Ok(part_scan::splice(
                xml,
                self.shape.start,
                self.shape.end,
                b"",
            ));
        };
        let old = &self.values;
        let mut shape = self
            .shape
            .attribute(b"style")
            .unwrap_or_default()
            .to_owned();
        let mut path = self
            .child
            .attribute(b"style")
            .unwrap_or_default()
            .to_owned();
        let mut out = xml.to_vec();
        if let Some(n) = p.rotation
            && Some(n) != old.rotation
        {
            set_style(&mut shape, "rotation", &n.to_string())
        }
        for (key, next, before) in [
            ("width", &p.width, &old.width),
            ("height", &p.height, &old.height),
        ] {
            if let Some(value) = next
                && next != before
            {
                set_style(&mut shape, key, value)
            }
        }
        if let Some(font) = &p.font
            && p.font != old.font
        {
            set_style(&mut path, "font-family", &format!("\"{font}\""))
        }
        if let Some(size) = &p.size
            && p.size != old.size
        {
            set_style(&mut path, "font-size", size)
        }
        let mut edits = Vec::new();
        let mut tag = |e: &Element, attrs: [(&str, Option<&str>); 2]| -> Result<()> {
            let mut bytes = xml[e.start..e.tag_end].to_vec();
            for (key, value) in attrs {
                if let Some(value) = value
                    && e.attribute(key.as_bytes()).unwrap_or_default() != value
                {
                    bytes = with_attribute(&bytes, key, value).ok_or_else(invalid)?;
                }
            }
            edits.push((e.start, e.tag_end, bytes));
            Ok(())
        };
        let color = p.color.as_deref().filter(|c| {
            p.color != old.color
                || self
                    .shape
                    .attribute(b"fillcolor")
                    .is_some_and(|v| !v.eq_ignore_ascii_case(c))
        });
        tag(self.shape, [("style", Some(&shape)), ("fillcolor", color)])?;
        let data = match self.id {
            Some(id) => (id, image_id),
            None => ("string", p.text.as_deref()),
        };
        tag(self.child, [("style", Some(&path)), data])?;
        let opacity = p.opacity.as_deref().filter(|_| p.opacity != old.opacity);
        if let Some(fill) = self.fill {
            tag(
                fill,
                [
                    ("opacity", opacity),
                    (
                        "color",
                        color.filter(|_| fill.attribute(b"color").is_some()),
                    ),
                ],
            )?;
        } else if let Some(opacity) = opacity {
            let fill = format!(
                r#"<v:fill xmlns:v="{VML}" opacity="{}"/>"#,
                part_scan::escape(opacity)
            );
            edits.push((self.shape.tag_end, self.shape.tag_end, fill.into_bytes()));
        }
        edits.sort_unstable_by_key(|edit| edit.0);
        for (start, end, bytes) in edits.into_iter().rev() {
            out.splice(start..end, bytes);
        }
        Ok(out)
    }
}

pub(super) fn insert(
    xml: &[u8],
    tree: &Tree,
    number: u32,
    strict: bool,
    p: &WatermarkShape,
    picture: Option<(&ImageWatermark, &str)>,
) -> Result<Vec<u8>> {
    let w = if strict {
        stories::STRICT_WORD_NAMESPACE
    } else {
        stories::WORD_NAMESPACE
    };
    let r = stories::relationships_namespace(strict);
    let para = match picture {
        Some((image, id)) => image.to_header_xml(number, id)?.replacen(TEXT, PICTURE, 1),
        None => {
            let mut mark = Watermark::text("");
            mark.set_color("#000000");
            mark.to_header_xml(number)?
        },
    };
    let start = format!(
        r#"<w:p xmlns:w="{w}" xmlns:v="{VML}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="{r}">"#
    );
    let mut para = para.replacen("<w:p>", &start, 1);
    // Word can share a shape type among runs. In particular a previous removal
    // may have left the definition for another shape in this header.
    let kind = if picture.is_some() {
        "_x0000_t75"
    } else {
        "_x0000_t136"
    };
    if tree.elements.iter().enumerate().any(|(i, e)| {
        e.is(b"shapetype")
            && e.attribute(b"id") == Some(kind)
            && namespace(tree, i, &e.prefix) == Some(VML.as_bytes())
    }) {
        let begin = para.find("<v:shapetype ").ok_or_else(invalid)?;
        let end = para.find("<v:shape ").ok_or_else(invalid)?;
        para.replace_range(begin..end, "");
    }
    let fresh = scan(para.as_bytes())?;
    let mark = find(&fresh).next().ok_or_else(invalid)?;
    let paragraph = mark.rewrite(para.as_bytes(), Some(p), None)?;
    let root = tree.root()?;
    if root.empty {
        let mut bytes = xml[..root.tag_end - 2].to_vec();
        bytes.push(b'>');
        bytes.extend_from_slice(&paragraph);
        bytes.extend_from_slice(
            format!("</{}>", part_scan::qualified(&root.prefix, "hdr")).as_bytes(),
        );
        bytes.extend_from_slice(&xml[root.end..]);
        return Ok(bytes);
    }
    Ok(part_scan::splice(xml, root.close, root.close, &paragraph))
}
