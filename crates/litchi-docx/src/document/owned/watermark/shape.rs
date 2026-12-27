//! Word's VML watermark shapes. Keep offsets into the original header so that
//! changing one attribute never regenerates a paragraph, run or shape.
use super::super::stories;
use super::alternate;
use crate::document::{Error, Refusal, Result};
use crate::part_scan::{self, Element, Tree};
use crate::picture_spans::with_attribute;
use std::collections::BTreeSet;

pub(super) const VML: &str = "urn:schemas-microsoft-com:vml";
pub(super) const PICTURE: &str = "WordPictureWatermark";
pub(super) const TEXT: &str = "PowerPlusWaterMarkObject";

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
    pub rotation: Option<f64>,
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
    /// Decode the decimal, percentage and fixed-point forms of a VML opacity.
    #[must_use]
    pub fn opacity(raw: &str) -> Option<String> {
        let (value, divisor) = if let Some(n) = raw.strip_suffix('f') {
            (n, 65536.)
        } else if let Some(n) = raw.strip_suffix('%') {
            (n, 100.)
        } else {
            (raw, 1.)
        };
        let n = value.parse::<f64>().ok()? / divisor;
        (0.0..=1.0).contains(&n).then(|| {
            if divisor == 1. {
                raw.to_owned()
            } else {
                n.to_string()
            }
        })
    }

    /// Read every watermark in a header in source order, without loading pictures.
    ///
    /// # Errors
    /// Returns an error for unreadable XML.
    pub fn all(xml: &[u8]) -> Result<Vec<Self>> {
        Ok(find(&scan(xml)?).map(|m| m.values).collect())
    }

    /// Read the first watermark in a header without loading image data.
    ///
    /// # Errors
    /// Returns an error for unreadable XML.
    pub fn first(xml: &[u8]) -> Result<Option<Self>> {
        let tree = scan(xml)?;
        Ok(find(&tree).next().map(|m| m.values))
    }
}

/// Whether a run holds the name of a watermark shape.
pub(in crate::document::owned) fn may_hold(run: &[u8]) -> bool {
    run.windows(8)
        .any(|name| name.eq_ignore_ascii_case(b"atermark"))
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

pub(super) fn namespace<'a>(tree: &'a Tree, mut index: usize, prefix: &[u8]) -> Option<&'a [u8]> {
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

pub(super) fn relation<'a>(tree: &'a Tree, i: usize, suffix: &[u8]) -> Option<(&'a str, &'a str)> {
    let (key, value) = tree.elements[i].attributes.iter().find(|(name, _)| {
        name.strip_suffix(suffix)
            .and_then(|p| namespace(tree, i, p))
            .is_some_and(|ns| {
                ns == stories::relationships_namespace(false).as_bytes()
                    || ns == stories::relationships_namespace(true).as_bytes()
            })
    })?;
    Some((std::str::from_utf8(key).ok()?, value))
}

fn named(id: &str) -> bool {
    [TEXT, PICTURE].iter().any(|s| {
        id.get(..s.len())
            .is_some_and(|prefix| prefix.eq_ignore_ascii_case(s))
    })
}

pub(super) struct Mark<'a> {
    pub(super) tree: &'a Tree,
    pub(super) index: usize,
    pub(super) alternate: Option<usize>,
    pub(super) gallery: Option<usize>,
    shape: &'a Element,
    child: &'a Element,
    fill: Option<&'a Element>,
    id: Option<&'a str>,
    pub(super) values: WatermarkShape,
}

#[inline(never)]
pub(super) fn find(tree: &Tree) -> std::vec::IntoIter<Mark<'_>> {
    let vml = move |i: usize| namespace(tree, i, &tree.elements[i].prefix) == Some(VML.as_bytes());
    tree.elements
        .iter()
        .enumerate()
        .filter_map(move |(i, shape)| {
            if !shape.is(b"shape") || !vml(i) {
                return None;
            }
            let id = shape.attribute(b"id").unwrap_or_default();
            let mut alternate = None;
            let mut gallery = None;
            let mut parent = shape.parent;
            while let Some(at) = parent {
                let e = &tree.elements[at];
                if e.is(b"del") || e.is(b"moveFrom") {
                    return None;
                }
                if e.is(b"AlternateContent")
                    && namespace(tree, at, &e.prefix) == Some(alternate::MC)
                {
                    alternate = Some(at);
                }
                if e.is(b"sdt")
                    && let Some(g) = tree
                        .child(at, b"sdtPr")
                        .and_then(|p| tree.child(p, b"docPartObj"))
                        .and_then(|p| tree.child(p, b"docPartGallery"))
                    && tree.elements[g]
                        .attributes
                        .iter()
                        .any(|(k, v)| k.ends_with(b":val") && v.eq_ignore_ascii_case("Watermarks"))
                {
                    gallery = Some(at)
                }
                parent = e.parent;
            }
            if !named(id)
                && gallery.is_none()
                && !alternate.is_some_and(|root| {
                    tree.elements[root + 1..i]
                        .iter()
                        .any(|e| e.is(b"docPr") && e.attribute(b"name").is_some_and(named))
                })
            {
                return None;
            }
            let child = |local: &[u8]| {
                tree.children(i)
                    .find(|&j| tree.elements[j].is(local) && vml(j))
            };
            let fill = child(b"fill").map(|j| &tree.elements[j]);
            let turn = style(shape, "rotation").unwrap_or("0");
            let (turn, unit) = match turn.strip_suffix("fd") {
                Some(turn) => (turn, 65536.),
                None => (turn, 1.),
            };
            let turn = turn.parse::<f64>().ok().filter(|n| n.is_finite());
            let mut values = WatermarkShape {
                width: style(shape, "width").map(str::to_owned),
                height: style(shape, "height").map(str::to_owned),
                rotation: Some((turn.unwrap_or_default() / unit).rem_euclid(360.)),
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
                values.color = Some(color.unwrap_or("#000000").to_owned());
                values.opacity = WatermarkShape::opacity(
                    fill.and_then(|e| e.attribute(b"opacity")).unwrap_or("1"),
                );
                (path, None)
            } else {
                let j = child(b"imagedata")?;
                let data = &tree.elements[j];
                let (key, value) = relation(tree, j, b":id")?;
                values.image_id = Some(value.to_owned());
                (data, Some(key))
            };
            Some(Mark {
                tree,
                index: i,
                alternate,
                gallery,
                shape,
                child,
                fill,
                id: attr,
                values,
            })
        })
        .collect::<Vec<_>>()
        .into_iter()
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

/// Whether two attribute values are the same number, or both absent.
#[inline(never)]
pub(super) fn same_number(a: &Option<String>, b: &Option<String>) -> bool {
    let [a, b] = [a, b].map(|n| n.as_deref().and_then(|n| n.parse::<f64>().ok()));
    a == b
}

pub(super) type Edits = Vec<(usize, usize, Vec<u8>)>;

pub(super) fn tag(
    xml: &[u8],
    edits: &mut Edits,
    e: &Element,
    attrs: [(&str, Option<&str>); 2],
) -> Result<()> {
    let mut bytes: Option<Vec<u8>> = None;
    for (key, value) in attrs {
        if let Some(value) = value
            && e.attribute(key.as_bytes()).unwrap_or_default() != value
        {
            bytes = Some(
                with_attribute(
                    bytes.as_deref().unwrap_or(&xml[e.start..e.tag_end]),
                    key,
                    value,
                )
                .ok_or_else(invalid)?,
            );
        }
    }
    if let Some(bytes) = bytes {
        edits.push((e.start, e.tag_end, bytes))
    }
    Ok(())
}

/// `xml` with `edits` applied, whatever their order.
pub(super) fn apply(xml: &[u8], mut edits: Edits) -> Vec<u8> {
    let mut out = xml.to_vec();
    while let Some(last) = (0..edits.len()).max_by_key(|&i| (edits[i].0, edits[i].1)) {
        let (start, end, bytes) = edits.swap_remove(last);
        out = part_scan::splice(&out, start, end, &bytes);
    }
    out
}

impl Mark<'_> {
    /// Add the picture relationships of both forms to `ids`.
    pub(super) fn pictures(&self, ids: &mut BTreeSet<String>) {
        let both = [self.values.image_id.as_deref(), self.alternate_image()];
        ids.extend(both.into_iter().flatten().map(str::to_owned));
    }

    /// Refuse the properties the other kind of watermark has.
    pub(super) fn accepts(&self, p: &WatermarkShape, image: bool) -> Result<()> {
        let picture = self.values.image_id.is_some();
        for (key, given) in [
            ("text", p.text.is_some()),
            ("font", p.font.is_some()),
            ("color", p.color.is_some()),
            ("size", p.size.is_some()),
            ("opacity", p.opacity.is_some()),
        ] {
            if picture && given {
                return Err(Error::Watermark(key));
            }
        }
        if image && !picture {
            return Err(Error::Watermark("image"));
        }
        Ok(())
    }

    #[inline(never)]
    pub(super) fn rewrite(
        &self,
        xml: &[u8],
        p: &WatermarkShape,
        image_id: Option<&str>,
        resolve: fn(&str) -> Option<String>,
    ) -> Result<Vec<u8>> {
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
        let rotation = p.rotation.filter(|_| p.rotation != old.rotation);
        let rotation = rotation.map(|n| n.to_string());
        let font = p.font.as_ref().filter(|_| p.font != old.font);
        let font = font.map(|font| format!("\"{font}\""));
        for (in_path, key, next, before) in [
            (false, "rotation", &rotation, &None),
            (false, "width", &p.width, &old.width),
            (false, "height", &p.height, &old.height),
            (true, "font-family", &font, &None),
            (true, "font-size", &p.size, &old.size),
        ] {
            let same = |b: &String, v: &str| b.eq_ignore_ascii_case(v);
            if let Some(value) = next
                && !before.as_ref().is_some_and(|b| same(b, value))
            {
                let style = if in_path { &mut path } else { &mut shape };
                set_style(style, key, value)
            }
        }
        let mut edits = Vec::new();
        self.update_choice(xml, p, image_id, resolve, &mut edits)?;
        let color = p.color.as_deref().filter(|&c| {
            [
                self.shape.attribute(b"fillcolor"),
                self.fill.and_then(|e| e.attribute(b"color")),
                old.color.as_deref(),
            ]
            .into_iter()
            .flatten()
            .any(|v| resolve(v).as_deref() != Some(c))
        });
        tag(
            xml,
            &mut edits,
            self.shape,
            [("style", Some(&shape)), ("fillcolor", color)],
        )?;
        let data = match self.id {
            Some(id) => (id, image_id),
            None => ("string", p.text.as_deref()),
        };
        tag(xml, &mut edits, self.child, [("style", Some(&path)), data])?;
        let opacity = p
            .opacity
            .as_deref()
            .filter(|_| !same_number(&p.opacity, &old.opacity));
        if let Some(fill) = self.fill {
            tag(
                xml,
                &mut edits,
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
        Ok(apply(xml, edits))
    }
}
