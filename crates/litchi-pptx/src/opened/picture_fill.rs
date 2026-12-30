//! Picture fill of a shape or table cell.
use super::shape_style::unsupported;
use super::{ChildChange, Result, child, drawing_children, element_attribute, qualified, root};
use litchi_ooxml_common::relationships;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::name::{Namespace, NamespaceResolver, QName, ResolveResult};
use std::sync::Arc;

/// Distances from the left, top, right and bottom edge in thousandths of a
/// percent. A negative distance lies outside the edge.
pub type RelativeRect = [i32; 4];

/// A change to which picture fills a shape or cell.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum FillImage {
    /// Keep the current picture. The target must have one.
    Keep,
    /// Remove the picture fill. Another fill stays.
    Remove,
    /// Fill with this encoded image, stretched over the target.
    Set(Arc<[u8]>),
}

/// Changes to a picture fill. An absent field leaves the property alone, an
/// inner `None` removes it.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct PictureFill {
    /// The picture.
    pub image: Option<FillImage>,
    /// The rectangle of the target the picture is stretched over
    /// (`a:stretch/a:fillRect`).
    pub fill_rect: Option<Option<RelativeRect>>,
    /// The part of the picture that is shown (`a:srcRect`).
    pub source_rect: Option<Option<RelativeRect>>,
    /// The relationship of the edited part to the image, once it is embedded.
    pub(super) relationship: Option<String>,
    pub(super) preview: Option<String>,
}

impl PictureFill {
    /// Read the rectangles of the `a:blipFill` element `xml`. One without
    /// sides is absent.
    #[must_use]
    pub fn read(xml: &[u8]) -> Self {
        let mut fill = Self {
            image: Some(FillImage::Keep),
            ..Self::default()
        };
        let find = |xml: &[u8], name: &[u8]| {
            let kids = super::children(xml, &root(xml).ok()?).ok()?;
            Some(xml[child(xml, &kids, name)?.span.clone()].to_vec())
        };
        let sides = |xml: Vec<u8>| {
            let stated = [&b"l"[..], b"t", b"r", b"b"]
                .into_iter()
                .any(|key| matches!(element_attribute(&xml, key), Ok(Some(_))));
            stated.then(|| read_rect(&xml)).flatten()
        };
        fill.source_rect = find(xml, b"srcRect").map(sides);
        fill.fill_rect = find(xml, b"stretch")
            .and_then(|stretch| find(&stretch, b"fillRect"))
            .map(sides);
        fill
    }
}

/// Whether every extension in `fill` holds a setting of the picture itself:
/// its resolution, artistic effects or SVG original.
fn office_extensions(fill: &[u8]) -> bool {
    memchr::memmem::find_iter(fill, b"uri=").all(|at| {
        [
            b"{28A0092B-C50C-407E-A947-70E740481C1C}",
            b"{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}",
            b"{96DAC541-7B7A-43D3-8B79-37D633B846F1}",
        ]
        .iter()
        .any(|uri| fill[at + 5..].starts_with(*uri))
    })
}

fn is_fill(name: &[u8]) -> bool {
    matches!(
        name,
        b"noFill" | b"solidFill" | b"gradFill" | b"blipFill" | b"pattFill" | b"grpFill"
    )
}

/// Read the sides of a relative rectangle; an absent side is zero.
fn read_rect(xml: &[u8]) -> Option<RelativeRect> {
    let mut rect = [0; 4];
    for (side, key) in rect.iter_mut().zip([b"l", b"t", b"r", b"b"]) {
        if let Some(text) = element_attribute(xml, key).ok()? {
            *side = litchi_drawingml::lexical::percentage(&text).ok()?;
        }
    }
    Some(rect)
}

fn rect_xml(prefix: &[u8], name: &str, rect: Option<RelativeRect>, strict: bool) -> Vec<u8> {
    let mut xml = [b"<", qualified(prefix, name).as_slice()].concat();
    for (side, key) in rect
        .unwrap_or_default()
        .into_iter()
        .zip(["l", "t", "r", "b"])
    {
        if side != 0 {
            let value = if strict {
                format!("{}%", f64::from(side) / 1000.)
            } else {
                side.to_string()
            };
            xml.extend_from_slice(format!(r#" {key}="{value}""#).as_bytes());
        }
    }
    xml.extend_from_slice(b"/>");
    xml
}

/// The relationship the `a:blip` element `xml` embeds.
fn embedded(xml: &[u8], scope: &NamespaceResolver) -> Result<Option<String>> {
    let node = root(xml)?;
    let tag = super::guard::tag(xml, &node)?;
    let mut scope = scope.clone();
    scope
        .push(&tag)
        .map_err(|error| crate::Error::Xml(error.to_string()))?;
    for attribute in tag.checked_attributes() {
        let attribute = attribute.map_err(|error| crate::Error::Xml(error.to_string()))?;
        if attribute.key.local_name().as_ref() == b"embed"
            && is_relationships(&scope.resolve_attribute(attribute.key).0)
        {
            return Ok(Some(String::from_utf8_lossy(&attribute.value).into_owned()));
        }
    }
    Ok(None)
}

fn is_relationships(namespace: &ResolveResult<'_>) -> bool {
    matches!(
        namespace,
        ResolveResult::Bound(Namespace(uri))
            if *uri == relationships::TRANSITIONAL_NAMESPACE
                || *uri == relationships::STRICT_NAMESPACE
    )
}

impl PictureFill {
    /// Rewrite the picture fill of the properties `owner` (`p:spPr` or
    /// `a:tcPr`), whose children `rank` orders. `prefix` is the DrawingML
    /// prefix of a new fill, which `bind` declares where it is unknown.
    pub(super) fn apply(
        &self,
        owner: &[u8],
        (prefix, rank): (&[u8], fn(&[u8]) -> u8),
        bind: &dyn Fn(Vec<u8>) -> Result<Vec<u8>>,
        scope: &NamespaceResolver,
        strict: bool,
    ) -> Result<Vec<u8>> {
        let node = root(owner)?;
        let kids = drawing_children(owner, &node, Some(scope))?;
        let inner = super::element_scope(owner, &node, scope)?;
        let old = kids.iter().find(|kid| is_fill(kid.local(owner)));
        let picture = old.filter(|kid| kid.local(owner) == b"blipFill" && !kid.empty);
        let current = picture.map(|kid| &owner[kid.span.clone()]);
        let next = match self.image {
            Some(FillImage::Remove) => None,
            Some(FillImage::Set(_)) => {
                let Some(id) = self.relationship.as_deref() else {
                    return Err(unsupported(
                        "image",
                        "this edit cannot add an image to the package",
                    ));
                };
                match current {
                    Some(fill) if memchr::memmem::find(fill, b"svgBlip").is_some() => {
                        let root = root(fill)?;
                        let kids = drawing_children(fill, &root, Some(&inner))?;
                        let at = child(fill, &kids, b"blip")
                            .ok_or_else(|| {
                                unsupported("image", "the fill has no picture to replace")
                            })?
                            .span
                            .start;
                        let scope = super::element_scope(fill, &root, &inner)?;
                        let blip =
                            litchi_ooxml_common::picture::Blip::scoped(fill, 0, at, Some(&scope))
                                .ok_or_else(|| {
                                unsupported(
                                    "image",
                                    "cannot identify the SVG picture, remove the image fill first",
                                )
                            })?;
                        let raster = self.preview.as_deref().unwrap_or(id);
                        let vector = self.preview.as_ref().map(|_| id);
                        let replaced = blip.replace(fill, raster, vector, strict);
                        Some(self.place(&replaced, &inner, strict)?)
                    },
                    Some(fill)
                        if self.preview.is_none()
                            && picture_relationship(fill, &inner)?.as_deref() == Some(id) =>
                    {
                        Some(self.place(fill, &inner, strict)?)
                    },
                    _ => Some(bind(self.new_fill(id, prefix, &inner, strict))?),
                }
            },
            Some(FillImage::Keep) | None => match current {
                Some(fill) => Some(self.place(fill, &inner, strict)?),
                None if self.image.is_some() => {
                    return Err(unsupported(
                        "image",
                        "the target has no picture fill; give an image file or data URI",
                    ));
                },
                None => {
                    let assigned = |rect: Option<Option<RelativeRect>>| {
                        rect.is_some_and(|rect| rect.is_some())
                    };
                    for (key, rect) in [("fillRect", self.fill_rect), ("srcRect", self.source_rect)]
                    {
                        if assigned(rect) {
                            return Err(unsupported(key, "the target has no picture fill"));
                        }
                    }
                    return Ok(owner.to_vec());
                },
            },
        };
        if next.is_none() && picture.is_none() || next.as_deref() == current && current.is_some() {
            return Ok(owner.to_vec());
        }
        let change = [ChildChange {
            rank: rank(b"blipFill"),
            bytes: next.clone(),
        }];
        match super::rewrite_scoped_properties(owner, &[], &change, rank, Some(scope)) {
            // The request replaces the picture with all of its settings, also
            // those that Office keeps in extensions. Other extensions stay.
            Err(_)
                if current.is_some_and(office_extensions)
                    && kids.iter().filter(|kid| is_fill(kid.local(owner))).count() == 1 =>
            {
                let span = picture.map(|kid| kid.span.clone()).unwrap_or_default();
                if next.is_none() && span == (node.open_end..node.close_start) {
                    let start = &owner[..node.open_end - 1];
                    return Ok([start, b"/>"].concat());
                }
                Ok([
                    &owner[..span.start],
                    &next.unwrap_or_default(),
                    &owner[span.end..],
                ]
                .concat())
            },
            result => result,
        }
    }

    fn new_fill(
        &self,
        id: &str,
        prefix: &[u8],
        scope: &NamespaceResolver,
        strict: bool,
    ) -> Vec<u8> {
        let name = |local| qualified(prefix, local);
        let mut xml = [b"<", name("blipFill").as_slice(), b"><", &name("blip")].concat();
        if !is_relationships(&scope.resolve_attribute(QName(b"r:embed")).0) {
            let uri = if strict {
                relationships::STRICT_NAMESPACE
            } else {
                relationships::TRANSITIONAL_NAMESPACE
            };
            xml.extend_from_slice(b" xmlns:r=\"");
            xml.extend_from_slice(uri);
            xml.push(b'"');
        }
        xml.extend_from_slice(b" r:embed=\"");
        let raster = self.preview.as_deref().unwrap_or(id);
        xml.extend_from_slice(litchi_drawingml::lexical::escape_attribute(raster).as_bytes());
        if self.preview.is_some() {
            xml.extend_from_slice(b"\">");
            xml.extend_from_slice(litchi_ooxml_common::picture::bound_list(id, strict).as_bytes());
            xml.extend_from_slice(b"</");
            xml.extend(name("blip"));
            xml.push(b'>');
        } else {
            xml.extend_from_slice(b"\"/>");
        }
        if let Some(rect) = self.source_rect.flatten() {
            xml.extend(rect_xml(prefix, "srcRect", Some(rect), strict));
        }
        xml.push(b'<');
        xml.extend(name("stretch"));
        xml.push(b'>');
        xml.extend(rect_xml(
            prefix,
            "fillRect",
            self.fill_rect.flatten(),
            strict,
        ));
        for local in ["stretch", "blipFill"] {
            xml.extend_from_slice(b"</");
            xml.extend(name(local));
            xml.push(b'>');
        }
        xml
    }

    /// Change the rectangles of an existing picture fill.
    fn place(&self, fill: &[u8], scope: &NamespaceResolver, strict: bool) -> Result<Vec<u8>> {
        let node = root(fill)?;
        let prefix = node.prefix(fill);
        let kids = drawing_children(fill, &node, Some(scope))?;
        let find = |name| child(fill, &kids, name).map(|kid| kid.span.clone());
        // Edits in descending order keep the earlier spans valid.
        let mut fill_xml = fill.to_vec();
        if let Some(rect) = self.fill_rect {
            if find(b"tile").is_some() {
                return Err(unsupported(
                    "fillRect",
                    "a tiled picture has no fill rectangle",
                ));
            }
            let new = rect_xml(prefix, "fillRect", rect, strict);
            if let Some(span) = find(b"stretch") {
                let stretch = &fill[span.clone()];
                let inner = root(stretch)?;
                let kids = drawing_children(stretch, &inner, Some(scope))?;
                let old = child(stretch, &kids, b"fillRect").map(|kid| kid.span.clone());
                let same = old
                    .as_ref()
                    .map_or(Some([0; 4]), |old| read_rect(&stretch[old.clone()]))
                    == Some(rect.unwrap_or_default());
                if !same {
                    let old = old.map(|old| span.start + old.start..span.start + old.end);
                    match old {
                        Some(old) => fill_xml.splice(old, new),
                        None => {
                            let name = qualified(prefix, "stretch");
                            let whole =
                                [b"<", name.as_slice(), b">", &new, b"</", &name, b">"].concat();
                            fill_xml.splice(span, whole)
                        },
                    };
                }
            } else if rect.is_some() {
                let name = qualified(prefix, "stretch");
                let whole = [b"<", name.as_slice(), b">", &new, b"</", &name, b">"].concat();
                fill_xml.splice(node.close_start..node.close_start, whole);
            }
        }
        if let Some(rect) = self.source_rect {
            let rect = rect.filter(|rect| *rect != [0; 4]);
            let old = find(b"srcRect");
            let same = match &old {
                Some(old) => read_rect(&fill[old.clone()]) == Some(rect.unwrap_or_default()),
                None => rect.is_none(),
            };
            if !same {
                let new = rect.map_or_else(Vec::new, |rect| {
                    rect_xml(prefix, "srcRect", Some(rect), strict)
                });
                let at = match old {
                    Some(old) => old,
                    None => {
                        let end = find(b"blip").map_or(node.open_end, |blip| blip.end);
                        end..end
                    },
                };
                fill_xml.splice(at, new);
            }
        }
        Ok(fill_xml)
    }
}

fn picture_relationship(fill: &[u8], scope: &NamespaceResolver) -> Result<Option<String>> {
    let node = root(fill)?;
    let kids = drawing_children(fill, &node, Some(scope))?;
    let scope = super::element_scope(fill, &node, scope)?;
    child(fill, &kids, b"blip")
        .map(|blip| embedded(&fill[blip.span.clone()], &scope))
        .transpose()
        .map(Option::flatten)
}
