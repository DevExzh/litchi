//! Bevels, extrusion, surface material and light rig of a shape.
//!
//! The bevels, the depth and the material are stored in `a:sp3d`, the light
//! rig in `a:scene3d`. An assignment changes one without creating the other.
use super::drawing_format::empty;
use super::shape_style::unsupported;
use super::{
    ChildChange, DrawingSibling, NamespaceResolver, Node, Result, child, children,
    drawing_children, element_attribute, invalid_property_value, rewrite_scoped_properties, root,
    sppr_rank,
};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use std::ops::Range;

/// `ST_BevelPresetType`.
static BEVELS: &str = "circle relaxedInset slope cross angle softRound convex coolSlant divot \
                       riblet hardEdge artDeco";
/// `ST_PresetMaterialType`.
static MATERIALS: &str = "legacyMatte legacyPlastic legacyMetal legacyWireframe matte plastic \
                          metal warmMatte translucentPowder powder dkEdge softEdge clear flat \
                          softmetal";
/// `ST_LightRigType`.
static LIGHTS: &str = "legacyFlat1 legacyFlat2 legacyFlat3 legacyFlat4 legacyNormal1 \
                       legacyNormal2 legacyNormal3 legacyNormal4 legacyHarsh1 legacyHarsh2 \
                       legacyHarsh3 legacyHarsh4 threePt balanced soft harsh flood contrasting \
                       morning sunrise sunset chilly freezing flat twoPt glow brightRoom";
/// The bevel width and height that markup leaves out, 6 points.
const BEVEL_SIZE: u32 = 76_200;

fn token(list: &'static str, text: &str) -> Option<&'static str> {
    list.split_ascii_whitespace()
        .find(|token| token.eq_ignore_ascii_case(text))
}

/// The surface material `text` names, in any case.
#[must_use]
pub fn material(text: &str) -> Option<&'static str> {
    token(MATERIALS, text)
}

/// The light rig `text` names, in any case.
#[must_use]
pub fn light_rig(text: &str) -> Option<&'static str> {
    token(LIGHTS, text)
}

/// A beveled edge.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Bevel {
    preset: &'static str,
    width: u32,
    height: u32,
}

impl Bevel {
    /// A bevel of the preset `name`, in any case, with sizes in EMU.
    #[must_use]
    pub fn new(name: &str, width: u32, height: u32) -> Option<Self> {
        Some(Self {
            preset: token(BEVELS, name)?,
            width,
            height,
        })
    }

    /// The preset name.
    #[must_use]
    pub const fn preset(&self) -> &'static str {
        self.preset
    }

    /// The width in EMU.
    #[must_use]
    pub const fn width(&self) -> u32 {
        self.width
    }

    /// The height in EMU.
    #[must_use]
    pub const fn height(&self) -> u32 {
        self.height
    }

    fn read(xml: &[u8]) -> Option<Self> {
        let size = |key| match element_attribute(xml, key).ok()? {
            Some(text) => text.trim().parse().ok(),
            None => Some(BEVEL_SIZE),
        };
        let preset = element_attribute(xml, b"prst").ok()?;
        Self::new(
            preset.as_deref().unwrap_or("circle"),
            size(b"w")?,
            size(b"h")?,
        )
    }

    /// Read the start tag of an `a:bevel`, `a:bevelT` or `a:bevelB`.
    pub(crate) fn from_tag(tag: &quick_xml::events::BytesStart<'_>) -> Option<Self> {
        let xml = [b"<", tag.as_ref(), b"/>"].concat();
        Self::read(&xml)
    }

    /// Write the element as Office does, without the default values.
    pub(super) fn xml(&self, prefix: &[u8], name: &str) -> Vec<u8> {
        let mut xml = empty(prefix, name);
        xml.truncate(xml.len() - 2);
        for (key, value) in [("w", self.width), ("h", self.height)] {
            if value != BEVEL_SIZE {
                xml.extend_from_slice(format!(r#" {key}="{value}""#).as_bytes());
            }
        }
        if self.preset != "circle" {
            xml.extend_from_slice(format!(r#" prst="{}""#, self.preset).as_bytes());
        }
        xml.extend_from_slice(b"/>");
        xml
    }

    /// The replacement of the bevel `old`, whose spelling stays when it
    /// already has this value.
    pub(super) fn replace(
        value: Option<Self>,
        old: Option<&[u8]>,
        new: (&[u8], &str),
    ) -> Option<Vec<u8>> {
        let value = value?;
        Some(match old {
            Some(old) if Self::read(old) == Some(value) => old.to_vec(),
            _ => value.xml(new.0, new.1),
        })
    }
}

/// Direct 3-D assignments. An absent field leaves the property alone, an
/// inner `None` removes it.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct ThreeD {
    /// Bevel of the front edge.
    pub bevel: Option<Option<Bevel>>,
    /// Bevel of the back edge.
    pub bevel_bottom: Option<Option<Bevel>>,
    /// Extrusion height in EMU.
    pub depth: Option<Option<u32>>,
    /// Surface material, see [`material`].
    pub material: Option<Option<&'static str>>,
    /// Light rig of the scene, see [`light_rig`].
    pub lighting: Option<Option<&'static str>>,
}

fn format_rank(name: &[u8]) -> u8 {
    match name {
        b"bevelT" => 0,
        b"bevelB" => 1,
        b"extrusionClr" => 2,
        b"contourClr" => 3,
        _ => 4,
    }
}

fn scene_rank(name: &[u8]) -> u8 {
    match name {
        b"camera" => 0,
        b"lightRig" => 1,
        b"backdrop" => 2,
        _ => 3,
    }
}

/// The attributes other than namespace declarations.
fn attribute_count(xml: &[u8], node: &Node) -> Result<usize> {
    Ok(super::guard::tag(xml, node)?
        .checked_attributes()
        .filter(|attribute| {
            attribute
                .as_ref()
                .map_or(true, |a| a.key.as_namespace_binding().is_none())
        })
        .count())
}

fn bare(xml: &[u8], node: &Node, attributes: &[(&[u8], &str)]) -> Result<bool> {
    let element = &xml[node.span.clone()];
    let count = attribute_count(xml, node)?;
    let mut matching = 0;
    for (key, value) in attributes {
        matching += usize::from(element_attribute(element, key)?.as_deref() == Some(value));
    }
    Ok(count == attributes.len() && matching == count && children(xml, node)?.is_empty())
}

impl ThreeD {
    /// Record the direct values of an `a:sp3d` or `a:scene3d` element.
    /// Returns whether they describe the whole element.
    pub fn read(&mut self, xml: &[u8]) -> bool {
        self.read_element(xml).unwrap_or(false)
    }

    fn read_element(&mut self, xml: &[u8]) -> Result<bool> {
        let node = root(xml)?;
        let kids = children(xml, &node)?;
        let known = attribute_count(xml, &node)?;
        if node.local(xml) == b"scene3d" {
            let mut whole = known == 0 && kids.len() == 2;
            if let Some(light) = child(xml, &kids, b"lightRig") {
                let rig = element_attribute(&xml[light.span.clone()], b"rig")?;
                let rig = rig.as_deref().and_then(light_rig);
                self.lighting = rig.map(Some);
                whole &= rig.is_some_and(|rig| {
                    bare(xml, light, &[(b"rig", rig), (b"dir", "t")]).unwrap_or(false)
                });
            }
            return Ok(whole && plain_camera(xml, &kids)?);
        }
        let mut read = 0;
        let mut whole = true;
        if let Some(depth) = element_attribute(xml, b"extrusionH")? {
            read += 1;
            match depth.trim().parse() {
                Ok(0) => {},
                Ok(depth) => self.depth = Some(Some(depth)),
                Err(_) => whole = false,
            }
        }
        if let Some(name) = element_attribute(xml, b"prstMaterial")? {
            read += 1;
            self.material = material(&name).map(Some);
            whole &= self.material.is_some();
        }
        for (name, slot) in [
            (b"bevelT", &mut self.bevel),
            (b"bevelB", &mut self.bevel_bottom),
        ] {
            if let Some(node) = child(xml, &kids, name) {
                *slot = Bevel::read(&xml[node.span.clone()]).map(Some);
                whole &= slot.is_some();
            }
        }
        Ok(whole && read == known && kids.iter().all(|kid| format_rank(kid.local(xml)) < 2))
    }

    fn has_format(&self) -> bool {
        self.bevel.is_some()
            || self.bevel_bottom.is_some()
            || self.depth.is_some()
            || self.material.is_some()
    }

    /// Rewrite the shape properties `xml`.
    pub(super) fn apply(
        &self,
        xml: Vec<u8>,
        inherited: &NamespaceResolver,
        strict: bool,
    ) -> Result<Vec<u8>> {
        if *self == Self::default() {
            return Ok(xml);
        }
        let parent = root(&xml)?;
        let kids = drawing_children(&xml, &parent, Some(inherited))?;
        let scope = super::element_scope(&xml, &parent, inherited)?;
        let sibling = DrawingSibling::new(&xml, kids.first(), strict);
        let mut changes = Vec::new();
        if let Some(light) = self.lighting
            && let Some(bytes) = scene(&xml, &kids, light, &sibling, &scope)?
        {
            changes.push(bytes);
        }
        if self.has_format()
            && let Some(bytes) = self.format(&xml, &kids, &sibling, &scope)?
        {
            changes.push(bytes);
        }
        if changes.is_empty() {
            return Ok(xml);
        }
        rewrite_scoped_properties(&xml, &[], &changes, sppr_rank, Some(inherited))
    }

    fn format(
        &self,
        xml: &[u8],
        kids: &[Node],
        sibling: &DrawingSibling<'_>,
        scope: &NamespaceResolver,
    ) -> Result<Option<ChildChange>> {
        let node = child(xml, kids, b"sp3d");
        let fresh;
        let old = match node {
            Some(node) => &xml[node.span.clone()],
            None => {
                fresh = sibling.bind(empty(sibling.prefix, "sp3d"))?;
                &fresh
            },
        };
        let element = root(old)?;
        let prefix = element.prefix(old);
        let parts = drawing_children(old, &element, Some(scope))?;
        let mut current = Self::default();
        current.read(old);
        let part = |name: &str| {
            child(old, &parts, name.as_bytes()).map(|node: &Node| &old[Range::clone(&node.span)])
        };
        let mut changes = Vec::new();
        for (rank, name, value) in [(0, "bevelT", self.bevel), (1, "bevelB", self.bevel_bottom)] {
            if let Some(value) = value {
                changes.push(ChildChange {
                    rank,
                    bytes: Bevel::replace(value, part(name), (prefix, name)),
                });
            }
        }
        let depth = self.depth.map(|value| value.map(|n| n.to_string()));
        let mut attributes: Vec<(&[u8], Option<&[u8]>)> = Vec::new();
        if let Some(value) = &depth
            && self.depth != Some(current.depth.flatten())
        {
            attributes.push((b"extrusionH", value.as_deref().map(str::as_bytes)));
        }
        if let Some(value) = self.material
            && (value.is_none() || self.material != current.material)
        {
            attributes.push((b"prstMaterial", value.map(str::as_bytes)));
        }
        let bytes =
            rewrite_scoped_properties(old, &attributes, &changes, format_rank, Some(scope))?;
        if bytes == old {
            return Ok(None);
        }
        // An element the edit emptied goes, so the shape is as before.
        let gone = {
            let node = root(&bytes)?;
            node.empty && attribute_count(&bytes, &node)? == 0
        };
        Ok(Some(ChildChange {
            rank: sppr_rank(b"sp3d"),
            bytes: (!gone).then_some(bytes),
        }))
    }
}

fn plain_camera(xml: &[u8], kids: &[Node]) -> Result<bool> {
    child(xml, kids, b"camera").map_or(Ok(false), |camera| {
        bare(xml, camera, &[(b"prst", "orthographicFront")])
    })
}

fn scene(
    xml: &[u8],
    kids: &[Node],
    light: Option<&'static str>,
    sibling: &DrawingSibling<'_>,
    scope: &NamespaceResolver,
) -> Result<Option<ChildChange>> {
    let rank = sppr_rank(b"scene3d");
    let Some(node) = child(xml, kids, b"scene3d") else {
        return light
            .map(|rig| {
                let a = super::qualified(sibling.prefix, "");
                let a = std::str::from_utf8(&a)
                    .map_err(|_| invalid_property_value("the namespace prefix is not UTF-8"))?;
                let bytes = format!(
                    r#"<{a}scene3d><{a}camera prst="orthographicFront"/><{a}lightRig rig="{rig}" dir="t"/></{a}scene3d>"#
                );
                Ok(ChildChange {
                    rank,
                    bytes: Some(sibling.bind(bytes.into_bytes())?),
                })
            })
            .transpose();
    };
    let old = &xml[node.span.clone()];
    let element = root(old)?;
    let parts = drawing_children(old, &element, Some(scope))?;
    let lamp = child(old, &parts, b"lightRig");
    let Some(rig) = light else {
        if lamp.is_none() {
            return Ok(None);
        }
        // The light rig is a required part of a scene.
        if parts.len() != 2 || !plain_camera(old, &parts)? {
            return Err(unsupported(
                "lighting",
                "the camera of the scene needs a light rig",
            ));
        }
        return Ok(Some(ChildChange { rank, bytes: None }));
    };
    let inner = super::element_scope(old, &element, scope)?;
    let bytes = match lamp {
        Some(lamp) => {
            let lamp = &old[lamp.span.clone()];
            rewrite_scoped_properties(
                lamp,
                &[(b"rig", Some(rig.as_bytes()))],
                &[],
                scene_rank,
                Some(&inner),
            )?
        },
        None => {
            let mut bytes = empty(element.prefix(old), "lightRig");
            bytes.truncate(bytes.len() - 2);
            bytes.extend_from_slice(format!(r#" rig="{rig}" dir="t"/>"#).as_bytes());
            bytes
        },
    };
    let bytes = rewrite_scoped_properties(
        old,
        &[],
        &[ChildChange {
            rank: 1,
            bytes: Some(bytes),
        }],
        scene_rank,
        Some(scope),
    )?;
    Ok(Some(ChildChange {
        rank,
        bytes: Some(bytes),
    }))
}
