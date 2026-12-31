//! The GLB and its raster are write-only. Walking a deck reads just the frame.
use super::{
    Node, picture,
    structure::{bound, error},
};
use crate::{
    Code, Key, Props, Result,
    node::{Value, spec::PropSpec},
    registry::{Access, Alias, Entry, Operation, Table},
    transaction::{LimitKind, SemanticLimits},
    value::{LengthSpec, Scalar, ValueType},
};
use litchi_pptx::{
    media_parts::Resource,
    model3d::{Change, Frame, MODEL_RELATIONSHIP, Source},
};
use std::borrow::Cow;

const fn key(name: &'static str, ty: ValueType, index: usize) -> Entry<usize> {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = !matches!(index, 6 | 7);
    Entry {
        spec,
        access: if index == 9 {
            Access::Add(index)
        } else {
            Access::SetAndAdd(index)
        },
        constraint: super::spec::bounds_constraint(if index == 9 { "width" } else { name }, 1),
        clear: index == 8,
    }
}
pub(crate) static TABLE: Table<usize, 10, 8> = {
    let keys = [
        key("x", ValueType::Length(LengthSpec::POSITION), 0),
        key("y", ValueType::Length(LengthSpec::POSITION), 1),
        key("width", ValueType::Length(LengthSpec::EXTENT), 2),
        key("height", ValueType::Length(LengthSpec::EXTENT), 3),
        key("name", ValueType::Text, 4),
        key("rotation", ValueType::Text, 5),
        key("src", ValueType::Text, 6),
        key("preview", ValueType::Text, 7),
        key("alt", ValueType::Text, 8),
        key("viewportSz", ValueType::Length(LengthSpec::EXTENT), 9),
    ];
    Table::new(
        keys,
        [
            Alias::of(&keys, "left", "x"),
            Alias::of(&keys, "top", "y"),
            Alias::of(&keys, "path", "src"),
            Alias::of(&keys, "rotx", "rotation"),
            Alias::of(&keys, "roty", "rotation"),
            Alias::of(&keys, "rotz", "rotation"),
            Alias::of(&keys, "altText", "alt"),
            Alias::of(&keys, "description", "alt"),
        ],
    )
};
pub(crate) static KEYS: &[PropSpec] = &TABLE.readable();

pub(super) type Values<'a> = (&'a litchi_pptx::shape::zoom::Frame, &'a Frame);
pub(super) fn value<'a>((f, m): Values<'a>, i: usize) -> Option<Value<'a>> {
    Some(match i {
        0..=3 => super::node::length(f.bounds[i]),
        4 => Value::Text(Cow::Borrowed(&f.name)),
        8 => Value::Text(Cow::Borrowed(m.alt.as_deref()?)),
        9 => super::node::length(m.viewport?),
        5 => {
            let [x, y, z] = m.rotation.map(|n| n.map(|n| f64::from(n) / 60_000.0));
            Value::Text(format!("{},{},{}", x?, y?, z?).into())
        },
        _ => return None,
    })
}

fn angles(key: &str, s: &str, rot: &mut [Option<i32>; 3]) -> Result<()> {
    let invalid = || {
        error(
            Code::InvalidValue,
            "use one to three comma-separated angles in degrees",
        )
    };
    let axis = ["rotx", "roty", "rotz"]
        .iter()
        .position(|k| key.eq_ignore_ascii_case(k));
    let mut parts = s.split(',');
    for (i, slot) in rot.iter_mut().enumerate() {
        if axis.is_some_and(|a| i != a) {
            continue;
        }
        if slot.is_some() {
            return Err(error(Code::InvalidArgument, "repeated model rotation axis"));
        }
        let angle = parts
            .next()
            .unwrap_or("0")
            .trim()
            .parse::<f64>()
            .map_err(|_| invalid())?;
        let units = (angle * 60_000.0).round();
        if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&units) {
            return Err(invalid());
        }
        *slot = Some(units as i32);
    }
    if parts.next().is_some() {
        return Err(invalid());
    }
    Ok(())
}

pub(super) fn media_id(data: &[u8], ext: &str) -> String {
    use base64::{Engine, engine::general_purpose::URL_SAFE_NO_PAD};
    use sha2::{Digest, Sha256};
    format!(
        "model-{}.{ext}",
        URL_SAFE_NO_PAD.encode(Sha256::digest(data))
    )
}

fn media(src: &str, model: bool, left: &mut usize) -> Result<Source> {
    if let Some(id) = src.strip_prefix("cid:model-") {
        let (digest, ext) = id
            .split_once('.')
            .ok_or_else(|| error(Code::InvalidValue, "invalid model media reference"))?;
        if digest.len() != 43
            || !digest
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'_' | b'-'))
            || !(if model {
                ext == "glb"
            } else {
                matches!(ext, "png" | "jpeg" | "gif" | "bmp" | "tiff")
            })
        {
            return Err(error(Code::InvalidValue, "invalid model media reference"));
        }
        return Ok(Source::Part(
            litchi_opc::PackURI::new(format!("/ppt/media/model-{id}"))
                .map_err(|_| error(Code::InvalidValue, "invalid media name"))?,
        ));
    }
    if !src.starts_with("data:") && src.contains("://")
        || (src.starts_with("data:")
            && src
                .split_once(',')
                .is_some_and(|(h, _)| !h.ends_with(";base64")))
    {
        return Err(error(
            Code::UnsupportedProperty,
            "use a local file or a base64 data URI",
        ));
    }
    let data = picture::read_source(src, *left)?;
    *left = left.saturating_sub(data.len());
    let (mime, ext) = if model {
        ("model/gltf.binary", "glb")
    } else {
        picture::classify(&data).ok_or_else(|| {
            error(
                Code::InvalidValue,
                "expected a PNG, JPEG, GIF, BMP or TIFF preview",
            )
        })?
    };
    let name = media_id(&data, ext);
    Ok(Source::Embed(Resource::new(
        format!("/ppt/media/{name}"),
        mime,
        data,
    )))
}

pub(super) fn input(props: &Props<'_>, operation: Operation, left: &mut usize) -> Result<Change> {
    let mut c = Change::default();
    let mut seen = 0u16;
    for (k, v) in props.iter() {
        let key = k.as_str();
        let (i, entry) = TABLE.resolve(key).map_err(|e| e.with_property_wire(key))?;
        if i != 5 && seen & (1 << i) != 0 {
            return Err(error(Code::InvalidArgument, "repeated model property")
                .with_property_wire(key.to_owned()));
        }
        seen |= 1 << i;
        entry
            .prepare(operation, v, |i, v| {
                match (i, v) {
                    (0..=3, Some(Scalar::Length(n))) => c.bounds[i] = Some(n.emu()),
                    (4 | 8, Some(Scalar::Text(s))) => {
                        bound(LimitKind::StagedBytes, s.len(), *left)?;
                        *left -= s.len();
                        if !litchi_core::xml::is_xml_text(s) {
                            return Err(error(
                                Code::InvalidValue,
                                "invalid model name or description",
                            ));
                        }
                        if i == 8 {
                            c.alt = Some(Some(s.to_owned()));
                        } else {
                            c.name = Some(s.to_owned());
                        }
                    },
                    (8, None) => c.alt = Some(None),
                    (9, Some(Scalar::Length(n))) => c.viewport = Some(n.emu()),
                    (5, Some(Scalar::Text(s))) => angles(key, s, &mut c.rotation)?,
                    (6, Some(Scalar::Text(s))) => c.src = Some(media(s, true, left)?),
                    (7, Some(Scalar::Text(s))) => c.preview = Some(media(s, false, left)?),
                    _ => unreachable!("model property type"),
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(key.to_owned()))?;
    }
    Ok(c)
}

pub(super) fn addition(props: &Props<'_>, left: &mut usize, (w, h): (i64, i64)) -> Result<Change> {
    let mut c = input(props, Operation::Add, left)?;
    if c.src.is_none() {
        return Err(
            error(Code::MissingProperty, "a model requires a GLB source").with_property_wire("src"),
        );
    }
    if c.preview.is_none() {
        let data = litchi_ooxml_common::embedded::PLACEHOLDER;
        c.preview = Some(Source::Embed(Resource::new(
            format!("/ppt/media/{}", media_id(data, "png")),
            "image/png",
            data.to_vec(),
        )));
    }
    let width = *c.bounds[2].get_or_insert(3_600_000);
    let height = *c.bounds[3].get_or_insert(3_600_000);
    c.bounds[0].get_or_insert((w - width) / 2);
    c.bounds[1].get_or_insert((h - height) / 2);
    Ok(c)
}

// Model assets and their previews use content IDs. Picture references use
// slide paths, even if the same PNG is shared by a picture and a model.
#[derive(Default)]
pub(crate) struct Resources {
    fit_index: std::collections::HashMap<String, usize>,
    model_fits: Vec<litchi_pptx::model3d::Fit>,
    parts: std::collections::HashMap<String, String>,
    sources: std::collections::HashMap<String, String>,
    bytes: usize,
}

impl Resources {
    fn source(
        &mut self,
        node: &Node<'_>,
        part: &litchi_opc::PackURI,
        model: bool,
    ) -> Option<String> {
        use std::collections::hash_map::Entry;
        let slot = match self.parts.entry(part.as_str().to_owned()) {
            Entry::Occupied(entry) => {
                let reference = entry.get();
                return (!reference.is_empty() && model == reference.ends_with(".glb"))
                    .then(|| reference.clone());
            },
            Entry::Vacant(entry) => entry.insert(String::new()),
        };
        let limits = SemanticLimits::default();
        let parts = node.picture_parts()?;
        let data = parts.image(part, limits.max_staged_bytes())?;
        let bytes = data.bytes();
        let (mime, ext) = if model {
            ("model/gltf.binary", "glb")
        } else {
            picture::classify(bytes)?
        };
        let hash = media_id(bytes, ext);
        // Keep the payload pending until both resources of the frame are
        // known to be usable. No later frame can refer to a skipped one.
        if !self.sources.contains_key(&hash) {
            if bytes.len() + self.bytes > limits.max_snapshot_bytes() / 4 {
                return None;
            }
            if model {
                let fit = litchi_pptx::model3d::Fit::read(bytes).ok()?;
                self.fit_index.insert(hash.clone(), self.model_fits.len());
                self.model_fits.push(fit);
            }
            self.bytes += bytes.len();
            self.sources.insert(
                hash.clone(),
                crate::format::picture_source::dump::encode(bytes, mime),
            );
        }
        slot.clone_from(&hash);
        Some(hash)
    }

    fn fits(&self, asset: &str, preview: &str, name: usize) -> bool {
        // The two payloads in one command share its staging allowance.
        let cost = |id: &str| self.sources.get(id).map_or(0, |s| s.len() * 3 / 4);
        cost(asset) + cost(preview) + name + 512 <= SemanticLimits::default().max_staged_bytes()
    }

    fn publish(&mut self, id: String) -> String {
        let reference = format!("cid:{id}");
        if let Some(src) = self.sources.get_mut(&id)
            && !src.is_empty()
        {
            return std::mem::take(src);
        }
        reference
    }
}

impl Node<'_> {
    pub(crate) fn replay_model(
        &self,
        pictures: &mut Resources,
        scene_loss: &mut bool,
    ) -> Option<Props<'static>> {
        let pair = self.shape()?.model3d()?;
        let (_, m) = pair;
        if m.ambiguous || pair.0.name.len() > litchi_pptx::opened::Limits::DEFAULT.max_text_bytes()
        {
            return None;
        }
        let mut props = Props::new();
        for (i, key) in KEYS.iter().take(6).enumerate() {
            props.push(Key::wire(key.name), value(pair, i)?.to_string());
        }
        // A PowerPoint-authored viewport need not match the short side.
        if let Some(size) = m.viewport
            && size != pair.0.bounds[2].min(pair.0.bounds[3])
        {
            props.push(
                Key::wire("viewportSz"),
                super::node::length(size).to_string(),
            );
        }
        let mut text = pair.0.name.len();
        if let Some(alt) = m.alt.as_deref() {
            if alt.len() > litchi_pptx::opened::Limits::DEFAULT.max_text_bytes() {
                return None;
            }
            text += alt.len();
            props.push(Key::wire("alt"), alt.to_owned());
        }
        input(
            &props,
            Operation::Add,
            &mut SemanticLimits::default().max_staged_bytes(),
        )
        .ok()?;
        let rels = self.file().slide_relationships(self.slide()?)?;
        let part = |id: &str, model: bool| {
            use litchi_opc::constants::relationship_type::{IMAGE, STRICT_IMAGE};
            let rel = rels.get(id)?;
            let expected = if model {
                rel.reltype() == MODEL_RELATIONSHIP
            } else {
                matches!(rel.reltype(), IMAGE | STRICT_IMAGE)
            };
            if rel.is_external() || !expected {
                return None;
            }
            rel.target_partname().ok()
        };
        let asset = part(m.asset.as_ref()?, true)?;
        let preview = part(m.preview.as_ref()?, false)?;
        let image = pictures.source(self, &preview, false)?;
        if m.preview != m.fallback
            && pictures.source(self, &part(m.fallback.as_ref()?, false)?, false)? != image
        {
            return None;
        }
        let src = pictures.source(self, &asset, true)?;
        if !pictures.fits(&src, &image, text) {
            return None;
        }
        *scene_loss |= !self
            .shape()?
            .model3d_scene_matches(pictures.model_fits[*pictures.fit_index.get(&src)?]);
        props.push(Key::wire("src"), pictures.publish(src));
        props.push(Key::wire("preview"), pictures.publish(image));
        Some(props)
    }
}
