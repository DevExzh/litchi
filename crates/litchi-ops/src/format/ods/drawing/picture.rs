//! Spreadsheet pictures expose crop percentages. ODF clips the original
//! image in physical units, independently of the displayed frame size.
use super::{A, Arg, Format, PictureKey, invalid};
use crate::{
    Code, Error, Result,
    format::{odf_picture, odf_units::odf_length, ods::Ods},
    value::Length,
};
use litchi_ods::advanced::sheet_features::Drawing;
use std::sync::{Arc, OnceLock};
#[derive(Default)]
struct Clipped {
    size: OnceLock<Option<[i64; 2]>>,
    edges: OnceLock<Option<[f64; 4]>>,
}

const EMU: f64 = 360_000.;

#[derive(Default)]
pub(crate) struct Image {
    pub size: Option<i64>,
    pub rotation: Option<f64>,
    extent: Option<Arc<Clipped>>,
}

pub(in crate::format::ods) fn extent(bytes: &[u8]) -> Option<[i64; 2]> {
    Some(odf_picture::natural(
        bytes,
        litchi_imgconv::frame::dimensions(bytes)?,
    ))
}

/// Repeated pictures normally refer to the same package member.
#[derive(Default)]
pub(in crate::format::ods) struct Source {
    path: String,
    clip: String,
    size: Option<i64>,
    extent: Option<Arc<Clipped>>,
}

impl Image {
    pub(in crate::format::ods) fn read(
        file: &Ods,
        drawing: &mut Drawing,
        format: &Format,
        source: &mut Source,
    ) -> Self {
        let mut image = Self::default();
        let get = |a| format.iter().find(|p| p.0 == a).map(|p| p.1.as_str());
        if let Some(raw) = get(A::Transform)
            && let Some(turn) = odf_picture::read_transform(
                drawing.frame.map(|v| v.unwrap_or_default() * EMU),
                Some(raw),
            )
        {
            for i in 0..2 {
                drawing.frame[i] = Some(odf_picture::settle(turn.bounds[i]) as f64 / EMU);
            }
            image.rotation = Some(turn.angle);
        }
        let Some(path) = drawing.image.as_deref() else {
            return image;
        };
        if source.path != path {
            path.clone_into(&mut source.path);
            source.size = super::picture_size(file, path);
            source.extent = None;
        }
        image.size = source.size;
        if let Some(clip) = get(A::Clip) {
            if source.clip != clip {
                clip.clone_into(&mut source.clip);
                source.extent = None;
            }
            image.extent = Some(Arc::clone(
                source.extent.get_or_insert_with(Default::default),
            ));
        }
        image
    }

    #[inline(never)]
    pub(in crate::format::ods) fn crop(
        &self,
        file: &Ods,
        drawing: &Drawing,
        attrs: &Format,
    ) -> Option<[f64; 4]> {
        let cache = self.extent.as_ref()?;
        *cache.edges.get_or_init(|| {
            let raw = &attrs.iter().find(|p| p.0 == A::Clip)?.1;
            let edges = odf_picture::rectangle(raw)?;
            let size = (*cache.size.get_or_init(|| source_extent(file, drawing)))?;
            let mut crop = [0.; 4];
            for (i, edge) in edges.iter().enumerate() {
                if *edge != "auto" {
                    let emu = odf_picture::emu(edge)?;
                    crop[i] = (emu * 100_000. / size[i % 2] as f64).round() / 1000.;
                }
            }
            Some(crop)
        })
    }
}

fn source_extent(file: &Ods, drawing: &Drawing) -> Option<[i64; 2]> {
    use crate::format::ods::OdsOwner;
    let path = drawing.image.as_deref()?;
    let size = usize::try_from(super::picture_size(file, path)?).ok()?;
    let mut header = vec![0; size.min(96 * 1024)];
    loop {
        let data = match file.owner() {
            OdsOwner::Eager { package, .. } => package.picture_prefix(path, &mut header)?,
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => {
                spreadsheet.picture_prefix(path, &mut header)?
            },
            OdsOwner::Flat(_) => return None,
        };
        if data.len() == size {
            return extent(data);
        }
        // A long comment can precede the PNG density or JPEG frame.
        // Only a complete member can establish missing resolution.
        if let Some(dimensions) = litchi_imgconv::frame::dimensions(data)
            && (data.starts_with(b"GIF")
                || litchi_imgconv::density::png_dpi(data)
                    .or_else(|| litchi_imgconv::density::jpeg_dpi(data))
                    .is_some())
        {
            return Some(odf_picture::natural(data, dimensions));
        }
        if size > litchi_ods::document::Limits::default().max_resource_bytes()
            || header.len() >= size
        {
            return None;
        }
        header.resize(size, 0);
    }
}

impl PictureKey {
    pub(in crate::format::ods) const fn side(self) -> Option<usize> {
        match self {
            Self::CropLeft => Some(0),
            Self::CropTop => Some(1),
            Self::CropRight => Some(2),
            Self::CropBottom => Some(3),
            _ => None,
        }
    }
}

#[derive(Default)]
pub(in crate::format::ods) struct Effects {
    pub(in crate::format::ods) rotation: Option<f64>,
    crop: [Option<f64>; 4],
    crop_key: Option<&'static str>,
}

impl Effects {
    pub(in crate::format::ods) fn set(
        &mut self,
        key: PictureKey,
        name: &'static str,
        arg: &Arg,
    ) -> Result<()> {
        let bad = || invalid(name, "invalid picture formatting value");
        let raw = arg.text().ok_or_else(bad)?;
        if key == PictureKey::Rotation {
            self.rotation = Some(odf_picture::normalize(raw.parse().map_err(|_| bad())?));
            return Ok(());
        }
        let edge = |v: &str| -> Result<f64> {
            let v = v.trim();
            let v = if v.ends_with('%') {
                v.to_owned()
            } else {
                format!("{v}%")
            };
            litchi_drawingml::lexical::percentage(&v)
                .map(|v| f64::from(v) / 1000.)
                .map_err(|_| bad())
        };
        if self
            .crop_key
            .is_some_and(|prev| prev == "crop" || key == PictureKey::Crop)
        {
            return Err(invalid("crop", "use crop or individual edges separately"));
        }
        self.crop_key = Some(name);
        if let Some(i) = key.side() {
            self.crop[i] = Some(edge(&raw)?);
        } else if raw.contains('=') {
            for part in raw.split(',') {
                let (tag, v) = part.split_once('=').ok_or_else(bad)?;
                let i = ["l", "t", "r", "b"]
                    .iter()
                    .position(|s| tag.trim().eq_ignore_ascii_case(s))
                    .ok_or_else(bad)?;
                if self.crop[i].replace(edge(v)?).is_some() {
                    return Err(invalid(name, "a crop edge was assigned more than once"));
                }
            }
        } else {
            let mut parts = raw.split(',');
            let first = edge(parts.next().ok_or_else(bad)?)?;
            self.crop = match (parts.next(), parts.next(), parts.next(), parts.next()) {
                (None, None, None, None) => [first; 4],
                (Some(h), None, None, None) => [edge(h)?, first, edge(h)?, first],
                (Some(t), Some(r), Some(b), None) => [first, edge(t)?, edge(r)?, edge(b)?],
                _ => return Err(bad()),
            }
            .map(Some);
        }
        Ok(())
    }

    #[inline(never)]
    pub(in crate::format::ods) fn apply(
        self,
        format: &mut Format,
        frame: [f64; 4],
        size: Option<[i64; 2]>,
        old: Option<[f64; 4]>,
    ) -> Result<()> {
        if let Some(rotation) = self.rotation {
            if !rotation.is_finite() || frame.iter().any(|v| !(v * EMU).is_finite()) {
                return Err(invalid("rotation", "rotation requires finite geometry"));
            }
            let transform = if rotation == 0. {
                String::new()
            } else {
                odf_picture::transform(frame.map(|v| v * EMU), rotation, false)
            };
            format.push((A::Transform, transform));
        }
        let Some(key) = self.crop_key else {
            return Ok(());
        };
        let size = size.ok_or_else(|| {
            Error::new(
                Code::UnsupportedProperty,
                "crop needs the original image size",
            )
            .with_property_wire(key)
        })?;
        let edges: [f64; 4] =
            std::array::from_fn(|i| self.crop[i].unwrap_or_else(|| old.map_or(0., |v| v[i])));
        if old == Some(edges) {
            return Ok(());
        }
        if edges[0] + edges[2] >= 100. || edges[1] + edges[3] >= 100. {
            return Err(invalid(
                key,
                "opposite crop edges must leave some of the picture visible",
            ));
        }
        let [l, t, r, b] = [0, 1, 2, 3].map(|i| {
            odf_length(Length::from_emu(
                (edges[i] * size[i % 2] as f64 / 100.).round() as i64,
            ))
        });
        format.push((A::Clip, format!("rect({t}, {r}, {b}, {l})")));
        Ok(())
    }
}

impl Effects {
    pub(in crate::format::ods) fn change(
        mut self,
        file: &Ods,
        drawing: &Drawing,
        attrs: &Format,
        image: &Image,
        format: &mut Format,
        change: &mut litchi_ods::advanced::sheet_features::DrawingChange,
        replacement: Option<&litchi_ods::document::Resource>,
    ) -> Result<()> {
        if self.rotation == image.rotation {
            self.rotation = None;
        }
        let frame = change
            .frame
            .unwrap_or_else(|| drawing.frame.map(Option::unwrap_or_default));
        if self.rotation.is_some() || change.frame.is_some() {
            if image.rotation.is_none() && attrs.iter().any(|p| p.0 == A::Transform) {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "the picture has an unsupported transform",
                )
                .with_property_wire("rotation"));
            }
            if image.rotation.is_some() {
                change.frame = Some(frame);
                self.rotation = self.rotation.or(image.rotation);
            }
        }
        let old = if replacement.is_some() || self.crop_key.is_some() {
            image.crop(file, drawing, attrs)
        } else {
            None
        };
        if old.is_none()
            && attrs.iter().any(|p| p.0 == A::Clip)
            && (replacement.is_some() || self.crop_key.is_some())
        {
            let key = if replacement.is_some() {
                "src"
            } else {
                self.crop_key.unwrap_or("crop")
            };
            return Err(Error::new(
                Code::UnsupportedProperty,
                "cannot preserve the existing picture crop",
            )
            .with_property_wire(key));
        }
        let size = if let Some(new) = replacement {
            if let Some(old) = old {
                self.crop_key.get_or_insert("src");
                for (new, v) in self.crop.iter_mut().zip(old) {
                    new.get_or_insert(v);
                }
            }
            extent(new.as_bytes())
        } else if self.crop_key.is_some() {
            if let Some(cache) = &image.extent {
                *cache.size.get_or_init(|| source_extent(file, drawing))
            } else {
                source_extent(file, drawing)
            }
        } else {
            None
        };
        self.apply(format, frame, size, old.filter(|_| replacement.is_none()))
    }
}
