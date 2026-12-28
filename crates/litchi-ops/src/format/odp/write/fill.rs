//! Admit the mutually exclusive area paints before changing either style.
use super::super::graphic::{assign, rect};
use super::{Node, Odp, SemanticLimits, Values, admission::style_refusal};
use crate::{Code, Error, Result, format::odp::graphic::fill};
use litchi_odf_common::drawing::{
    GraphicAttribute as Attr,
    resources::area::{Fill, REFERENCES},
};
use litchi_odp::scene::{Change, PictureSource};

#[derive(Default)]
pub(super) struct Paint<'a> {
    active: Option<(&'a str, Attr)>,
    clear: Option<&'a str>,
    cleared: [bool; 3],
    pub(super) opacity: Option<&'a str>,
    rect: Option<&'a str>,
    definition: Option<Fill>,
    picture: Option<PictureSource>,
    keep: bool,
}

fn mode(key: Attr) -> &'static str {
    match key {
        Attr::FillGradientName => "gradient",
        Attr::FillHatchName => "hatch",
        Attr::FillImageName => "bitmap",
        _ => "solid",
    }
}

#[cold]
#[inline(never)]
fn unsupported(reason: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, reason)
}

impl<'a> Paint<'a> {
    #[inline(never)]
    pub(super) fn stage(
        &mut self,
        file: &Odp,
        key: &'a str,
        attr: Attr,
        text: &str,
        out: &mut Vec<(Attr, String)>,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let text = text.trim();
        let clears = text.is_empty()
            || ["none", "false", "clear"]
                .iter()
                .any(|v| text.eq_ignore_ascii_case(v));
        if attr == Attr::Repeat {
            rect::stage(if clears { "0,0,0,0" } else { text }, out)?;
            self.rect = Some(key);
            return Ok(());
        }
        if clears && attr != Attr::Fill {
            self.cleared[REFERENCES
                .iter()
                .position(|&k| k == attr)
                .expect("named fill")] = true;
            self.clear = Some(key);
            return Ok(());
        }
        if self.active.replace((key, attr)).is_some() {
            return Err(unsupported(
                "choose one shape fill, gradient, pattern or image",
            ));
        }
        self.definition = Some(match attr {
            Attr::Fill => return Ok(()),
            Attr::FillGradientName => fill::gradient(text)?,
            Attr::FillHatchName => fill::pattern(text, out)?,
            Attr::FillImageName => {
                if text.eq_ignore_ascii_case("true") {
                    self.keep = true;
                    return Ok(());
                }
                let (bytes, format, _) = crate::format::odf_picture::payload(
                    text,
                    limits.max_staged_bytes(),
                    litchi_core::FileFormat::Odp,
                )?;
                if file.is_flat() {
                    return Err(unsupported(
                        "a picture fill requires a packaged ODP presentation",
                    ));
                }
                let picture = file
                    .package()?
                    .picture_source(bytes, format)
                    .map_err(super::core_error)?;
                let path = match &picture {
                    PictureSource::Package(path) | PictureSource::Embedded { path, .. } => {
                        path.clone()
                    },
                    _ => unreachable!("package image"),
                };
                self.picture = Some(picture);
                Fill::Image(path)
            },
            _ => unreachable!("area resource"),
        });
        Ok(())
    }

    #[inline(never)]
    pub(super) fn finish(
        self,
        file: &Odp,
        target: Option<&Node<'_>>,
        values: &mut Values,
    ) -> Result<()> {
        let Some(key) = self.active.map(|p| p.0).or(self.clear).or(self.rect) else {
            return Ok(());
        };
        let wire = |e: Error| {
            e.with_format(litchi_core::FileFormat::Odp)
                .with_property_wire(key)
        };
        let out = &mut values.graphic;
        let scene = file.scene()?;
        let object = target.and_then(Node::object);
        let xml = file.content_xml()?;
        let current = if let Some(o) = object {
            scene.graphic_properties(xml, file.automatic_styles()?, o)
        } else {
            None
        };
        let old = |k| current.as_ref().and_then(|s| s.get(k));
        let before = old(Attr::Fill);
        if let Some(key) = self.opacity
            && let Some(i) = out.iter().position(|p| p.0 == Attr::Opacity)
            && let Some(j) = out.iter().rposition(|p| p.0 == Attr::Opacity)
            && i != j
        {
            if out[i].1 != out[j].1 {
                return Err(unsupported("fill opacity conflicts with the colour alpha")
                    .with_property_wire(key));
            }
            out.remove(j);
        }
        let bitmap = before.as_deref() == Some("bitmap") && old(Attr::FillImageName).is_some();
        let image = self.active.is_some_and(|p| p.1 == Attr::FillImageName);
        if self.keep && !bitmap {
            return Err(wire(unsupported("the shape has no picture fill")));
        }
        if let Some(rect) = self.rect
            && !(image || self.active.is_none() && !self.cleared[2] && bitmap)
        {
            return Err(unsupported("fillRect requires a picture fill").with_property_wire(rect));
        }
        if self.rect.is_none() && image && !self.keep && !bitmap {
            assign(out, Attr::Repeat, "stretch");
        }
        let mut fill = self.definition;
        if let Some(def) = fill.as_ref() {
            let index = fill::index(file).ok_or_else(|| wire(style_refusal()))?;
            let attr = def.reference();
            let existing = old(attr).filter(|n| index.get(attr, n) == Some(def));
            let name = existing.unwrap_or_else(|| index.name(def));
            if index.get(attr, &name).is_some() {
                fill = None;
            }
            assign(out, Attr::Fill, mode(attr));
            out.push((attr, name));
        } else if self.active.is_none()
            && self.clear.is_some()
            && let Some(object) = object
        {
            let selected = if let Some(local) = before.as_deref() {
                REFERENCES.into_iter().find(|&k| mode(k) == local)
            } else {
                scene.area_mode(xml, object, file.automatic_styles()?, file.common_styles()?)
            };
            if REFERENCES
                .into_iter()
                .zip(self.cleared)
                .any(|(k, clear)| clear && selected == Some(k))
            {
                assign(out, Attr::Fill, "none");
            }
        }
        if out.is_empty() {
            values.reads_style = true;
            return Ok(());
        }
        if !scene.can_write_outline(xml, object, out)
            || if let Some(o) = object {
                !scene.can_edit_graphic_style(xml, file.automatic_styles()?, o)
                    || !scene.can_sync_paint(xml, file.automatic_styles()?, o, out)
            } else {
                false
            }
        {
            return Err(wire(style_refusal()));
        }
        let mut retired = Vec::new();
        if out.iter().any(|p| p.0 == Attr::Fill) {
            for k in REFERENCES {
                if let Some(name) = old(k)
                    && !out.iter().any(|(a, n)| *a == k && n == &name)
                {
                    retired.push((k, name));
                }
            }
        }
        if (fill.is_some() || !retired.is_empty())
            && let Some(index) = fill::index(file)
        {
            values.area = Some(Box::new(Change::AreaFill {
                fill,
                old: retired,
                flat: file.is_flat(),
                angles: index.angles,
                picture: self.picture,
            }));
        }
        values.reads_style = true;
        Ok(())
    }
}
