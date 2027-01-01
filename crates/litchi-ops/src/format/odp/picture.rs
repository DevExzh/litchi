//! Picture style and click targets, independent of the image payload.
pub(super) mod size;

use super::{Odp, registry::CROP_START};
use crate::node::Value;
use litchi_odp::scene::{Object, parts::shape_click};
use std::{borrow::Cow, cell::OnceCell};

pub(super) fn link(file: &Odp, object: &Object) -> Option<String> {
    let click = shape_click(file.content_xml().ok()?, object)?;
    super::parts::click_link(file, &click)
}

// The path-backed reader checks its source on each content_xml call.
// The click and style projections share the same checked borrow.
#[derive(Default)]
pub(super) struct Properties<'a> {
    xml: OnceCell<Option<&'a str>>,
    style: OnceCell<Style<'a>>,
}

impl<'a> Properties<'a> {
    pub(super) fn get(
        &self,
        file: &'a Odp,
        object: &Object,
        key: &str,
        index: usize,
    ) -> Option<Value<'a>> {
        let xml = (*self.xml.get_or_init(|| file.content_xml().ok()))?;
        if key == "link" {
            let click = shape_click(xml, object)?;
            return super::parts::click_link(file, &click).map(|s| Value::Text(Cow::Owned(s)));
        }
        let style = self.style.get_or_init(|| Style::read(file, object, xml));
        if let Some(i) = index.checked_sub(super::registry::PICTURE_PLACEMENT) {
            return super::placement::read(file, object, style.graphic.as_ref(), i);
        }
        if index >= super::registry::OUTLINE_START {
            let attr = super::graphic::OUTLINE
                .get(index - super::registry::OUTLINE_START)?
                .0;
            return super::graphic::outline::read(file, style.graphic.as_ref()?, attr, key);
        }
        if index >= CROP_START {
            return style.crop(index - CROP_START).map(Value::Text);
        }
        style.opacity.map(Value::Number)
    }
}

// One style lookup and one clip parse per picture projection.
#[derive(Default)]
struct Style<'a> {
    graphic: Option<litchi_odp::scene::parts::GraphicProperties<'a>>,
    opacity: Option<f64>,
    edges: Option<Box<[Cow<'a, str>; 4]>>,
}

impl<'a> Style<'a> {
    fn read(file: &'a Odp, object: &Object, xml: &'a str) -> Self {
        use litchi_odf_common::drawing::GraphicAttribute as Attr;
        let properties = || {
            object.style_name()?;
            file.scene()
                .ok()?
                .graphic_properties(xml, file.automatic_styles().ok()?, object)
        };
        let Some(style) = properties() else {
            return Self::default();
        };
        let opacity = match super::graphic::read(&style, Attr::ImageOpacity) {
            Some(Value::Number(n)) => Some(n),
            _ => None,
        };
        let edges = style.clip().and_then(|raw| {
            Some(Box::new(match raw {
                Cow::Borrowed(s) => super::crop::rectangle(s)?.map(Cow::Borrowed),
                Cow::Owned(s) => super::crop::rectangle(&s)?.map(|s| Cow::Owned(s.to_owned())),
            }))
        });
        Self {
            graphic: Some(style),
            opacity,
            edges,
        }
    }

    fn crop(&self, index: usize) -> Option<Cow<'a, str>> {
        let edges = self.edges.as_ref()?;
        Some(if index == 0 {
            Cow::Owned(edges.join(","))
        } else {
            edges[index - 1].clone()
        })
    }
}

impl super::Node<'_> {
    pub(crate) fn inline_picture_bytes(
        &self,
        object: &Object,
        limit: usize,
    ) -> crate::Result<Option<Vec<u8>>> {
        let Some(raw) = self
            .scene()
            .inline_picture(self.file().content_xml()?, object)
        else {
            return Ok(None);
        };
        let encoded = raw.split(|&b| b == b'<').next().unwrap_or_default();
        // Line wrapping does not consume space in the replayed data URI.
        if encoded.len() > limit
            && (encoded.len() > 4 * 1024 * 1024
                || encoded.iter().filter(|b| !b.is_ascii_whitespace()).count() > limit)
        {
            return Ok(None);
        }
        crate::format::odf_picture::decode_inline(encoded).map(Some)
    }

    pub(crate) fn content(&self) -> crate::Result<Option<crate::extract::Content>> {
        let Some(object) = self.object() else {
            return Ok(None);
        };
        let reference;
        let href = if self.element() == super::spec::Kind::Ole {
            // A frame's displayed image can replace its object in Object::href.
            // Resolve the object itself, never its preview.
            reference = object_reference(self.file().content_xml()?, object);
            reference.as_deref()
        } else {
            object.href()
        };
        let bytes = if let Some(href) = href.filter(|s| !s.is_empty()) {
            let Ok(path) = litchi_odf_common::package::resolve_package_path(href) else {
                return Ok(None);
            };
            self.file().member(&path)?
        } else if self.element() == super::spec::Kind::Picture {
            self.inline_picture_bytes(object, usize::MAX)?
        } else {
            None
        };
        Ok(bytes.map(|b| {
            crate::extract::Content::new(
                b,
                href.filter(|s| s.rsplit('/').next().is_some_and(|n| n.contains('.'))),
            )
        }))
    }
}

pub(super) fn object_reference(xml: &str, object: &Object) -> Option<String> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(xml.get(object.range())?);
    let mut depth = 0usize;
    loop {
        match reader.read_event().ok()? {
            Event::Start(tag) | Event::Empty(tag)
                if depth == 1 && matches!(tag.local_name().as_ref(), b"object" | b"object-ole") =>
            {
                for attribute in tag.attributes() {
                    let a = attribute.ok()?;
                    if a.key.local_name().as_ref() == b"href" {
                        return Some(
                            a.normalized_value(quick_xml::XmlVersion::Implicit1_0)
                                .ok()?
                                .into_owned(),
                        );
                    }
                }
                return None;
            },
            Event::Start(_) => depth += 1,
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Eof => return None,
            _ => {},
        }
    }
}

/// The crop to replay, `None` for an uncropped picture. A rectangle that the
/// write path would refuse is an error, so the dump can name it.
pub(crate) fn dump_crop(
    style: &litchi_odp::scene::parts::GraphicProperties<'_>,
    extent: [i64; 2],
) -> Result<Option<String>, ()> {
    use crate::value::Length;
    use litchi_odf_common::drawing::GraphicAttribute as Attr;
    let Some(raw) = style.clip() else {
        return Ok(None);
    };
    let edges = super::crop::rectangle(&raw).ok_or(())?;
    let mut crop = String::new();
    let mut cropped = false;
    for edge in edges {
        let length = if edge == "auto" {
            Length::from_emu(0)
        } else {
            Length::parse(edge).map_err(|_| ())?
        };
        cropped |= length.emu() != 0;
        if !crop.is_empty() {
            crop.push(',');
        }
        crop.push_str(&crate::format::odf_units::odf_length(length));
    }
    if !cropped {
        return Ok(None);
    }
    size::validate(&[(Attr::Clip, raw.into_owned())], extent).map_err(|_| ())?;
    Ok(Some(crop))
}

impl Odp {
    /// The declared size of an embedded PNG, JPEG or GIF.
    pub(crate) fn raster_size(&self, path: &str, limit: usize) -> Option<usize> {
        use super::OdpOwner;
        let size = match &self.0.owner {
            OdpOwner::Eager { presentation, .. } => presentation.member_size(path),
            #[cfg(any(unix, windows))]
            OdpOwner::Source { presentation, .. } => presentation.member_size(path),
            OdpOwner::Flat(_) => return None,
        };
        let size = usize::try_from(size.ok()??).ok()?;
        let extension = path.rsplit('.').next()?;
        let named = |names: &[&str]| names.iter().any(|e| extension.eq_ignore_ascii_case(e));
        if named(&["png", "jpg", "jpeg", "gif"]) {
            return Some(size);
        }
        // Office suites name these formats. Only an unknown name is worth
        // loading the member to look at its signature.
        if named(&[
            "svg", "emf", "wmf", "svm", "bmp", "tif", "tiff", "webp", "pdf",
        ]) {
            return None;
        }
        let bytes = self.picture_bytes(path, limit).ok()??;
        litchi_odf_common::media::authoring::validate_payload(&bytes)
            .ok()
            .map(|_| size)
    }

    pub(crate) fn picture_bytes(&self, path: &str, limit: usize) -> crate::Result<Option<Vec<u8>>> {
        use super::OdpOwner;
        let size = match &self.0.owner {
            OdpOwner::Eager { presentation, .. } => presentation.member_size(path),
            #[cfg(any(unix, windows))]
            OdpOwner::Source { presentation, .. } => presentation.member_size(path),
            OdpOwner::Flat(_) => return Ok(None),
        }
        .map_err(super::core_error)?;
        if size.is_none_or(|v| v > limit as u64) {
            return Ok(None);
        }
        Ok(self.member(path)?.filter(|b| b.len() <= limit))
    }

    // PowerPoint leaves presentation:class off chart frames. Their displayed
    // image can own the frame href, so consult the object itself.
    pub(crate) fn chart_frame(&self, xml: &str, object: &Object) -> Option<bool> {
        use super::OdpOwner;
        if object.class() == Some("chart") {
            return Some(true);
        }
        let href = object_reference(xml, object)?;
        let path =
            litchi_odf_common::package::resolve_package_path(href.trim_end_matches('/')).ok()?;
        match &self.0.owner {
            OdpOwner::Eager { presentation, .. } => presentation.is_chart(&path).ok(),
            #[cfg(any(unix, windows))]
            OdpOwner::Source { presentation, .. } => presentation.is_chart(&path).ok(),
            OdpOwner::Flat(_) => None,
        }
    }
}
