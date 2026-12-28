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
