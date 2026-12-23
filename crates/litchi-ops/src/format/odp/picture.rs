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
    style: OnceCell<Style>,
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
        if index >= CROP_START {
            return style
                .crop(index - CROP_START)
                .map(|s| Value::Text(Cow::Owned(s)));
        }
        style.opacity.map(Value::Number)
    }
}

// One style lookup and one clip parse per picture projection.
#[derive(Default)]
struct Style {
    opacity: Option<f64>,
    edges: Option<Box<[String; 4]>>,
}

impl Style {
    fn read(file: &Odp, object: &Object, xml: &str) -> Self {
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
        let edges = style
            .get(Attr::Clip)
            .as_deref()
            .and_then(super::crop::rectangle)
            .map(|edges| Box::new(edges.map(str::to_owned)));
        Self { opacity, edges }
    }

    fn crop(&self, index: usize) -> Option<String> {
        let edges = self.edges.as_ref()?;
        Some(if index == 0 {
            edges.join(",")
        } else {
            edges[index - 1].clone()
        })
    }
}
