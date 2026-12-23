//! Click actions on drawing objects.

use super::{
    Fragment, Object, ObjectKind, ObjectRef, Planner, Result, ShapeAction, StartTag,
    escape_attribute, invalid, missing, unsupported,
};
use crate::scene::parts;

impl ShapeAction {
    /// `presentation:action` and `xlink:href` of the action.
    fn attributes(&self) -> (&'static str, Option<String>) {
        match self {
            Self::Url(url) => ("show", Some(url.clone())),
            Self::Page(name) => ("show", Some(format!("#{name}"))),
            Self::FirstPage => ("first-page", None),
            Self::LastPage => ("last-page", None),
            Self::NextPage => ("next-page", None),
            Self::PreviousPage => ("previous-page", None),
            Self::Stop => ("stop", None),
        }
    }
}

/// Where a new `office:event-listeners` goes in `object`: in a frame,
/// after its content and before its glue points, image map, title,
/// description and contour; in another shape, after its title and
/// description (the ODF content order).
fn listener_insertion(xml: &str, object: &Object) -> Result<usize> {
    let open_end = object.start_tag.end;
    let close_start = xml[object.range.clone()]
        .rfind("</")
        .map(|close| object.range.start + close)
        .ok_or_else(|| invalid("an ODP drawing element has no end tag"))?;
    let children = parts::direct_children(xml, object);
    let frame = object.kind == ObjectKind::Frame;
    if frame {
        let late = [
            "glue-point",
            "image-map",
            "title",
            "desc",
            "contour-polygon",
            "contour-path",
        ];
        Ok(children
            .iter()
            .find(|(local, _)| late.contains(&local.as_str()))
            .map_or(close_start, |(_, range)| range.start))
    } else {
        Ok(children
            .iter()
            .filter(|(local, _)| local == "title" || local == "desc")
            .map(|(_, range)| range.end)
            .max()
            .unwrap_or(open_end))
    }
}

impl Planner<'_> {
    pub(super) fn set_shape_click(
        &mut self,
        reference: &ObjectRef,
        click: Option<&ShapeAction>,
    ) -> Result<()> {
        let object = self.object(reference)?;
        let current = parts::shape_click(self.xml, object);
        if let Some(current) = &current {
            if current.is_wrapper() {
                return self.set_wrapper_click(object, current, click);
            }
        }
        if let (Some(current), Some(click)) = (&current, click) {
            let (action, href) = click.attributes();
            if current.action() == Some(action) && current.href() == href.as_deref() {
                return Ok(());
            }
        }
        let listener = |planner: &Self, click: &ShapeAction| -> Result<String> {
            let presentation =
                planner.prefix(planner.scene.prefixes.presentation.as_ref(), "presentation")?;
            let script = planner
                .root_prefix("urn:oasis:names:tc:opendocument:xmlns:script:1.0", "script")?;
            let (action, href) = click.attributes();
            let mut out = format!(
                "<{presentation}:event-listener {script}:event-name=\"dom:click\" {presentation}:action=\"{action}\""
            );
            if let Some(href) = href {
                let xlink = planner.root_prefix("http://www.w3.org/1999/xlink", "XLink")?;
                out.push_str(&format!(
                    " {xlink}:href=\"{}\" {xlink}:type=\"simple\" {xlink}:show=\"embed\" {xlink}:actuate=\"onRequest\"",
                    escape_attribute(&href)
                ));
            }
            out.push_str("/>");
            Ok(out)
        };
        match (current, click) {
            (None, None) => Ok(()),
            (Some(current), None) => {
                let range = match current.container() {
                    Some((container, 1)) => container,
                    _ => current
                        .listener()
                        .ok_or_else(|| missing("click listener"))?,
                };
                self.push(range, Fragment::Delete);
                Ok(())
            },
            (Some(current), Some(click)) => {
                let range = current
                    .listener()
                    .ok_or_else(|| missing("click listener"))?;
                let markup = listener(self, click)?;
                self.push(range, Fragment::Markup(markup));
                Ok(())
            },
            (None, Some(click)) => {
                if object.empty {
                    return Err(unsupported(
                        "an empty ODP drawing element cannot gain a click action",
                    ));
                }
                let office = self.prefix(self.scene.prefixes.office.as_ref(), "office")?;
                let markup = format!(
                    "<{office}:event-listeners>{}</{office}:event-listeners>",
                    listener(self, click)?
                );
                let offset = listener_insertion(self.xml, object)?;
                self.push(offset..offset, Fragment::Markup(markup));
                Ok(())
            },
        }
    }

    /// Set or remove the click of an object a `draw:a` holds.
    fn set_wrapper_click(
        &mut self,
        object: &Object,
        current: &parts::Click,
        click: Option<&ShapeAction>,
    ) -> Result<()> {
        let (start_tag, whole) =
            parts::wrapper_ranges(self.xml, object).ok_or_else(|| missing("draw:a link"))?;
        match click {
            None => {
                self.push(whole, Fragment::Relocated(object.range.clone()));
                Ok(())
            },
            Some(ShapeAction::Page(name))
                if current.href().and_then(|s| s.strip_prefix('#')) == Some(name) =>
            {
                Ok(())
            },
            Some(ShapeAction::Url(url)) => {
                if current.href() == Some(url.as_str()) {
                    return Ok(());
                }
                let tag = StartTag::parse(&self.xml[start_tag.clone()])?;
                let key = match tag.key_of_local("href") {
                    Some(key) => key.to_owned(),
                    None => format!(
                        "{}:href",
                        self.root_prefix("http://www.w3.org/1999/xlink", "XLink")?
                    ),
                };
                self.tag(&start_tag, key, Some(url.clone()));
                Ok(())
            },
            Some(_) => Err(unsupported(
                "a shape a draw:a link holds takes a URL; remove the link to give it another action",
            )),
        }
    }
}
