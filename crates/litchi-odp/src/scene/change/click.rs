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

impl Object {
    /// Whether a click can be added without expanding a self-closing shape.
    #[must_use]
    pub fn accepts_click(&self, xml: &str, action: &ShapeAction) -> bool {
        !self.empty
            || matches!(action, ShapeAction::Url(_) | ShapeAction::Page(_))
                && parts::shape_click(xml, self)
                    .is_some_and(|click| click.is_wrapper() && click.href().is_some())
    }
}

impl Planner<'_> {
    fn listener(&self, click: &ShapeAction) -> Result<String> {
        let root = self.root_tag()?;
        let mut declarations = String::new();
        let mut bind = |preferred: &str, uri: &str| {
            if let Some(prefix) = root.prefix_of(uri) {
                return prefix.to_owned();
            }
            let mut prefix = preferred.to_owned();
            while root.key_of_local(&prefix).is_some() {
                prefix.push('_');
            }
            declarations.push_str(&format!(r#" xmlns:{prefix}="{uri}""#));
            prefix
        };
        let presentation = bind(
            "presentation",
            "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
        );
        let script = bind("script", "urn:oasis:names:tc:opendocument:xmlns:script:1.0");
        // The event name is a QName even though it is an attribute value.
        let events = bind("dom", "http://www.w3.org/2001/xml-events");
        let (action, href) = click.attributes();
        let mut out = format!(
            r#"<{presentation}:event-listener {script}:event-name="{events}:click" {presentation}:action="{action}""#
        );
        if let Some(href) = href {
            let xlink = bind("xlink", "http://www.w3.org/1999/xlink");
            out.push_str(&format!(
                r#" {xlink}:href="{}" {xlink}:type="simple" {xlink}:show="embed" {xlink}:actuate="onRequest""#,
                escape_attribute(&href)
            ));
        }
        out.push_str(&declarations);
        out.push_str("/>");
        Ok(out)
    }

    pub(super) fn set_shape_click(
        &mut self,
        reference: &ObjectRef,
        click: Option<&ShapeAction>,
    ) -> Result<()> {
        let object = self.object(reference)?;
        let current = parts::shape_click(self.xml, object);
        if let (Some(current), Some(click)) = (&current, click) {
            // Preserve native actions with no editable URL equivalent, and
            // relative file names disambiguated with an explicit ./ on read.
            if let ShapeAction::Url(url) = click {
                match current.action() {
                    Some("show") | None
                        if current.href().is_some() && url.strip_prefix("./") == current.href() =>
                    {
                        return Ok(());
                    },
                    Some(action) if action != "show" && url == action => return Ok(()),
                    _ => {},
                }
            }
            let (action, href) = click.attributes();
            if current.action().unwrap_or("show") == action && current.href() == href.as_deref() {
                return Ok(());
            }
        }
        // Impress can save both a draw:a and a listener for a single click.
        // Keep a standalone wrapper for a URL or page jump. Otherwise strip
        // just its two tags so edits inside the object remain independent.
        if let Some((open, close)) = parts::wrapper_ranges(self.xml, object) {
            if current.as_ref().is_some_and(parts::Click::is_wrapper)
                && let Some(href) = click.and_then(|c| c.attributes().1)
                && let Some(key) = StartTag::parse(&self.xml[open.clone()])?.key_of_local("href")
            {
                self.tag(&open, key.to_owned(), Some(href));
                return Ok(());
            }
            self.push(open, Fragment::Delete);
            self.push(close, Fragment::Delete);
        }
        match (current.filter(|c| !c.is_wrapper()), click) {
            (None, None) => {},
            (Some(current), None) => {
                let range = match current.container() {
                    Some((container, 1)) => container,
                    _ => current
                        .listener()
                        .ok_or_else(|| missing("click listener"))?,
                };
                self.push(range, Fragment::Delete);
            },
            (Some(current), Some(click)) => {
                let range = current
                    .listener()
                    .ok_or_else(|| missing("click listener"))?;
                self.push(range, Fragment::Markup(self.listener(click)?));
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
                    self.listener(click)?
                );
                let offset = listener_insertion(self.xml, object)?;
                self.push(offset..offset, Fragment::Markup(markup));
            },
        }
        Ok(())
    }
}
