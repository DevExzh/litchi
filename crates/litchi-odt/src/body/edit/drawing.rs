//! Frame geometry and automatic graphic styles for images and text boxes.
use super::{
    Body, BodyEdits, Claim, Fragment, Kind, Location, Node, NodeId, Ns, Result, direct_children,
    invalid, node, push_attribute, render_paragraph, start_tag_range, xml,
};
use std::borrow::Cow;
use std::ops::Range;

mod pictures;
mod style;
pub(super) use pictures::Pictures;
pub use style::FrameStyle;

/// A property of a Writer frame or its graphic style.
#[doc(hidden)]
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FrameProperty {
    Width,
    Height,
    X,
    Y,
    Anchor,
    Z,
    Wrap,
    Layer,
    Horizontal,
    Vertical,
    HorizontalRel,
    VerticalRel,
    Protect,
}

impl FrameProperty {
    fn name(self) -> (Ns, &'static str) {
        use FrameProperty::*;
        match self {
            Width => (Ns::Svg, "width"),
            Height => (Ns::Svg, "height"),
            X => (Ns::Svg, "x"),
            Y => (Ns::Svg, "y"),
            Anchor => (Ns::Text, "anchor-type"),
            Z => (Ns::Draw, "z-index"),
            Wrap => (Ns::Style, "wrap"),
            Layer => (Ns::Style, "run-through"),
            Horizontal => (Ns::Style, "horizontal-pos"),
            Vertical => (Ns::Style, "vertical-pos"),
            HorizontalRel => (Ns::Style, "horizontal-rel"),
            VerticalRel => (Ns::Style, "vertical-rel"),
            Protect => (Ns::Style, "protect"),
        }
    }
    fn graphic(self) -> bool {
        self as u8 >= Self::Wrap as u8
    }
}

/// One frame insertion or change, in native ODF spelling.
#[derive(Debug, Default)]
#[doc(hidden)]
pub struct FrameUpdate {
    pub properties: Vec<(FrameProperty, String)>,
    pub alt: Option<String>,
    pub picture: Option<Vec<u8>>,
    pub existing: Option<String>,
    pub text: Option<String>,
}

impl<'a> Node<'a> {
    #[doc(hidden)]
    #[inline(never)]
    pub fn frame_property(self, key: FrameProperty) -> Option<Cow<'a, str>> {
        let (ns, local) = key.name();
        if key.graphic() {
            self.body
                .table_attribute(&self.style_name()?, "graphic", ns, local)
        } else {
            self.raw_attribute(ns, local)
        }
    }

    /// A relative size takes precedence over the stored fallback extent.
    #[doc(hidden)]
    pub fn relative_extent(self, width: bool) -> bool {
        self.raw_attribute(Ns::Style, if width { "rel-width" } else { "rel-height" })
            .is_some()
    }

    #[inline(never)]
    fn description(self) -> Option<Range<usize>> {
        let range = self.content_range();
        let xml = &self.body.content()[range.clone()];
        if !xml.contains(":desc") && !xml.contains(":title") {
            return None;
        }
        let p = self.body.prefixes();
        let children = direct_children(xml).ok()?;
        for local in ["desc", "title"] {
            if let Some((_, r)) = children
                .iter()
                .find(|(name, _)| p.is(name.as_bytes(), Ns::Svg, local))
            {
                return Some(range.start + r.start..range.start + r.end);
            }
        }
        None
    }

    #[doc(hidden)]
    pub fn frame_alt(self) -> Option<Cow<'a, str>> {
        let xml = &self.body.content()[self.description()?];
        let start = xml::tag_end(xml.as_bytes(), 0)?;
        Some(xml::unescape(
            xml.get(start..xml.rfind("</")?).unwrap_or_default(),
        ))
    }

    /// Remove the enclosing frame only when it has no other content.
    #[doc(hidden)]
    pub fn removal_target(self) -> NodeId {
        let Some(frame) = self.parent().filter(|n| n.kind() == Kind::Frame) else {
            return self.id();
        };
        let content = frame.content_range();
        let p = self.body.prefixes();
        if direct_children(&self.body.content()[content.clone()]).is_ok_and(|children| {
            children.iter().all(|(name, r)| {
                content.start + r.start == self.range().start
                    || p.is(name.as_bytes(), Ns::Svg, "desc")
                    || p.is(name.as_bytes(), Ns::Svg, "title")
            })
        }) {
            frame.id()
        } else {
            self.id()
        }
    }
}

/// Append `lead`, the qualified name and whatever `local` ends the tag with.
#[inline(never)]
fn tag(out: &mut String, lead: &str, prefix: &str, local: &str) {
    for part in [lead, prefix, ":", local] {
        out.push_str(part);
    }
}

/// Markers keep their character offsets across paragraph boundaries. Any
/// markers beyond the new text are clamped by the last paragraph's encoder.
pub(super) fn paragraphs(
    out: &mut String,
    p: &super::Prefixes,
    style: Option<&str>,
    content: &str,
    text: &str,
    kept: &[super::Kept],
) {
    let mut markers = kept.to_vec();
    let mut rest = markers.as_mut_slice();
    let mut start = 0;
    let mut lines = text.split('\n').peekable();
    while let Some(line) = lines.next() {
        let end = start + line.chars().count();
        let n = if lines.peek().is_none() {
            rest.len()
        } else {
            rest.partition_point(|m| m.offset <= end)
        };
        let (here, later) = rest.split_at_mut(n);
        for marker in here.iter_mut() {
            marker.offset -= start;
        }
        super::render_kept_paragraph(out, p, style, content, line, here);
        rest = later;
        start = end + 1;
    }
}

impl BodyEdits {
    #[cold]
    #[inline(never)]
    pub(crate) fn frame(
        &mut self,
        body: Body<'_>,
        target: FrameTarget,
        update: FrameUpdate,
        source: &crate::core::OwnedPackage,
    ) -> Result<()> {
        let (target, location) = match target {
            FrameTarget::Insert(at) => (None, Some(at)),
            FrameTarget::Existing(id) => (Some(id), None),
        };
        let child = target.map(|id| node(body, id)).transpose()?;
        let frame = child
            .and_then(Node::parent)
            .filter(|n| n.kind() == Kind::Frame);
        if child.is_some_and(|n| !matches!(n.kind(), Kind::Image | Kind::TextBox))
            || child.is_some() && frame.is_none()
        {
            return Err(invalid("missing picture or text box frame"));
        }
        let p = body.prefixes();
        let mut attrs = Vec::new();
        let mut style = Vec::new();
        for (key, value) in update.properties {
            let (ns, local) = key.name();
            xml::check_text(&value, local)?;
            if key.graphic() {
                style.push((ns, local, Some(value)));
            } else {
                if key == FrameProperty::Anchor && value == "as-char" {
                    attrs.push((Ns::Svg, "y", None));
                }
                if matches!(key, FrameProperty::Width | FrameProperty::Height) && frame.is_some() {
                    attrs.push((
                        Ns::Style,
                        if key == FrameProperty::Width {
                            "rel-width"
                        } else {
                            "rel-height"
                        },
                        None,
                    ));
                }
                attrs.push((ns, local, Some(value)));
            }
        }
        if !style.is_empty() {
            // Writer imports an automatic graphic style without a parent
            // as a drawing shape, even when the frame contains an image.
            let base = frame.and_then(Node::style_name);
            let picture = update.picture.is_some()
                || update.existing.is_some()
                || child.is_some_and(|c| c.kind() == Kind::Image);
            let parent = base
                .as_deref()
                .unwrap_or(if picture { "Graphics" } else { "Frame" });
            let name = self
                .styles
                .table_style(body, "graphic", Some(parent), &style)?;
            attrs.push((Ns::Draw, "style-name", Some(name)));
        }
        let draw = p.prefix(Ns::Draw);
        let svg = p.prefix(Ns::Svg);
        let mut desc = String::new();
        if let Some(alt) = &update.alt {
            xml::check_text(alt, "alternative text")?;
            tag(&mut desc, "<", svg, "desc>");
            xml::escape_into(&mut desc, alt);
            tag(&mut desc, "</", svg, "desc>");
        }
        let image = if let Some(path) = update.existing {
            Some(self.reuse_picture(source, body, &path)?)
        } else {
            update
                .picture
                .map(|bytes| self.stage_picture(source, body, bytes, child))
                .transpose()?
        };
        if let Some(frame) = frame {
            if !attrs.is_empty() {
                self.claim(body, frame.id(), start_tag_range(frame), Claim::StartTag)?;
                self.edit_mut(frame.id()).attributes.extend(attrs);
            }
            if let Some(alt) = update.alt.as_deref() {
                if let Some(range) = frame.description() {
                    let old = &body.content()[range.clone()];
                    let open = xml::tag_end(old.as_bytes(), 0)
                        .ok_or_else(|| invalid("invalid frame description"))?;
                    let mut replacement = super::open_form(&old[..open]);
                    xml::escape_into(&mut replacement, alt);
                    replacement.push_str("</");
                    replacement.push_str(xml::tag_name(old));
                    replacement.push('>');
                    self.fields.push((range, replacement));
                } else {
                    let at = frame.content_range().end;
                    self.fields.push((at..at, desc));
                }
            }
            if let (Some(child), Some(text)) = (child, update.text) {
                self.set_text(body, child.id(), text)?;
            }
            return Ok(());
        }
        let location = location.ok_or_else(|| invalid("missing frame insertion location"))?;
        let parent = node(body, location.parent)?;
        if !super::admits(parent.kind(), Kind::Frame) {
            return Err(invalid("a frame requires a paragraph"));
        }
        let mut out = String::new();
        tag(&mut out, "<", draw, "frame");
        for ns in [Ns::Draw, Ns::Svg, Ns::Xlink] {
            if !p.is_bound(ns) {
                tag(&mut out, " ", "xmlns", p.prefix(ns));
                out.push_str("=\"");
                out.push_str(ns.uri());
                out.push('"');
            }
        }
        for (ns, local, value) in &attrs {
            if let Some(value) = value {
                push_attribute(&mut out, p, *ns, local, value);
            }
        }
        out.push('>');
        if let Some(image) = image {
            out.push_str(&image);
        } else {
            let text = update.text.as_deref().unwrap_or_default();
            xml::check_text(text, "text box")?;
            tag(&mut out, "<", draw, "text-box>");
            for line in text.split('\n') {
                render_paragraph(&mut out, p, None, line);
            }
            tag(&mut out, "</", draw, "text-box>");
        }
        out.push_str(&desc);
        tag(&mut out, "</", draw, "frame>");
        self.place(body, parent, location.placement, Fragment::Markup(out))
    }
}

#[doc(hidden)]
pub enum FrameTarget {
    Insert(Location),
    Existing(NodeId),
}

pub(super) fn publish(media: Option<Box<Pictures>>, bytes: Vec<u8>) -> Result<Vec<u8>> {
    if let Some(media) = media {
        media.publish(bytes)
    } else {
        Ok(bytes)
    }
}

impl Node<'_> {
    #[doc(hidden)]
    pub fn has_embedded_object(self) -> bool {
        let content = &self.body.content()[self.content_range()];
        content.contains(":object")
            && direct_children(content).is_ok_and(|children| {
                children.iter().any(|(name, _)| {
                    matches!(
                        self.body.prefixes().resolve(name.as_bytes()),
                        Some((Ns::Draw, b"object" | b"object-ole"))
                    )
                })
            })
    }

    pub(crate) fn object_paths(self) -> Result<Vec<(String, bool)>> {
        let content = &self.body.content()[self.content_range()];
        let p = self.body.prefixes();
        let mut paths = Vec::new();
        let mut object = false;
        let ambiguous = || {
            litchi_core::Error::Unsupported(
            "this ODT frame contains other content. Separate the objects in Writer before removing one".into(),
        )
        };
        for (name, range) in direct_children(content)? {
            let preview = match p.resolve(name.as_bytes()) {
                Some((Ns::Svg, b"title" | b"desc")) => continue,
                Some((Ns::Draw, b"image")) => true,
                Some((Ns::Draw, b"object" | b"object-ole")) if !object => {
                    object = true;
                    false
                },
                _ => return Err(ambiguous()),
            };
            let child = &content[range];
            let end = xml::tag_end(child.as_bytes(), 0).ok_or_else(ambiguous)?;
            if let Some(href) = xml::attribute(&child[..end], p, Ns::Xlink, "href") {
                paths.push((href.into_owned(), preview));
            } else if !preview {
                return Err(ambiguous());
            }
        }
        if !object {
            return Err(ambiguous());
        }
        Ok(paths)
    }
}
