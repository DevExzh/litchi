//! Resolve drawing attributes and start the object's story.
use super::{
    BytesStart, DRAW_NS, FrameContent, Object, ObjectBuilder, ObjectKind, Owner, PRESENTATION_NS,
    Result, SVG_NS, Scanner, StoryBuilder, XML_NS, XmlVersion, invalid, namespace,
};
impl Scanner<'_> {
    pub(super) fn close_page_link(&mut self, end: usize) {
        let Some(page) = &mut self.page else { return };
        let Some((start, first)) = page.link.take() else {
            return;
        };
        if first < page.objects.len() {
            // Keep the outer byte range, including any comments around the
            // drawings. Appends must land outside the click target.
            page.insertion = end;
            let link = std::sync::Arc::new(super::super::PageLink {
                bytes: start..end,
                members: first..page.objects.len(),
            });
            for object in &mut page.objects[first..] {
                object.page_link = Some(link.clone());
            }
        }
    }

    pub(super) fn open_object(
        &mut self,
        kind: ObjectKind,
        owner: Owner,
        element: &BytesStart<'_>,
        start: usize,
        end: usize,
        empty: bool,
    ) -> Result<()> {
        // Cache a bounded prefix of this element's resolved attributes.
        // A lookup that reaches a malformed or oversized list restarts with
        // the original scanner to keep first-match and error precedence.
        let mut cached = [const { None }; 16];
        let mut complete = true;
        for (index, raw) in element.attributes().enumerate() {
            let (Some(slot), Ok(raw)) = (cached.get_mut(index), raw) else {
                complete = false;
                break;
            };
            let (resolved, name) = self.reader.resolver().resolve_attribute(raw.key);
            *slot = Some((resolved, name, raw));
        }
        let attribute = |ns: &[u8], local: &[u8]| -> Result<Option<String>> {
            for entry in &cached {
                let Some((resolved, name, raw)) = entry else {
                    break;
                };
                if name.as_ref() == local && namespace(resolved) == Some(ns) {
                    let value = raw
                        .decoded_and_normalized_value(
                            XmlVersion::Implicit1_0,
                            self.reader.decoder(),
                        )
                        .map_err(|error| {
                            invalid(format!("invalid ODP attribute value: {error}"))
                        })?;
                    return Ok(Some(value.into_owned()));
                }
            }
            if complete {
                Ok(None)
            } else {
                self.attribute(element, ns, local)
            }
        };
        let id = match attribute(DRAW_NS, b"id")? {
            Some(id) => Some(id),
            None => attribute(XML_NS, b"id")?,
        };
        let style_name = match attribute(DRAW_NS, b"style-name")? {
            Some(style) => Some(style),
            None => attribute(PRESENTATION_NS, b"style-name")?,
        };
        let placeholder = attribute(PRESENTATION_NS, b"placeholder")?.map(|value| value == "true");
        let object = Object {
            wrapped: self.parent() == Some(super::Frame::Link),
            page_link: None,
            kind,
            content: FrameContent::None,
            range: start..end,
            start_tag: start..end,
            empty,
            name: attribute(DRAW_NS, b"name")?,
            class: attribute(PRESENTATION_NS, b"class")?,
            placeholder,
            id,
            style_name,
            text_style_name: attribute(DRAW_NS, b"text-style-name")?,
            layer: attribute(DRAW_NS, b"layer")?,
            z_index: attribute(DRAW_NS, b"z-index")?,
            x: attribute(SVG_NS, b"x")?,
            y: attribute(SVG_NS, b"y")?,
            width: attribute(SVG_NS, b"width")?,
            height: attribute(SVG_NS, b"height")?,
            transform: attribute(DRAW_NS, b"transform")?,
            href: None,
            protected_labels: [false; 2],
            title: None,
            description: None,
            story: None,
            table: None,
            children: Vec::new(),
        };
        self.objects.push(ObjectBuilder {
            object,
            owner,
            direct_story: false,
            direct_interrupted: false,
        });
        self.stories.push(StoryBuilder {
            start: None,
            empty: None,
            end,
            insertion: end,
            paragraphs: Vec::new(),
            replaceable: true,
            wrappers: Vec::new(),
        });
        Ok(())
    }
}
