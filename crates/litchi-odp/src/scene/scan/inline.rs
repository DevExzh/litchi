//! Scan styled runs, links, fields and explicit whitespace.
use super::{
    Child, Frame, MAX_SPACES, Projection, RunBuilder, Scanner, TEXT_NS, XLINK_NS, invalid,
    is_opaque, push_text_item,
};
use crate::scene::{Run, RunKind, WrappedInline};
use litchi_core::Result;
use quick_xml::events::BytesStart;

#[derive(Debug, Clone, PartialEq, Eq)]
pub(in crate::scene) struct Inline {
    pub(in crate::scene) source: std::ops::Range<usize>,
    pub(in crate::scene) display: std::ops::Range<usize>,
    pub(in crate::scene) kind: InlineKind,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(in crate::scene) enum InlineKind {
    Field,
    Link,
    Note,
    Tab,
    Break,
    Other,
}

impl super::ParagraphBuilder {
    pub(super) fn close_object(&mut self, end: usize) {
        self.object_depth = None;
        if let Some(object) = self.objects.last_mut() {
            object.source.end = end;
            object.display.end = self.text.value.len().max(object.display.start);
        }
    }
}

impl Projection {
    // Plain text with single interior spaces needs the same bytes in the
    // paragraph and run, even when their preceding whitespace differs.
    pub(super) fn push_pair(&mut self, run: &mut Self, text: &str) {
        let mut space = true;
        for byte in text.bytes() {
            match byte {
                b'!'..=b'~' => space = false,
                b' ' if !space => space = true,
                _ => {
                    space = true;
                    break;
                },
            }
        }
        if space {
            self.push_text(text);
            run.push_text(text);
        } else {
            self.flush();
            run.flush();
            self.value.push_str(text);
            run.value.push_str(text);
        }
    }
}

#[derive(Default)]
struct Link {
    href: Option<std::sync::Arc<str>>,
    style: Option<String>,
    title: Option<std::ops::Range<usize>>,
}

impl Scanner<'_> {
    // One pass for the displayed properties. Names and edit-specific
    // namespace bindings are resolved only when rewriting the link.
    fn read_link(&mut self, tag: &BytesStart<'_>, start: usize) -> Result<Link> {
        let mut link = Link::default();
        for attr in tag.attributes() {
            let attr = attr.map_err(|e| invalid(e.to_string()))?;
            if attr.key.as_ref().ends_with(b":type") {
                continue;
            }
            let (uri, local) = self.reader.resolver().resolve_attribute(attr.key);
            match (super::namespace(&uri), local.as_ref()) {
                (Some(XLINK_NS), b"href") => {
                    let value = attr
                        .decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            self.reader.decoder(),
                        )
                        .map_err(|e| invalid(e.to_string()))?;
                    if self.last_href.as_deref() != Some(value.as_ref()) {
                        self.last_href = Some(std::sync::Arc::from(value.as_ref()));
                    }
                    link.href = self.last_href.clone();
                },
                (Some(TEXT_NS), b"style-name") => {
                    link.style = Some(
                        attr.decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            self.reader.decoder(),
                        )
                        .map_err(|e| invalid(e.to_string()))?
                        .into_owned(),
                    );
                },
                (Some(super::OFFICE_NS), b"title") => {
                    // Attribute values borrowed from a source event start
                    // after the opening '<' and retain their original escapes.
                    let offset = attr.value.as_ptr() as usize - tag.as_ref().as_ptr() as usize;
                    let at = start + 1 + offset;
                    link.title = Some(at..at + attr.value.len());
                },
                _ => {},
            }
        }
        Ok(link)
    }
    pub(super) fn open_run_child(
        &mut self,
        ns: Option<&[u8]>,
        local: &[u8],
        element: &BytesStart<'_>,
        start: usize,
        end: usize,
    ) -> Result<Frame> {
        let link = ns == Some(TEXT_NS) && local == b"a";
        let span = ns == Some(TEXT_NS) && local == b"span";
        let control = self.is_control(ns, local);
        let Link { href, style, title } = if link {
            self.read_link(element, start)?
        } else if span {
            Link {
                style: self.attribute(element, TEXT_NS, b"style-name")?,
                ..Default::default()
            }
        } else {
            Link::default()
        };
        let direct = self.parent() == Some(Frame::Run);
        let field = !(span || link || control || is_opaque(ns, local));
        if field && let Some(paragraph) = self.paragraph.as_mut() {
            paragraph.has_fields = true;
        }
        if let Some(run) = self.paragraph.as_mut().and_then(|p| p.run.as_mut()) {
            run.protected |= !(link || span || control);
            if link {
                if run.kind != RunKind::Span
                    || run.link_depth != 0
                    || href.is_none()
                    || (run.href.is_some() && run.href != href)
                {
                    run.protected = true;
                    run.outside = true;
                } else {
                    run.link_depth = self.frames.len() + 1;
                    if run.href.is_none() {
                        run.href = href;
                        run.title = title;
                    }
                }
            }
            if direct {
                if run.children == 0 {
                    run.child = Some(Child {
                        field,
                        span,
                        start,
                        tag_end: end,
                        content_end: None,
                        end: None,
                        style_name: style.clone(),
                    });
                }
                run.children = run.children.saturating_add(1);
            }
            if let Some(name) = style {
                run.inline_styles.push(crate::scene::NestedStyle {
                    name,
                    tag: start..end,
                });
            }
        }
        if control {
            self.push_control(element, start, end, false)?;
            return Ok(Frame::Control);
        }
        if !(ns == Some(TEXT_NS) && local == b"span") {
            self.note_object(ns, local, start);
        }
        if is_opaque(ns, local) {
            return Ok(Frame::Opaque);
        }
        Ok(Frame::InRun)
    }
    fn note_object(&mut self, ns: Option<&[u8]>, local: &[u8], start: usize) {
        let Some(p) = &mut self.paragraph else { return };
        if p.object_depth.is_some() {
            // Never discard a child hidden by the outer field or link.
            if !matches!((ns, local), (Some(TEXT_NS), b"tab" | b"line-break"))
                && let Some(outer) = p.objects.last_mut()
            {
                outer.kind = InlineKind::Other;
            }
            return;
        }
        let kind = match (ns, local) {
            (Some(TEXT_NS), b"a") => InlineKind::Link,
            (Some(TEXT_NS), b"note") => InlineKind::Note,
            (Some(TEXT_NS), b"tab") => InlineKind::Tab,
            (Some(TEXT_NS), b"line-break") => InlineKind::Break,
            (Some(TEXT_NS), name)
                if crate::scene::change::TEXT_FIELDS
                    .iter()
                    .any(|s| s.as_bytes() == name) =>
            {
                InlineKind::Field
            },
            _ => InlineKind::Other,
        };
        let at = p.text.value.len() + usize::from(p.text.trailing_collapsible_space);
        if p.objects.is_empty() {
            p.objects.reserve_exact(2);
        }
        p.objects.push(Inline {
            source: start..start,
            display: at..at,
            kind,
        });
        p.object_depth = Some(self.frames.len());
    }

    fn is_control(&self, ns: Option<&[u8]>, local: &[u8]) -> bool {
        ns == Some(TEXT_NS) && matches!(local, b"s" | b"tab" | b"line-break")
    }

    fn push_control(
        &mut self,
        element: &BytesStart<'_>,
        start: usize,
        end: usize,
        direct: bool,
    ) -> Result<()> {
        let local = element.local_name();
        let (character, count) = match local.as_ref() {
            b"tab" => ('\t', 1),
            b"line-break" => ('\n', 1),
            _ => {
                let count = self
                    .attribute(element, TEXT_NS, b"c")?
                    .map(|value| {
                        value
                            .trim()
                            .parse::<usize>()
                            .map_err(|_| invalid(format!("invalid text:s count '{value}'")))
                    })
                    .transpose()?
                    .unwrap_or(1);
                if count > MAX_SPACES {
                    return Err(invalid("text:s count exceeds the supported safety limit"));
                }
                (' ', count)
            },
        };
        if character != ' ' {
            self.note_object(Some(TEXT_NS), local.as_ref(), start);
        }
        let Some(paragraph) = &mut self.paragraph else {
            return Ok(());
        };
        if let Some(index) = &mut self.inline {
            let from = index.start(&paragraph.text, count > 0);
            index.pieces.push(super::Piece {
                source: start..end,
                display: from..from + count,
                literal: false,
                edges: (false, false),
            });
        }
        paragraph.text.push_explicit(character, count);
        if direct {
            let plain = paragraph
                .plain
                .get_or_insert_with(|| RunBuilder::new(RunKind::Text, start, start, end));
            plain.content_end = end;
            plain.text.push_explicit(character, count);
        } else if let Some(run) = &mut paragraph.run {
            run.text.push_explicit(character, count);
        }
        Ok(())
    }

    pub(super) fn open_inline(
        &mut self,
        ns: Option<&[u8]>,
        local: &[u8],
        element: &BytesStart<'_>,
        start: usize,
        end: usize,
        empty: bool,
    ) -> Result<Frame> {
        if self.is_control(ns, local) {
            self.push_control(element, start, end, true)?;
            return Ok(Frame::Control);
        }
        self.finish_plain();
        if !(ns == Some(TEXT_NS) && local == b"span") {
            self.note_object(ns, local, start);
        }
        if is_opaque(ns, local) {
            return Ok(Frame::Opaque);
        }
        let (kind, attrs) = if ns == Some(TEXT_NS) && local == b"span" {
            (
                RunKind::Span,
                Link {
                    style: self.attribute(element, TEXT_NS, b"style-name")?,
                    ..Default::default()
                },
            )
        } else if ns == Some(TEXT_NS) && local == b"a" {
            (RunKind::Link, self.read_link(element, start)?)
        } else {
            (RunKind::Field, Link::default())
        };
        if let Some(paragraph) = &mut self.paragraph {
            paragraph.has_fields |= kind == RunKind::Field;
            let mut run = RunBuilder::new(kind, start, end, end);
            run.style_name = attrs.style;
            run.href = attrs.href;
            run.title = attrs.title;
            paragraph.run = Some(run);
        }
        let _ = empty;
        Ok(Frame::Run)
    }

    pub(super) fn finish_plain(&mut self) {
        if let Some(paragraph) = &mut self.paragraph
            && let Some(plain) = paragraph.plain.take()
        {
            push_text_item(
                &mut paragraph.runs,
                Run {
                    kind: RunKind::Text,
                    protected: false,
                    range: plain.start..plain.content_end,
                    content: plain.content_start..plain.content_end,
                    start_tag: plain.start..plain.start,
                    style_name: None,
                    href: None,
                    text: plain.text.finish(),
                    wrapped: None,
                    nested_styles: Box::default(),
                    inner_span: None,
                },
            );
        }
    }

    pub(super) fn close_run(&mut self, content_end: usize, end: usize) {
        if let Some(paragraph) = &mut self.paragraph
            && let Some(mut run) = paragraph.run.take()
        {
            run.content_end = content_end;
            let sole = run.sole_child().map(|child| {
                let child_end = child.end.unwrap_or(child.tag_end);
                (
                    child.field,
                    child.span,
                    child.start..child.tag_end,
                    child.tag_end..child.content_end.unwrap_or(child_end),
                    child.start..child_end,
                    child.style_name.clone(),
                )
            });
            let text = run.text.finish();
            let mut kind = run.kind;
            let mut wrapped = if kind == RunKind::Link {
                Some(WrappedInline::Link {
                    title: run.title.clone(),
                    outer: false,
                })
            } else {
                None
            };
            let mut inner_span = None;
            match sole {
                _ if kind == RunKind::Span && run.href.is_some() && !run.outside => {
                    kind = RunKind::Link;
                    wrapped = Some(WrappedInline::Link {
                        title: run.title,
                        outer: true,
                    });
                    // A directly styled link inside the wrapping span has the
                    // same precedence as the span inside an older link.
                    if let Some((false, false, tag, _, _, Some(name))) = sole {
                        run.inline_styles.remove(0);
                        inner_span = Some((tag, Some(name)));
                    }
                },
                // A span holding one field is that field, formatted.
                Some((true, _, _, content, range, _))
                    if kind == RunKind::Span && !text.is_empty() =>
                {
                    kind = RunKind::Field;
                    wrapped = Some(WrappedInline::Field { range, content });
                },
                // A link holding one span carries that span's
                // formatting.
                Some((_, true, tag, _, _, style)) if kind == RunKind::Link => {
                    // The link's sole span is already part of the projected chain.
                    if style.is_some() {
                        run.inline_styles.remove(0);
                    }
                    inner_span = Some((tag, style));
                },
                _ => {},
            }
            let tag_end = if run.content_start > run.start {
                run.content_start
            } else {
                end
            };
            if kind != RunKind::Field || !text.is_empty() {
                push_text_item(
                    &mut paragraph.runs,
                    Run {
                        kind,
                        protected: run.protected || (kind != RunKind::Link && run.href.is_some()),
                        range: run.start..end,
                        content: run.content_start..run.content_end.max(run.content_start),
                        start_tag: run.start..tag_end,
                        style_name: run.style_name,
                        href: if kind == RunKind::Link {
                            run.href
                        } else {
                            None
                        },
                        text,
                        wrapped,
                        nested_styles: run.inline_styles.into_boxed_slice(),
                        inner_span,
                    },
                );
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::Projection;

    #[test]
    fn paired_text_preserves_independent_whitespace_state() {
        for text in [
            "",
            "A",
            "a b c",
            "a  b",
            "a ",
            " a",
            "\ta",
            "a\nb",
            "日\u{3000}本",
        ] {
            for (left, right) in [("", ""), ("a ", "b"), ("a", "b ")] {
                let mut paragraph = Projection::default();
                let mut run = Projection::default();
                paragraph.push_text(left);
                run.push_text(right);
                paragraph.push_pair(&mut run, text);
                for (mut actual, start) in [(paragraph, left), (run, right)] {
                    actual.push_text(" end");
                    let mut expected = Projection::default();
                    expected.push_text(start);
                    expected.push_text(text);
                    expected.push_text(" end");
                    assert_eq!(actual.finish(), expected.finish());
                }
            }
        }
    }
}
