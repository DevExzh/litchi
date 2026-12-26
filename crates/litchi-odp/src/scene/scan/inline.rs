//! Scan styled runs, links, fields and explicit whitespace.
use super::{
    Child, Frame, MAX_SPACES, Projection, RunBuilder, Scanner, TEXT_NS, XLINK_NS, invalid,
    is_opaque, push_text_item,
};
use crate::scene::{Run, RunKind, WrappedInline};
use litchi_core::Result;
use quick_xml::events::BytesStart;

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
            self.value.push_str(text);
            run.value.push_str(text);
            self.trailing_collapsible_space = false;
            run.trailing_collapsible_space = false;
        }
    }
}

impl Scanner<'_> {
    // Remember the actual qualified names while the reader still has all
    // inherited bindings. A producer may also use extension attributes
    // with the same local names.
    fn link_keys(&self, element: &BytesStart<'_>) -> Result<Box<[Option<String>; 3]>> {
        let mut keys = Box::new([None, None, None]);
        for attr in element.attributes() {
            let attr = attr.map_err(|e| invalid(e.to_string()))?;
            let (uri, local) = self.reader.resolver().resolve_attribute(attr.key);
            let i = match (super::namespace(&uri), local.as_ref()) {
                (Some(XLINK_NS), b"href") => 0,
                (Some(TEXT_NS), b"style-name") => 1,
                (Some(super::OFFICE_NS), b"title") => 2,
                _ => continue,
            };
            keys[i] = Some(String::from_utf8_lossy(attr.key.as_ref()).into_owned());
        }
        Ok(keys)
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
        let keys = if link {
            Some(self.link_keys(element)?)
        } else {
            None
        };
        let href = if link {
            self.attribute(element, XLINK_NS, b"href")?
        } else {
            None
        };
        let style = if span || link {
            self.attribute(element, TEXT_NS, b"style-name")?
        } else {
            None
        };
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
                    run.href = href;
                    run.link_keys = keys;
                    run.first_link.get_or_insert(WrappedInline {
                        range: start..0,
                        start_tag: start..end,
                        content: end..end,
                    });
                }
            }
            if let Some(name) = style {
                run.inline_styles.push(name);
            }
        }
        if self.parent() == Some(Frame::Run) {
            self.note_run_child(ns, local, element, start, end)?;
        }
        if control {
            self.push_control(element, start, end, false)?;
            return Ok(Frame::InRun);
        }
        if !(ns == Some(TEXT_NS) && local == b"span") {
            self.note_object(element, start);
        }
        if is_opaque(ns, local) {
            return Ok(Frame::Opaque);
        }
        Ok(Frame::InRun)
    }
    fn note_run_child(
        &mut self,
        ns: Option<&[u8]>,
        local: &[u8],
        element: &BytesStart<'_>,
        start: usize,
        end: usize,
    ) -> Result<()> {
        let span = ns == Some(TEXT_NS) && local == b"span";
        let link = ns == Some(TEXT_NS) && local == b"a";
        let field = !(span || link || self.is_control(ns, local) || is_opaque(ns, local));
        let style_name = if span || link {
            self.attribute(element, TEXT_NS, b"style-name")?
        } else {
            None
        };
        if let Some(run) = self
            .paragraph
            .as_mut()
            .and_then(|paragraph| paragraph.run.as_mut())
        {
            if run.children == 0 {
                run.child = Some(Child {
                    field,
                    span,
                    start,
                    tag_end: end,
                    content_end: None,
                    end: None,
                    style_name,
                });
            }
            run.children = run.children.saturating_add(1);
        }
        Ok(())
    }

    /// Record inline content of the open paragraph that is not text: a
    /// frame, a note, an annotation, a field or a hyperlink.
    fn note_object(&mut self, element: &BytesStart<'_>, start: usize) {
        if let Some(paragraph) = &mut self.paragraph
            && paragraph.objects.len() < 8
        {
            let name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
            paragraph.objects.push((start, name));
        }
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
        let Some(paragraph) = &mut self.paragraph else {
            return Ok(());
        };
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
            return Ok(Frame::InRun);
        }
        self.finish_plain();
        if !(ns == Some(TEXT_NS) && local == b"span") {
            self.note_object(element, start);
        }
        if is_opaque(ns, local) {
            return Ok(Frame::Opaque);
        }
        let (kind, style_name, href) = if ns == Some(TEXT_NS) && local == b"span" {
            (
                RunKind::Span,
                self.attribute(element, TEXT_NS, b"style-name")?,
                None,
            )
        } else if ns == Some(TEXT_NS) && local == b"a" {
            (
                RunKind::Link,
                self.attribute(element, TEXT_NS, b"style-name")?,
                self.attribute(element, XLINK_NS, b"href")?,
            )
        } else {
            (RunKind::Field, None, None)
        };
        let keys = if kind == RunKind::Link {
            Some(self.link_keys(element)?)
        } else {
            None
        };
        if let Some(paragraph) = &mut self.paragraph {
            let mut run = RunBuilder::new(kind, start, end, end);
            run.style_name = style_name;
            run.link_keys = keys;
            run.href = href;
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
                    link_keys: None,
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
            let mut wrapped = None;
            let mut inner_span = None;
            match sole {
                _ if kind == RunKind::Span && run.href.is_some() && !run.outside => {
                    kind = RunKind::Link;
                    wrapped = run.first_link;
                    // A directly styled link inside the wrapping span has the
                    // same precedence as the span inside an older link.
                    if let Some((false, false, tag, _, _, Some(name))) = sole {
                        run.inline_styles.remove(0);
                        inner_span = Some((tag, Some(name)));
                    }
                },
                // A span holding one field is that field, formatted.
                Some((true, _, tag, content, range, _))
                    if kind == RunKind::Span && !text.is_empty() =>
                {
                    kind = RunKind::Field;
                    wrapped = Some(WrappedInline {
                        range,
                        start_tag: tag,
                        content,
                    });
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
                        link_keys: run.link_keys,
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
