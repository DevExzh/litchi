//! An Impress hyperlink holds character data only. Spans enclose the link,
//! and ODF whitespace controls separate consecutive pieces of one target.
use super::{
    Fragment, Planner, Result, StartTag, StoryRef, encode, escape_attribute, missing, unsupported,
};
use crate::scene::{
    Run, RunKind,
    parts::{link_title, raw_attributes, unescape},
};
use quick_xml::{Reader, events::Event};
mod pieces;
use pieces::rewrite_pieces;

impl Run {
    /// Whether this run can be linked or its link rewritten without dropping inline objects.
    #[must_use]
    pub fn accepts_link_edit(&self) -> bool {
        !self.protected
    }
}

pub(super) struct Edit<'a> {
    pub(super) run: &'a Run,
    pub(super) inner_styles: Vec<String>,
    href: Option<&'a str>,
    title: Option<Option<&'a str>>,
    pub(super) pieces: Vec<(usize, &'a str)>,
    pub(super) replacement: Option<&'a str>,
    pub(super) style: Option<String>,
}

impl<'a> Planner<'a> {
    pub(super) fn link_edit(&mut self, run: &'a Run) -> Result<&mut Edit<'a>> {
        if !run.accepts_link_edit() {
            return Err(unsupported("an ODP hyperlink cannot move embedded objects"));
        }
        Ok(self.links.entry(run.range.start).or_insert(Edit {
            run,
            inner_styles: Vec::new(),
            href: run.href(),
            title: None,
            pieces: Vec::new(),
            replacement: None,
            style: None,
        }))
    }

    pub(super) fn link_run(
        &mut self,
        story: &StoryRef,
        paragraph: usize,
        run: usize,
        href: Option<&'a str>,
        title: Option<Option<&'a str>>,
        add: bool,
    ) -> Result<()> {
        let selected = self
            .paragraph(story, paragraph)?
            .runs
            .get(run)
            .ok_or_else(|| missing("run"))?;
        if add {
            if !matches!(selected.kind, RunKind::Span | RunKind::Text) {
                return Err(unsupported(
                    "only a plain-text or span ODP run can become a hyperlink",
                ));
            }
        } else if selected.kind != RunKind::Link {
            return Err(unsupported("the ODP run is not a hyperlink"));
        } else if selected.href() == href
            && href.is_some()
            && title.is_none_or(|t| link_title(self.xml, selected).as_deref() == t)
        {
            return Ok(());
        }
        let edit = self.link_edit(selected)?;
        edit.href = href;
        edit.title = title;
        Ok(())
    }

    pub(super) fn finish_links(&mut self) -> Result<()> {
        for edit in std::mem::take(&mut self.links).into_values() {
            let text = self.text_prefix()?;
            let run = edit.run;
            let raw = if run.kind == RunKind::Link {
                let tag = run
                    .wrapped
                    .as_ref()
                    .map_or(&run.start_tag, |link| &link.start_tag);
                &self.xml[tag.clone()]
            } else {
                ""
            };
            let link = if raw.is_empty() {
                None
            } else {
                Some(StartTag::parse(raw)?)
            };
            let mut updates = Vec::new();
            let keys = run.link_keys.as_deref();
            if let Some(key) = keys.and_then(|k| k[1].as_ref()) {
                updates.push((key.to_owned(), None));
            }
            if let Some(href) = edit.href {
                let key = keys.and_then(|k| k[0].as_deref());
                if key.is_none() {
                    updates.push((
                        "xmlns:xlink".into(),
                        Some("http://www.w3.org/1999/xlink".into()),
                    ));
                    updates.push(("xlink:type".into(), Some("simple".into())));
                }
                updates.push((key.unwrap_or("xlink:href").into(), Some(href.into())));
                if let Some(title) = edit.title {
                    let key = keys.and_then(|k| k[2].as_deref());
                    if key.is_none() && title.is_some() {
                        updates.push((
                            "xmlns:office".into(),
                            Some(litchi_odf_common::namespace::OFFICENS.into()),
                        ));
                    }
                    updates.push((
                        key.unwrap_or("office:title").into(),
                        title.map(str::to_owned),
                    ));
                }
            }
            let fresh = format!("<{text}:a>");
            let tag = link.unwrap_or(StartTag::parse(&fresh)?);
            let mut writer = Pieces::new(&tag, &updates, edit.href.is_some());
            writer.styles = edit.inner_styles.into_iter();
            let mut body = &self.xml[run.content.clone()];
            let (span_raw, span_style) = if run.kind == RunKind::Span || run.wrapped.is_some() {
                (&self.xml[run.start_tag.clone()], run.style_name())
            } else if let Some((span, style)) = &run.inner_span {
                let rest = &self.xml[span.end..run.content.end];
                body = &rest[..rest.rfind("</").unwrap_or(0)];
                (&self.xml[span.clone()], style.as_deref())
            } else {
                ("", None)
            };
            let mut outer = if span_raw.is_empty() {
                None
            } else {
                Some(StartTag::parse(span_raw)?)
            };
            let style = edit
                .style
                .as_deref()
                .or(run.link_text_style_name())
                .or(run.style_name());
            let mut attrs = Vec::new();
            if let Some(style) = style
                && Some(style) != span_style
            {
                let key = if span_style.is_some() {
                    span_key(span_raw, text).unwrap_or_else(|| format!("{text}:style-name"))
                } else {
                    format!("{text}:style-name")
                };
                attrs.push((key, Some(style.to_owned())));
            }
            // Bindings local to an old text:a used to be in scope for its
            // children. Retain them on the promoted span, also on unlink.
            if !raw.is_empty() && (outer.is_some() || body.contains('<')) {
                for (k, v) in raw_attributes(&raw.as_bytes()[1..]) {
                    if (k.starts_with(b"xmlns:") || k == b"xmlns")
                        && !span_raw
                            .get(1..)
                            .is_some_and(|s| raw_attributes(s.as_bytes()).any(|(key, _)| key == k))
                    {
                        attrs.push((unescape(k), Some(unescape(v))));
                    }
                }
            }
            let span = format!("<{text}:span>");
            let replacement = edit.replacement.map(|s| encode(text, s)).transpose()?;
            if outer.is_none()
                && (style.is_some()
                    || body.contains('<')
                    || replacement.as_ref().is_some_and(|r| !r.plain))
            {
                outer = Some(StartTag::parse(&span)?);
            }
            let mut out = String::new();
            if let Some(outer) = &outer {
                if attrs.is_empty()
                    && !span_raw.is_empty()
                    && !span_raw.ends_with("/>")
                    && compact_end(span_raw)
                {
                    out.push_str(span_raw);
                } else {
                    out.push_str(&outer.write(&attrs, false, false));
                }
            }
            let rewritten;
            if !edit.pieces.is_empty() {
                rewritten = rewrite_pieces(body, text, &edit.pieces)?;
                body = &rewritten;
            }
            writer.emit(
                &mut out,
                body,
                text,
                replacement.as_ref().map(|e| e.markup.as_str()),
            )?;
            if let Some(outer) = outer {
                out.push_str(&format!("</{}>", outer.name));
            }
            let fragment = if out.is_empty() {
                Fragment::Delete
            } else if !out.contains('<') {
                Fragment::Text(out)
            } else {
                Fragment::Markup(out)
            };
            self.push(run.range.clone(), fragment);
        }
        Ok(())
    }
}

fn compact_end(raw: &str) -> bool {
    let end = raw.strip_suffix("/>").unwrap_or(&raw[..raw.len() - 1]);
    !end.ends_with(char::is_whitespace)
}

// Prefer a locally declared or document text prefix over look-alike
// extension attributes. An inherited alias can also name the style.
fn span_key(raw: &str, text: &str) -> Option<String> {
    let attrs = &raw.as_bytes()[1..];
    let mut inherited = None;
    for (k, _) in raw_attributes(attrs) {
        let Some(prefix) = k.strip_suffix(b":style-name") else {
            continue;
        };
        if let Some((_, ns)) =
            raw_attributes(attrs).find(|(name, _)| name.strip_prefix(b"xmlns:") == Some(prefix))
        {
            if ns == crate::scene::scan::TEXT_NS {
                return Some(unescape(k));
            }
        } else if prefix == text.as_bytes() {
            return Some(unescape(k));
        } else {
            inherited = Some(unescape(k));
        }
    }
    inherited
}

struct Pieces {
    open: String,
    more: String,
    close: String,
    first: bool,
    styles: std::vec::IntoIter<String>,
}
impl Pieces {
    fn new(tag: &StartTag<'_>, attrs: &[(String, Option<String>)], linked: bool) -> Self {
        if !linked {
            return Self {
                open: String::new(),
                more: String::new(),
                close: String::new(),
                first: true,
                styles: Default::default(),
            };
        }
        Self {
            open: tag.write(attrs, false, false),
            more: tag.write(attrs, false, true),
            close: format!("</{}>", tag.name),
            first: true,
            styles: Default::default(),
        }
    }
    fn text(&mut self, out: &mut String, text: &str) -> Result<()> {
        // Every control can require another copy of a long URL.
        if out.len() + self.open.len() + text.len() + self.close.len()
            > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES
        {
            return Err(super::invalid(
                "linked text exceeds the ODP content size limit",
            ));
        }
        out.push_str(if self.first { &self.open } else { &self.more });
        self.first = false;
        out.push_str(text);
        out.push_str(&self.close);
        Ok(())
    }
    fn emit(
        &mut self,
        out: &mut String,
        body: &str,
        prefix: &str,
        mut new_text: Option<&str>,
    ) -> Result<()> {
        let replacing = new_text.is_some();
        let mut reader = Reader::from_str(body);
        let mut cursor = 0;
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader
                .read_event()
                .map_err(|e| super::invalid(e.to_string()))?;
            if matches!(event, Event::Text(_) | Event::GeneralRef(_)) {
                continue;
            }
            if start > cursor {
                if let Some(value) = new_text.take() {
                    self.emit(out, value, prefix, None)?;
                } else if !replacing {
                    let chunk = &body[cursor..start];
                    if chunk.trim().is_empty() {
                        // Literal inter-element whitespace collapses to a
                        // single space. Impress ignores an all-space link.
                        if !self.first && start < body.len() {
                            out.push_str(&format!("<{prefix}:s/>"));
                        }
                    } else {
                        self.text(out, chunk)?;
                    }
                }
            }
            cursor = reader.buffer_position() as usize;
            match event {
                Event::Start(ref e) | Event::Empty(ref e) => {
                    if e.local_name().as_ref() != b"a"
                        && (!replacing || e.local_name().as_ref() == b"span")
                    {
                        let tag = &body[start..cursor];
                        let update = if self.styles.len() > 0 {
                            span_key(tag, "text")
                                .and_then(|key| self.styles.next().map(|name| (key, Some(name))))
                        } else {
                            None
                        };
                        if update.is_none() && compact_end(tag) {
                            out.push_str(tag);
                        } else {
                            out.push_str(&StartTag::parse(tag)?.write(
                                update.as_slice(),
                                matches!(event, Event::Empty(_)),
                                false,
                            ));
                        }
                    }
                },
                Event::End(ref e)
                    if e.local_name().as_ref() == b"a"
                        || (replacing && e.local_name().as_ref() != b"span") => {},
                Event::CData(_) if replacing => {},
                Event::Eof => break,
                Event::CData(_) => self.text(out, &body[start..cursor])?,
                _ => out.push_str(&body[start..cursor]),
            }
        }
        if let Some(value) = new_text {
            self.emit(out, value, prefix, None)?;
        } else if self.first {
            self.text(out, "")?;
        }
        Ok(())
    }
}

pub(crate) fn linked_text(out: &mut String, text: &str, href: &str) -> Result<()> {
    let raw = format!(
        r#"<text:a xlink:type="simple" xlink:href="{}">"#,
        escape_attribute(href)
    );
    Pieces::new(&StartTag::parse(&raw)?, &[], true).emit(
        out,
        &encode("text", text)?.markup,
        "text",
        None,
    )
}
