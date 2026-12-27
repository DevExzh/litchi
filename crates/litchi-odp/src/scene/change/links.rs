//! An Impress hyperlink holds character data only. Spans enclose the link,
//! and ODF whitespace controls separate consecutive pieces of one target.
use super::{
    Fragment, Planner, Result, StartTag, StoryRef, encode, escape_attribute, missing, unsupported,
};
use crate::attributes::{Bindings, Cursor};
use crate::scene::{
    Run, RunKind,
    parts::{raw_attributes, unescape},
};
use litchi_odf_common::namespace::{OFFICENS, TEXTNS, XLINKNS};
use quick_xml::{Reader, events::Event};
mod pieces;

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
        } else if selected.href() == href && href.is_some() && title.is_none() {
            return Ok(());
        }
        let edit = self.link_edit(selected)?;
        edit.href = href;
        edit.title = title;
        Ok(())
    }

    pub(super) fn finish_links(&mut self) -> Result<()> {
        if self.links.is_empty() {
            return Ok(());
        }
        let mut cursor = Cursor::new(self.xml);
        let mut edits: Vec<_> = std::mem::take(&mut self.links).into_values().collect();
        edits.sort_unstable_by_key(|e| e.run.range.start);
        for edit in edits {
            let run = edit.run;
            let text = self.text_prefix()?;
            // A match addresses the paragraph projection. In particular a
            // whitespace-only run can contribute a visible space even when
            // its own trimmed text equals the requested empty replacement.
            if !edit.pieces.is_empty()
                && (run.kind != RunKind::Link
                    || (!self.xml[run.content.clone()].contains('<')
                        && edit.pieces.iter().all(|(_, s)| {
                            !s.starts_with(' ')
                                && !s.ends_with(' ')
                                && !s.contains(['\t', '\n', '\r'])
                                && !s.contains("  ")
                        })))
            {
                let scope = cursor.before(run.content.start)?;
                let prefix = scope.prefix_for(TEXTNS).unwrap_or(text);
                self.replace_pieces(run, prefix, &edit.pieces)?;
                continue;
            }
            let mut scope = cursor.before(run.range.start)?;
            let outer_link = matches!(
                run.wrapped,
                Some(crate::scene::WrappedInline::Link { outer: true, .. })
            );
            let direct = run.kind == RunKind::Link && !outer_link;
            let raw = if direct {
                &self.xml[run.start_tag.clone()]
            } else {
                ""
            };
            if direct {
                scope.enter(raw);
            }
            let mut writer = Pieces::default();
            let mut target = Target {
                href: edit.href,
                title: edit.title,
                changed: edit.href != run.href()
                    || edit.style.is_some()
                    || edit.replacement.is_some()
                    || !edit.pieces.is_empty(),
            };
            if direct {
                writer.begin(&mut target, &scope, raw)?;
                if let Some(end) = self
                    .xml
                    .get(run.content.end..run.range.end)
                    .filter(|s| target.href.is_some() && s.starts_with("</"))
                {
                    writer.close = end.to_owned();
                }
            } else if run.kind != RunKind::Link {
                let fresh = format!(r#"<{text}:a xmlns:xlink="{XLINKNS}" xlink:type="simple">"#);
                let mut local = Bindings(vec![(text, TEXTNS)]);
                local.enter(&fresh);
                writer.begin(&mut target, &local, &fresh)?;
            }
            // Inline anchor styles must move to spans even if this edit
            // changes only a URL or a piece of the visible text.
            writer.styles = if edit.inner_styles.is_empty() {
                run.nested_styles.iter()
            } else {
                edit.inner_styles.iter()
            };
            let mut body = &self.xml[run.content.clone()];
            let (span_raw, span_style, span_end) = if run.kind == RunKind::Span || outer_link {
                (
                    &self.xml[run.start_tag.clone()],
                    run.style_name(),
                    &self.xml[run.content.end..run.range.end],
                )
            } else if let Some((span, style)) = &run.inner_span {
                let rest = &self.xml[span.end..run.content.end];
                body = &rest[..rest.rfind("</").unwrap_or(0)];
                (
                    &self.xml[span.clone()],
                    style.as_deref(),
                    &rest[body.len()..],
                )
            } else {
                ("", None, "")
            };
            if !span_raw.is_empty() {
                scope.enter(span_raw);
            }
            let style = edit
                .style
                .as_deref()
                .or(run.link_text_style_name())
                .or(run.style_name());
            let replacement = edit.replacement.map(|s| encode(text, s)).transpose()?;
            let mut out = String::new();
            let wrap = !span_raw.is_empty()
                || !edit.pieces.is_empty()
                || style.is_some()
                || body.contains('<')
                || replacement.as_ref().is_some_and(|r| !r.plain);
            let span_name = if span_raw.is_empty() {
                if direct {
                    span_for(raw)?
                } else {
                    format!("{text}:span")
                }
            } else {
                StartTag::parse(span_raw)?.name.to_owned()
            };
            if wrap {
                out = if span_raw.is_empty() {
                    format!("<{span_name}>")
                } else {
                    super::open_tag(span_raw)?
                };
                carry_bindings(raw, span_raw, &mut out);
                if let Some(style) = style
                    && Some(style) != span_style
                {
                    scope.set(&mut out, TEXTNS, text, "style-name", Some(style));
                }
            }
            let rewritten;
            if !edit.pieces.is_empty() {
                rewritten = self.rewrite_pieces(run, body, text, &edit.pieces)?;
                body = &rewritten;
            }
            writer.emit(
                &mut out,
                body,
                text,
                replacement.as_ref().map(|e| e.markup.as_str()),
                &scope,
                &mut target,
            )?;
            if !target.changed {
                continue;
            }
            if wrap {
                if span_end.starts_with("</") {
                    out.push_str(span_end);
                } else {
                    out.push_str(&format!("</{span_name}>"));
                }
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

// An anchor's own name is already bound to the text namespace. The
// document's usual prefix can be shadowed locally by an extension.
fn span_for(anchor: &str) -> Result<String> {
    Ok(StartTag::parse(anchor)?
        .name
        .rsplit_once(':')
        .map_or_else(|| "span".to_owned(), |(p, _)| format!("{p}:span")))
}

fn carry_bindings(link: &str, outer: &str, tag: &mut String) {
    if !link.contains("xmlns") {
        return;
    }
    for (key, value) in raw_attributes(&link.as_bytes()[1..]) {
        if (key.starts_with(b"xmlns:") || key == b"xmlns")
            && !outer
                .get(1..)
                .is_some_and(|s| raw_attributes(s.as_bytes()).any(|(k, _)| k == key))
        {
            tag.insert_str(
                tag.len() - 1,
                &format!(
                    r#" {}="{}""#,
                    unescape(key),
                    escape_attribute(&unescape(value))
                ),
            );
        }
    }
}

struct Target<'a> {
    href: Option<&'a str>,
    title: Option<Option<&'a str>>,
    changed: bool,
}

#[derive(Default)]
struct Pieces<'a> {
    open: String,
    more: String,
    close: String,
    first: bool,
    last_end: usize,
    inherited: Vec<(String, String)>,
    styles: std::slice::Iter<'a, String>,
}
impl Pieces<'_> {
    fn begin(&mut self, target: &mut Target<'_>, scope: &Bindings<'_>, raw: &str) -> Result<()> {
        self.first = true;
        let Some(href) = target.href else {
            return Ok(());
        };
        self.open = super::open_tag(raw)?;
        scope.set(&mut self.open, XLINKNS, "xlink", "href", Some(href));
        if let Some(title) = target.title {
            target.changed |= scope
                .attribute(&self.open, OFFICENS, "title")
                .map(|(_, v)| unescape(v.as_bytes()))
                .as_deref()
                != title;
            scope.set(&mut self.open, OFFICENS, "office", "title", title);
        }
        scope.set(&mut self.open, TEXTNS, "text", "style-name", None);
        self.inherited = scope.inherited(&self.open);
        let tag = StartTag::parse(&self.open)?;
        self.more = tag.write(&[], false, true);
        self.close = format!("</{}>", tag.name);
        Ok(())
    }
    fn text(&mut self, out: &mut String, text: &str, scope: &Bindings<'_>) -> Result<()> {
        // Every control can require another copy of a long URL.
        if out.len() + self.open.len() + text.len() + self.close.len()
            > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES
        {
            return Err(super::invalid(
                "linked text exceeds the ODP content size limit",
            ));
        }
        out.push_str(if self.first { &self.open } else { &self.more });
        for (prefix, uri) in &self.inherited {
            if scope.uri(prefix) != Some(uri.as_str()) {
                let key = if prefix.is_empty() {
                    "xmlns".to_owned()
                } else {
                    format!("xmlns:{prefix}")
                };
                out.insert_str(
                    out.len() - 1,
                    &format!(r#" {key}="{}""#, escape_attribute(uri)),
                );
            }
        }
        self.first = false;
        out.push_str(text);
        self.last_end = out.len();
        out.push_str(&self.close);
        Ok(())
    }
    fn emit(
        &mut self,
        out: &mut String,
        body: &str,
        prefix: &str,
        mut new_text: Option<&str>,
        inherited: &Bindings<'_>,
        target: &mut Target<'_>,
    ) -> Result<()> {
        let mut scope = Bindings(inherited.0.clone());
        let mut marks = Vec::new();
        let mut wrapped = None;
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
                    self.emit(out, value, prefix, None, &scope, target)?;
                } else if !replacing {
                    let chunk = &body[cursor..start];
                    if chunk.trim_matches(crate::scene::scan::xml_space).is_empty()
                        || (chunk.contains('&')
                            && unescape(chunk.as_bytes())
                                .trim_matches(crate::scene::scan::xml_space)
                                .is_empty())
                    {
                        // Keep collapsible whitespace outside the anchor. A
                        // text:s here would force indentation to be visible.
                        out.push_str("&#32;");
                    } else {
                        self.text(out, chunk, &scope)?;
                    }
                }
            }
            cursor = reader.buffer_position() as usize;
            match event {
                Event::Start(ref e) | Event::Empty(ref e) => {
                    let raw = &body[start..cursor];
                    let mark = scope.enter(raw);
                    let empty = matches!(event, Event::Empty(_));
                    let name = e.local_name();
                    let local = name.as_ref();
                    let style = scope.attribute(raw, TEXTNS, "style-name");
                    let derived = style.and_then(|_| self.styles.next());
                    if local == b"a" {
                        self.begin(target, &scope, raw)?;
                        // Mixed content can start with character data. Only a
                        // closing tag as the first markup rules out descendants.
                        let carry = !empty
                            && raw.contains("xmlns")
                            && body[cursor..]
                                .split_once('<')
                                .is_some_and(|(_, rest)| !rest.starts_with('/'));
                        if carry || derived.is_some() {
                            let wrapper = span_for(raw)?;
                            let mut span = format!("<{wrapper}>");
                            carry_bindings(raw, "", &mut span);
                            if let Some(name) = derived {
                                scope.set(&mut span, TEXTNS, prefix, "style-name", Some(name));
                            }
                            out.push_str(&span);
                            wrapped = Some(wrapper);
                        }
                        if empty && !replacing {
                            self.text(out, "", &scope)?;
                        }
                    } else if !replacing || local == b"span" {
                        let mut tag = raw.to_owned();
                        // A newly encoded whitespace control can end up under
                        // a relocated span that rebinds the document prefix.
                        if matches!(local, b"s" | b"tab" | b"line-break")
                            && e.name()
                                .prefix()
                                .is_some_and(|p| p.as_ref() == prefix.as_bytes())
                            && scope.uri(prefix).is_some_and(|uri| uri != TEXTNS)
                        {
                            let at = 1 + e.name().as_ref().len();
                            tag.insert_str(at, &format!(r#" xmlns:{prefix}="{TEXTNS}""#));
                        }
                        if let Some(style) = derived {
                            scope.set(&mut tag, TEXTNS, prefix, "style-name", Some(style));
                        }
                        out.push_str(&tag);
                    }
                    if empty {
                        scope.0.truncate(mark);
                        if local == b"a"
                            && let Some(name) = wrapped.take()
                        {
                            out.push_str(&format!("</{name}>"));
                        }
                    } else {
                        marks.push(mark);
                    }
                },
                Event::End(e) => {
                    scope.0.truncate(marks.pop().unwrap_or(0));
                    if e.local_name().as_ref() == b"a" {
                        // Only the final emitted piece owns the original end tag.
                        if !self.first && target.href.is_some() && self.close != body[start..cursor]
                        {
                            out.replace_range(
                                self.last_end..self.last_end + self.close.len(),
                                &body[start..cursor],
                            );
                        }
                        if let Some(name) = wrapped.take() {
                            out.push_str(&format!("</{name}>"));
                        }
                    } else if !replacing || e.local_name().as_ref() == b"span" {
                        out.push_str(&body[start..cursor]);
                    }
                },
                Event::CData(_) if replacing => {},
                Event::Eof => break,
                Event::CData(_) => self.text(out, &body[start..cursor], &scope)?,
                _ => out.push_str(&body[start..cursor]),
            }
        }
        if let Some(value) = new_text {
            self.emit(out, value, prefix, None, &scope, target)?;
        } else if self.first {
            self.text(out, "", &scope)?;
        }
        Ok(())
    }
}

pub(crate) fn linked_text(out: &mut String, text: &str, href: &str) -> Result<()> {
    let raw = format!(
        r#"<text:a xlink:type="simple" xlink:href="{}">"#,
        escape_attribute(href)
    );
    let mut writer = Pieces::default();
    let scope = Bindings(vec![("xlink", XLINKNS)]);
    let mut target = Target {
        href: Some(href),
        title: None,
        changed: true,
    };
    writer.begin(&mut target, &scope, &raw)?;
    writer.emit(
        out,
        &encode("text", text)?.markup,
        "text",
        None,
        &scope,
        &mut target,
    )
}
