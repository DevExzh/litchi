//! Visible text of indexed nodes, read on demand from the source bytes.

use std::borrow::Cow;

use litchi_core::{Error, Result};
use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};

use super::xml::{Ns, Prefixes, unescape};
use super::{Kind, Node};

/// The largest text one node read returns.
const MAX_TEXT_BYTES: usize = 64 * 1024 * 1024;

pub(super) fn text<'a>(node: Node<'a>) -> Result<Cow<'a, str>> {
    let kind = node.kind();
    let range = node.content_range();
    let content = &node.body.content()[range];
    // Character data without markup, references or collapsible white space
    // is the text itself.
    if is_plain(content) {
        return Ok(Cow::Borrowed(content));
    }
    let mut out = String::new();
    walk(
        node.body.prefixes(),
        kind,
        content,
        &mut out,
        preceding_space(node),
        Some(node),
    )?;
    Ok(Cow::Owned(out))
}

impl Node<'_> {
    /// Visible results between direct runs, with the number of preceding runs.
    /// Check the decoded gaps against the paragraph's complete text so a
    /// repeated label cannot be mistaken for its neighbouring field.
    #[doc(hidden)]
    pub fn field_results(self, mut visible: &str) -> Option<Vec<(usize, String)>> {
        let mut gaps = Vec::new();
        let range = self.content_range();
        let mut at = range.start;
        let mut runs = 0;
        for next in self.children().map(Some).chain([None]) {
            if let Some(child) = next {
                if child.kind() == Kind::Frame {
                    continue;
                }
                if !child.kind().is_run() {
                    return None;
                }
            }
            let end = next.map_or(range.end, |child| child.range().start);
            if at != end {
                let xml = self.body.content().get(at..end)?;
                let mut result = String::new();
                walk(
                    self.body.prefixes(),
                    self.kind(),
                    xml,
                    &mut result,
                    runs == 0,
                    Some(self),
                )
                .ok()?;
                if !result.is_empty() {
                    visible = visible.strip_prefix(&result)?;
                    gaps.push((runs, result));
                }
            }
            if let Some(child) = next {
                visible = visible.strip_prefix(child.text().ok()?.as_ref())?;
                runs += 1;
                at = child.range().end;
            }
        }
        (visible.is_empty() && !gaps.is_empty()).then_some(gaps)
    }
}

pub(super) fn preceding_space(node: Node<'_>) -> bool {
    !matches!(node.kind(), Kind::Text | Kind::Span | Kind::Hyperlink)
        || node.body.data(node.id).preceding_space
}

/// A citation or generated page number separates literal whitespace
/// even when the surrounding text excludes its displayed value.
pub(super) fn separates_spaces(ns: Ns, local: &[u8]) -> bool {
    ns == Ns::Text
        && matches!(
            local,
            b"note" | b"page-number" | b"page-count" | b"soft-page-break"
        )
}

/// The visible text of `content`, markup of a part bound by `prefixes`, read
/// as the content of a `root` node (header and footer regions, shapes and
/// tables of contents).
pub(super) fn text_of(prefixes: &Prefixes, root: Kind, content: &str) -> Result<String> {
    if is_plain(content) {
        return Ok(content.to_owned());
    }
    let mut out = String::new();
    walk(prefixes, root, content, &mut out, true, None)?;
    Ok(out)
}

fn is_plain(content: &str) -> bool {
    let bytes = content.as_bytes();
    if bytes.first() == Some(&b' ') {
        return false;
    }
    !bytes
        .windows(2)
        .any(|pair| pair[0] == b' ' && pair[1] == b' ')
        && !bytes
            .iter()
            .any(|byte| matches!(byte, b'<' | b'&' | b'\t' | b'\n' | b'\r'))
}

/// Whether the element `ns:local` is left out of the text of a `root` node.
pub(super) fn skipped(root: Kind, ns: Ns, local: &[u8], node: Option<Node<'_>>) -> bool {
    match (ns, local) {
        (Ns::Text, b"tracked-changes" | b"ruby-text" | b"note-citation") => true,
        (Ns::Text, b"note") => !matches!(root, Kind::Footnote | Kind::Endnote),
        (Ns::Office, b"annotation") => root != Kind::Annotation,
        (Ns::Office, b"forms" | b"binary-data") => true,
        (Ns::Draw, _) => !matches!(root, Kind::Frame | Kind::TextBox | Kind::Image),
        (Ns::Meta, b"creator-initials") | (Ns::Loext | Ns::Text, b"sender-initials") => {
            root == Kind::Annotation && node.is_none_or(|n| !n.body().has_rebound_prefixes())
        },
        (Ns::Svg, b"title" | b"desc") | (Ns::Dc, _) | (Ns::Meta, b"date-string") => true,
        _ => false,
    }
}

fn walk(
    prefixes: &Prefixes,
    root: Kind,
    content: &str,
    out: &mut String,
    last_space: bool,
    node: Option<Node<'_>>,
) -> Result<()> {
    let mut reader = Reader::from_str(content);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = false;
    let mut state = Walk {
        skip_depth: 0,
        blocks: 0,
        pending_break: false,
        last_space,
    };
    // This is an interior fragment. The first U+FEFF is text even though
    // quick-xml consumes its bytes as a signature.
    if crate::core::private::XmlOffsets::new(content).start() != 0 {
        state.push(out, "\u{feff}");
    }
    loop {
        let event = reader
            .read_event()
            .map_err(|error| Error::InvalidFormat(format!("ODT text markup: {error}")))?;
        let (tag, empty) = match event {
            Event::Start(tag) => (tag, false),
            Event::Empty(tag) => (tag, true),
            Event::End(_) => {
                state.skip_depth = state.skip_depth.saturating_sub(1);
                continue;
            },
            Event::Text(text) => {
                if state.skip_depth == 0 {
                    let raw = std::str::from_utf8(text.as_ref()).map_err(|_error| {
                        Error::InvalidFormat("ODT text is not UTF-8".to_string())
                    })?;
                    let collapsed = collapse(raw, state.last_space);
                    if !collapsed.is_empty() {
                        state.push(out, &collapsed);
                    }
                }
                check_len(out)?;
                continue;
            },
            Event::GeneralRef(reference) => {
                if state.skip_depth == 0 {
                    let raw = std::str::from_utf8(reference.as_ref()).unwrap_or_default();
                    let entity = format!("&{raw};");
                    state.push(out, &unescape(&entity));
                }
                continue;
            },
            Event::CData(data) => {
                if state.skip_depth == 0 {
                    state.push(out, &String::from_utf8_lossy(data.as_ref()));
                }
                check_len(out)?;
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        if state.skip_depth > 0 {
            if !empty {
                state.skip_depth += 1;
            }
            continue;
        }
        let name = tag.name();
        let resolved = prefixes.resolve(name.as_ref());
        if let Some((ns, local)) = resolved
            && separates_spaces(ns, local)
        {
            state.last_space = false;
        }
        match resolved {
            Some((ns, local)) if skipped(root, ns, local, node) => {
                if !empty {
                    state.skip_depth = 1;
                }
            },
            Some((Ns::Text, b"s")) => {
                let count = space_count(prefixes, &tag, reader.decoder());
                state.push(out, &" ".repeat(count));
                // Only adjacent literal whitespace collapses (ODF 1.3 part 3, 6.1.2).
                state.last_space = false;
                check_len(out)?;
            },
            Some((Ns::Text, b"tab")) => state.push(out, "\t"),
            Some((Ns::Text, b"line-break")) => state.push(out, "\n"),
            Some((Ns::Text, b"p" | b"h")) => {
                if state.blocks > 0 {
                    state.pending_break = true;
                }
                state.blocks += 1;
                state.last_space = true;
            },
            _ => {},
        }
    }
    Ok(())
}

struct Walk {
    skip_depth: usize,
    blocks: usize,
    pending_break: bool,
    last_space: bool,
}

impl Walk {
    fn push(&mut self, out: &mut String, text: &str) {
        if self.pending_break {
            out.push('\n');
            self.pending_break = false;
        }
        out.push_str(text);
        if let Some(last) = text.chars().last() {
            self.last_space = last == ' ';
        }
    }
}

pub(super) fn space_count(
    prefixes: &Prefixes,
    tag: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
) -> usize {
    tag.attributes()
        .flatten()
        .find(|a| prefixes.is(a.key.as_ref(), Ns::Text, "c"))
        .and_then(|attr| {
            attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)
                .ok()?
                .parse::<usize>()
                .ok()
        })
        .unwrap_or(1)
        .min(MAX_TEXT_BYTES)
}

fn check_len(out: &str) -> Result<()> {
    if out.len() > MAX_TEXT_BYTES {
        return Err(Error::InvalidFormat(format!(
            "ODT node text exceeds {MAX_TEXT_BYTES} bytes"
        )));
    }
    Ok(())
}

/// ODF white-space processing: every run of white space becomes one space,
/// and a space after a space is dropped.
pub(super) fn collapse(raw: &str, mut last_space: bool) -> String {
    let mut out = String::with_capacity(raw.len());
    for character in raw.chars() {
        if matches!(character, ' ' | '\t' | '\n' | '\r') {
            if !last_space {
                out.push(' ');
                last_space = true;
            }
        } else {
            out.push(character);
            last_space = false;
        }
    }
    out
}

pub(super) fn child_element_text<'a>(node: Node<'a>, ns: Ns, local: &str) -> Option<Cow<'a, str>> {
    let prefixes = node.body.prefixes();
    let content = &node.body.content()[node.content_range()];
    let mut reader = Reader::from_str(content);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = false;
    let mut depth = 0usize;
    let mut capture: Option<String> = None;
    loop {
        let event = reader.read_event().ok()?;
        match event {
            Event::Start(tag) => {
                if depth == 0 && capture.is_none() && prefixes.is(tag.name().as_ref(), ns, local) {
                    capture = Some(String::new());
                }
                depth += 1;
            },
            Event::Empty(tag) => {
                if depth == 0 && capture.is_none() && prefixes.is(tag.name().as_ref(), ns, local) {
                    return Some(Cow::Borrowed(""));
                }
            },
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    if let Some(text) = capture.take() {
                        return Some(Cow::Owned(text));
                    }
                }
            },
            Event::Text(text) => {
                if let Some(capture) = capture.as_mut() {
                    capture.push_str(std::str::from_utf8(text.as_ref()).ok()?);
                }
            },
            Event::CData(data) => {
                if let Some(capture) = capture.as_mut()
                    && (node.kind() != Kind::Annotation || !node.body().has_rebound_prefixes())
                {
                    capture.push_str(std::str::from_utf8(data.as_ref()).ok()?);
                }
            },
            Event::GeneralRef(reference) => {
                if let Some(capture) = capture.as_mut() {
                    let entity = format!("&{};", std::str::from_utf8(reference.as_ref()).ok()?);
                    capture.push_str(&unescape(&entity));
                }
            },
            Event::Eof => return None,
            _ => {},
        }
    }
}
