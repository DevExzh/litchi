//! Emit replacement paragraphs in their source namespace and formatting scopes.

use std::ops::Range;

use super::{Node, child, children, dropped_content, qualified, root};
use crate::opened::xml::{empty_run, end_mark_rebinding, escape_character_data, span_bytes};
use crate::{Error, Result};

/// Admit every append before copying. In particular a long list of empty lines
/// can replicate the last paragraph's formatting many times.
pub(in crate::opened) struct Output {
    bytes: Vec<u8>,
    maximum: usize,
}

impl Output {
    pub(in crate::opened) fn new(maximum: usize) -> Self {
        Self {
            bytes: Vec::new(),
            maximum,
        }
    }

    pub(in crate::opened) fn append(&mut self, bytes: &[u8]) -> Result<()> {
        let observed = self.bytes.len().saturating_add(bytes.len());
        if observed > self.maximum {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
                observed,
                maximum: self.maximum,
            });
        }
        if observed > self.bytes.capacity() {
            let capacity = self
                .bytes
                .capacity()
                .saturating_mul(2)
                .max(observed)
                .min(self.maximum);
            self.bytes
                .try_reserve_exact(capacity - self.bytes.len())
                .map_err(|source| Error::Allocation {
                    resource: "opened-presentation shape text XML",
                    source,
                })?;
        }
        self.bytes.extend_from_slice(bytes);
        Ok(())
    }

    pub(in crate::opened) fn into_inner(self) -> Vec<u8> {
        self.bytes
    }
}

/// One paragraph's template. Its first copy is written as read; later
/// copies leave out comments and processing instructions, which occur once,
/// and are refused when the copied markup holds an identity, when a later
/// paragraph would repeat paragraph or end-of-paragraph properties holding
/// an extension with content, or when a second copy of run properties
/// holding one would be written. A run made from the end-of-paragraph
/// properties is a later copy from the start and leaves out their
/// extension lists with content.
struct Template {
    before_runs: Vec<u8>,
    run_open: Vec<u8>,
    run_close: Vec<u8>,
    soft_break: Vec<u8>,
    after_runs: Vec<u8>,
    later: Later,
    paragraph_written: bool,
    run_written: bool,
    run_copied: bool,
    synthesized: bool,
}

/// The template parts every copy after the first writes.
struct Later {
    before_runs: Vec<u8>,
    run_open: Vec<u8>,
    after_runs: Vec<u8>,
    paragraph_identity: bool,
    /// The paragraph or end-of-paragraph properties hold an extension with
    /// content, which a later paragraph would repeat.
    paragraph_extension: bool,
    run_identity: bool,
    /// The run properties hold an extension with content, which is written
    /// once: its meaning is unknown, so it may hold an identity, an asset
    /// reference or text.
    run_extension: bool,
}

/// `fragment` without its comments and processing instructions.
fn without_notes(fragment: &[u8]) -> Result<Vec<u8>> {
    Ok(super::expanded::without(
        fragment,
        &super::expanded::markup_notes(fragment)?,
    ))
}

fn repeated_identity() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "text with several lines repeats paragraph or run markup that holds an identity, \
         which may occur only once",
    )
}

fn repeated_extension() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "text with several lines repeats run properties that hold an extension with content, \
         which may hold an identity, an asset reference or text that must occur only once",
    )
}

fn repeated_paragraph_extension() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "text with several lines repeats paragraph properties that hold an extension with \
         content, which may hold an identity, an asset reference or text that must occur \
         only once",
    )
}

fn copied_end_identity() -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "set_text_properties",
        "the new text run would copy end-of-paragraph properties that hold an identity, \
         which may occur only once",
    )
}

impl Template {
    /// `context` is the document holding the paragraph `xml` and the
    /// paragraph's start in it, which give the paragraph's namespace.
    fn read(xml: &[u8], context: Option<(&[u8], usize)>) -> Result<Self> {
        let p = root(xml)?;
        let kids = children(xml, &p)?;
        for kid in &kids {
            if kid.local(xml) == b"r"
                && children(xml, kid)?
                    .iter()
                    .any(|child| !matches!(child.local(xml), b"rPr" | b"t" | b"br" | b"tab"))
            {
                return Err(dropped_content());
            }
            if !matches!(
                kid.local(xml),
                b"pPr" | b"endParaRPr" | b"r" | b"br" | b"tab"
            ) {
                return Err(dropped_content());
            }
        }
        let props = |name: &[u8]| child(xml, &kids, name).map(|kid| &xml[kid.span.clone()]);
        let paragraph_open = opening(xml, &p);
        let ppr = props(b"pPr").unwrap_or_default();
        let end = props(b"endParaRPr").unwrap_or_default();
        let paragraph_identity = super::expanded::holds_identity(&paragraph_open)?
            || super::expanded::holds_identity(ppr)?
            || super::expanded::holds_identity(end)?;
        // A later paragraph repeats the paragraph and end-of-paragraph
        // properties without comments and processing instructions.
        let paragraph_extension = super::expanded::holds_extension_content(&without_notes(ppr)?)?
            || super::expanded::holds_extension_content(&without_notes(end)?)?;
        let mut before_runs = paragraph_open.clone();
        before_runs.extend_from_slice(ppr);
        let mut later_before = paragraph_open;
        later_before.extend_from_slice(&without_notes(ppr)?);
        let mut after_runs = end.to_vec();
        after_runs.extend_from_slice(&closing(p.qname(xml)));
        let mut later_after = without_notes(end)?;
        later_after.extend_from_slice(&closing(p.qname(xml)));
        let mut soft_break = vec![b'<'];
        soft_break.extend_from_slice(&qualified(p.prefix(xml), "br"));
        soft_break.extend_from_slice(b"/>");
        // Keep namespace declarations on the run as well as those on the
        // paragraph. The run's property subtree can use either scope.
        let empty;
        // A run synthesized from the end-of-paragraph properties copies
        // them while the end mark keeps them, so even its first copy is a
        // later one: comments and identities stay on the end mark alone.
        let synthesized = child(xml, &kids, b"r").is_none();
        let (run_xml, run) = if let Some(run) = child(xml, &kids, b"r") {
            (xml, run.clone())
        } else {
            let end_mark = props(b"endParaRPr");
            // The paragraph's namespace matters only when the end mark
            // declares the paragraph's prefix itself.
            let namespace = match (end_mark, context) {
                (Some(raw), Some((document, start)))
                    if end_mark_rebinding(p.qname(xml), raw).is_some() =>
                {
                    let outer = super::expanded::scopes_at(document, &[start])?;
                    let outer = outer.first().cloned().unwrap_or_default();
                    let scope = super::expanded::inside(&opening(xml, &p), &outer)?;
                    super::expanded::bound(&scope, p.prefix(xml))
                },
                _ => None,
            };
            // The end mark keeps its extension content; the run made from
            // it leaves out each extension list that holds some.
            let end_mark = end_mark
                .map(super::expanded::without_extension_content)
                .transpose()?;
            empty = empty_run(p.qname(xml), namespace.as_deref(), end_mark.as_deref())?;
            (empty.as_slice(), root(&empty)?)
        };
        let run_kids = children(run_xml, &run)?;
        let run_tag = opening(run_xml, &run);
        let rpr =
            child(run_xml, &run_kids, b"rPr").map_or(&[][..], |rpr| &run_xml[rpr.span.clone()]);
        let run_identity =
            super::expanded::holds_identity(&run_tag)? || super::expanded::holds_identity(rpr)?;
        // Later copies leave out comments and processing instructions.
        let run_extension = super::expanded::holds_extension_content(&without_notes(rpr)?)?;
        let t = qualified(run.prefix(run_xml), "t");
        let mut text_open = vec![b'<'];
        text_open.extend_from_slice(&t);
        text_open.push(b'>');
        let mut run_open = run_tag.clone();
        run_open.extend_from_slice(rpr);
        run_open.extend_from_slice(&text_open);
        let mut later_run_open = run_tag;
        later_run_open.extend_from_slice(&without_notes(rpr)?);
        later_run_open.extend_from_slice(&text_open);
        let mut run_close = closing(&t);
        run_close.extend_from_slice(&closing(run.qname(run_xml)));
        Ok(Self {
            before_runs,
            run_open,
            run_close,
            soft_break,
            after_runs,
            later: Later {
                before_runs: later_before,
                run_open: later_run_open,
                after_runs: later_after,
                paragraph_identity,
                paragraph_extension,
                run_identity,
                run_extension,
            },
            paragraph_written: false,
            run_written: synthesized,
            run_copied: false,
            synthesized,
        })
    }

    fn write(&mut self, line: &str, output: &mut Output) -> Result<()> {
        let first_paragraph = !std::mem::replace(&mut self.paragraph_written, true);
        if !first_paragraph && self.later.paragraph_identity {
            return Err(repeated_identity());
        }
        if !first_paragraph && self.later.paragraph_extension {
            return Err(repeated_paragraph_extension());
        }
        output.append(if first_paragraph {
            &self.before_runs
        } else {
            &self.later.before_runs
        })?;
        for (i, segment) in line.split('\u{b}').enumerate() {
            if i > 0 {
                output.append(&self.soft_break)?;
            }
            let first_run = !std::mem::replace(&mut self.run_written, true);
            if self.later.run_extension && std::mem::replace(&mut self.run_copied, true) {
                return Err(repeated_extension());
            }
            if !first_run && self.later.run_identity {
                return Err(if self.synthesized {
                    copied_end_identity()
                } else {
                    repeated_identity()
                });
            }
            output.append(if first_run {
                &self.run_open
            } else {
                &self.later.run_open
            })?;
            let escaped = escape_character_data(segment, output.maximum)?;
            output.append(escaped.as_bytes())?;
            output.append(&self.run_close)?;
        }
        output.append(if first_paragraph {
            &self.after_runs
        } else {
            &self.later.after_runs
        })
    }
}

fn opening(xml: &[u8], node: &Node) -> Vec<u8> {
    let mut tag = xml[node.span.start..node.open_end].to_vec();
    if node.empty {
        tag.truncate(tag.len() - 2);
        tag.push(b'>');
    }
    tag
}

fn closing(qname: &[u8]) -> Vec<u8> {
    let mut tag = b"</".to_vec();
    tag.extend_from_slice(qname);
    tag.push(b'>');
    tag
}

pub(in crate::opened) fn rewrite(
    xml: &[u8],
    paragraphs: &[Range<usize>],
    text: &str,
    cursor: &mut usize,
    output: &mut Output,
) -> Result<()> {
    let mut lines = text.split('\n');
    for (i, paragraph) in paragraphs.iter().enumerate() {
        output.append(span_bytes(xml, *cursor..paragraph.start)?)?;
        let mut template = Template::read(
            span_bytes(xml, paragraph.clone())?,
            Some((xml, paragraph.start)),
        )?;
        if let Some(line) = lines.next() {
            template.write(line, output)?;
        }
        if i + 1 == paragraphs.len() {
            for line in lines.by_ref() {
                template.write(line, output)?;
            }
        }
        *cursor = paragraph.end;
    }
    Ok(())
}

/// Admit only a canonical single-run paragraph with scalar DrawingML
/// formatting. The caller also compares the surrounding markup byte for
/// byte with its immediate predecessor. Unknown XML cannot be duplicated or
/// removed by transporting a shape-text patch.
pub(in crate::opened) fn can_repeat_in_source_patch(
    xml: &[u8],
    prefix: &[u8],
    suffix: &[u8],
) -> Result<bool> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    let para_prefix = root(xml)?.prefix(xml);
    loop {
        match reader
            .read_event()
            .map_err(|err| Error::Xml(err.to_string()))?
        {
            Event::Start(tag) | Event::Empty(tag) => {
                let name = tag.name();
                if name.prefix().map_or(&[][..], |p| p.into_inner()) != para_prefix {
                    return Ok(false);
                }
                let allowed: &[&[u8]] = match tag.local_name().as_ref() {
                    b"p" | b"r" | b"t" => &[],
                    b"rPr" | b"endParaRPr" => &[
                        b"lang",
                        b"altLang",
                        b"sz",
                        b"b",
                        b"i",
                        b"u",
                        b"strike",
                        b"kern",
                        b"spc",
                        b"baseline",
                        b"dirty",
                    ],
                    b"pPr" => &[b"lvl", b"algn", b"marL", b"marR", b"indent", b"rtl"],
                    _ => return Ok(false),
                };
                for attr in tag.checked_attributes() {
                    let attr = attr.map_err(|err| Error::Xml(err.to_string()))?;
                    if !allowed.contains(&attr.key.as_ref()) {
                        return Ok(false);
                    }
                }
            },
            Event::End(_) | Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {},
            Event::Eof => break,
            _ => return Ok(false),
        }
    }
    let template = match Template::read(xml, None) {
        Ok(template) => template,
        Err(Error::Refused(_) | Error::Invalid(_)) => return Ok(false),
        Err(error) => return Err(error),
    };
    Ok(
        prefix.strip_prefix(template.before_runs.as_slice()) == Some(template.run_open.as_slice())
            && suffix.strip_prefix(template.run_close.as_slice())
                == Some(template.after_runs.as_slice()),
    )
}
