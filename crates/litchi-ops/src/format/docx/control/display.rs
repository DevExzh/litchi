//! Direct display runs of an SDT. The checkbox glyph can share its run
//! with a label, which must retain both its text and its formatting.

use super::{Result, markup, unsupported};
use litchi_ooxml_common::{mce::InScopeNamespaces, xml::attributes::BytesStartExt as _};
use quick_xml::{
    events::{BytesStart, Event},
    name::ResolveResult,
    reader::NsReader,
};
use std::ops::Range;

type Edit = (Range<usize>, Vec<u8>);

struct State {
    symbol: char,
    font: Option<String>,
}

impl State {
    /// Whether the character only has its meaning in the state's own font.
    /// Other fonts merely draw an ordinary character, which stays text.
    fn symbol_font(&self) -> bool {
        self.font.as_deref().is_some_and(|font| {
            matches!(self.symbol, '\u{e000}'..='\u{f8ff}')
                || ["Symbol", "Wingdings", "Webdings"].iter().any(|name| {
                    font.get(..name.len())
                        .is_some_and(|s| s.eq_ignore_ascii_case(name))
                })
        })
    }

    fn matches(&self, c: char) -> bool {
        self.symbol == c || (self.symbol as u32 <= 255 && c as u32 == 0xf000 + self.symbol as u32)
    }
}

fn symbol(hex: &str) -> Option<char> {
    u16::from_str_radix(hex, 16)
        .ok()
        .and_then(|n| char::from_u32(n.into()))
        .filter(|c| !c.is_control() && !matches!(c, '\u{fffe}' | '\u{ffff}'))
}

fn attribute(reader: &NsReader<&[u8]>, e: &BytesStart<'_>, key: &[u8]) -> Option<String> {
    let ns = reader.resolver().resolve_element(e.name()).0;
    e.checked_attributes().flatten().find_map(|a| {
        let (n, local) = reader.resolver().resolve_attribute(a.key);
        if n != ns || local.as_ref() != key {
            return None;
        }
        a.decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
            .ok()
            .map(|s| s.into_owned())
    })
}

struct Mark {
    range: Range<usize>,
    glyph: char,
    font: Option<String>,
    start: usize,
    // A symbol element carries the code and font directly. Keep everything
    // except those two attribute values intact.
    attributes: Option<(Range<usize>, Range<usize>)>,
}

#[derive(Default)]
struct Display {
    states: [Option<State>; 2],
    // A candidate occupies one XML character or one symbol element.
    mark: Option<Mark>,
    ambiguous: bool,
    styles: Vec<(Range<usize>, String)>,
    runs: Vec<Range<usize>>,
    symbols: Vec<Edit>,
}

#[derive(Clone, Copy)]
enum Part {
    Root,
    Properties,
    Box,
    Content,
    Paragraph,
    Run,
    Format,
    Text,
    Style,
    Other,
}

impl Display {
    fn mark(&mut self, mark: Mark) {
        let c = mark.glyph;
        if matches!(c, '☒' | '☐') || self.states.iter().flatten().any(|s| s.matches(c)) {
            self.ambiguous |= self.mark.replace(mark).is_some();
        }
    }

    fn scan(xml: &[u8], scope: &InScopeNamespaces, reading: bool) -> Result<Self> {
        let mut reader = markup::reader(xml, scope)?;
        let mut d = Self::default();
        let mut stack = Vec::new();
        let mut start = 0;
        let mut first = false;
        let mut style = (0, String::new());
        let mut run = 0;
        loop {
            let begin = reader.buffer_position() as usize;
            let event = reader
                .read_event()
                .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
            let end = reader.buffer_position() as usize;
            let empty = matches!(event, Event::Empty(_));
            let parent = stack.last().copied().unwrap_or(Part::Other);
            match event {
                Event::Start(e) | Event::Empty(e) => {
                    let (ns, local) = reader.resolver().resolve_element(e.name());
                    let name = local.as_ref();
                    let namespace = match ns {
                        ResolveResult::Bound(n) => n.0,
                        _ => b"",
                    };
                    if matches!(parent, Part::Style) {
                        return Err(unsupported("the prompt style contains other markup"));
                    }
                    let part = if namespace == markup::W14.as_bytes() {
                        match (parent, name) {
                            (Part::Properties, b"checkbox") => Part::Box,
                            (Part::Box, b"checkedState" | b"uncheckedState") => {
                                let i = usize::from(name == b"checkedState");
                                let value = attribute(&reader, &e, b"val");
                                let glyph = match value {
                                    Some(v) => symbol(&v)
                                        .ok_or_else(|| unsupported("invalid checkbox symbol"))?,
                                    None => ['☐', '☒'][i],
                                };
                                d.states[i] = Some(State {
                                    symbol: glyph,
                                    font: attribute(&reader, &e, b"font"),
                                });
                                Part::Other
                            },
                            _ => Part::Other,
                        }
                    } else if namespace == markup::WORD.as_bytes()
                        || namespace == markup::STRICT.as_bytes()
                    {
                        match (parent, name) {
                            (_, b"sdt") if stack.is_empty() => Part::Root,
                            (Part::Root, b"sdtPr") => Part::Properties,
                            (Part::Root, b"sdtContent") => Part::Content,
                            (Part::Content, b"p") => Part::Paragraph,
                            (Part::Content | Part::Paragraph, b"r") => {
                                first = true;
                                run = begin;
                                if empty {
                                    d.runs.push(begin..end);
                                }
                                Part::Run
                            },
                            (Part::Run | Part::Properties, b"rPr") => Part::Format,
                            (Part::Format, b"rStyle") => {
                                let id = attribute(&reader, &e, b"val").unwrap_or_default();
                                if empty {
                                    d.styles.push((begin..end, id));
                                } else {
                                    style = (begin, id);
                                }
                                Part::Style
                            },
                            (Part::Run, b"t") if first => {
                                start = begin;
                                Part::Text
                            },
                            (Part::Run, b"sym") => {
                                if let Some(c) =
                                    attribute(&reader, &e, b"char").as_deref().and_then(symbol)
                                {
                                    if reading {
                                        let uri =
                                            std::str::from_utf8(namespace).unwrap_or_default();
                                        let token = quick_xml::escape::escape(c.to_string());
                                        d.symbols.push((
                                            begin..begin,
                                            format!(r#"<w:t xmlns:w="{uri}">{token}</w:t>"#)
                                                .into_bytes(),
                                        ));
                                    } else if first {
                                        let mut code = None;
                                        let mut face = None;
                                        for a in e.checked_attributes().flatten() {
                                            let (n, local) =
                                                reader.resolver().resolve_attribute(a.key);
                                            if n != ns {
                                                continue;
                                            }
                                            let start = a
                                                .value
                                                .as_ptr()
                                                .addr()
                                                .wrapping_sub(xml.as_ptr().addr());
                                            if start < begin
                                                || start.saturating_add(a.value.len()) > end
                                            {
                                                continue;
                                            }
                                            let range = start..start + a.value.len();
                                            match local.as_ref() {
                                                b"char" => code = Some(range),
                                                b"font" => face = Some(range),
                                                _ => {},
                                            }
                                        }
                                        d.mark(Mark {
                                            range: begin..end,
                                            glyph: c,
                                            font: attribute(&reader, &e, b"font"),
                                            start: begin,
                                            attributes: code.zip(face),
                                        });
                                    }
                                }
                                first = false;
                                Part::Other
                            },
                            (Part::Run, _) => {
                                first = false;
                                Part::Other
                            },
                            _ => Part::Other,
                        }
                    } else {
                        Part::Other
                    };
                    if !empty {
                        stack.push(part);
                    }
                },
                Event::End(_) => match stack.pop() {
                    Some(Part::Style) => {
                        d.styles.push((style.0..end, std::mem::take(&mut style.1)));
                    },
                    Some(Part::Run) => d.runs.push(run..end),
                    _ => {},
                },
                Event::Text(_) | Event::GeneralRef(_) if first && matches!(parent, Part::Text) => {
                    let raw = std::str::from_utf8(&xml[begin..end]).unwrap_or_default();
                    if let Some(c) = quick_xml::escape::unescape(raw)
                        .ok()
                        .and_then(|s| s.chars().next())
                    {
                        let len = if raw.starts_with('&') {
                            raw.len()
                        } else {
                            c.len_utf8()
                        };
                        d.mark(Mark {
                            range: begin..begin + len,
                            glyph: c,
                            font: None,
                            start,
                            attributes: None,
                        });
                    }
                    first = false;
                },
                Event::CData(_) if matches!(parent, Part::Text) => first = false,
                Event::Eof => return Ok(d),
                _ => {},
            }
        }
    }
}

pub(in crate::format::docx) fn text(
    control: &litchi_docx::document::BlockContentControl,
) -> Result<String> {
    if memchr::memmem::find(control.xml_bytes(), b"sym").is_some()
        && control.kind()? == super::Kind::Checkbox
    {
        let xml = control.self_contained_xml()?;
        if let Ok(d) = Display::scan(&xml, &InScopeNamespaces::default(), true) {
            let edited = super::super::review::splice(&xml, d.symbols, usize::MAX)?;
            return Ok(
                litchi_docx::Paragraph::new(std::sync::Arc::unwrap_or_clone(edited)).text()?,
            );
        }
    }
    Ok(control.text()?)
}

/// Keep only the first run of a prompt, whose whole content is about to be
/// replaced.
pub(super) fn join_prompt(xml: &mut Vec<u8>, scope: &InScopeNamespaces) -> Result<()> {
    for run in Display::scan(xml, scope, false)?.runs.iter().skip(1).rev() {
        xml.drain(run.clone());
    }
    Ok(())
}

/// Remove the prompt flag and the prompt style, whose identifier depends on
/// the language of the Word that wrote it.
pub(super) fn clear_prompt(
    xml: &mut Vec<u8>,
    scope: &InScopeNamespaces,
    styles: Option<&litchi_docx::styles::catalog::Catalog>,
) -> Result<()> {
    markup::remove(xml, scope, "showingPlcHdr")?;
    if memchr::memmem::find(xml, b"rStyle").is_none() {
        return Ok(());
    }
    for (range, id) in Display::scan(xml, scope, false)?.styles.into_iter().rev() {
        if id == "PlaceholderText"
            || styles
                .and_then(|s| s.get(&id)?.name())
                .is_some_and(|name| name.eq_ignore_ascii_case("Placeholder Text"))
        {
            xml.drain(range);
        }
    }
    Ok(())
}

pub(super) fn repaint(
    xml: &[u8],
    scope: &InScopeNamespaces,
    checked: bool,
    equal: bool,
    requested: Option<&super::Change>,
) -> Result<Option<Vec<u8>>> {
    let display = match Display::scan(xml, scope, false) {
        Err(_) if equal => return Ok(None),
        other => other?,
    };
    let i = usize::from(checked);
    let state = display.states[i].as_ref();
    let glyph = state.map_or(['☐', '☒'][i], |s| s.symbol);
    if let Some(t) = requested
        && t.token != glyph.to_string()
    {
        return Err(
            unsupported("checkbox text conflicts with the checked state")
                .with_property_wire(&*t.wire),
        );
    }
    let Some(Mark {
        range: r,
        glyph: old,
        font,
        start,
        attributes,
    }) = display.mark.filter(|_| !display.ambiguous)
    else {
        return if equal {
            Ok(None)
        } else {
            Err(unsupported(
                "the checkbox has no unambiguous display symbol",
            ))
        };
    };
    if equal && (old == glyph || state.is_some_and(|s| s.matches(old))) {
        return Ok(None);
    }
    let symbolic = state.is_some_and(State::symbol_font);
    let code = if symbolic && glyph as u32 <= 255 {
        0xf000 + glyph as u32
    } else {
        glyph as u32
    };
    let face = state.and_then(|s| s.font.as_deref());
    if start == r.start && face.is_some() && !symbolic {
        // Back to an ordinary font: text readers see the box again.
        let uri = markup::word_uri(xml, scope)?;
        let token = quick_xml::escape::escape(glyph.to_string());
        let mut out = xml.to_vec();
        out.splice(
            r,
            format!(r#"<w:t xmlns:w="{uri}">{token}</w:t>"#).into_bytes(),
        );
        return Ok(Some(out));
    }
    if start == r.start {
        let (code_range, font_range) = attributes
            .ok_or_else(|| unsupported("the symbol needs a character code and a font"))?;
        let mut edits = vec![(code_range, format!("{code:04X}").into_bytes())];
        if let Some(face) = face
            && font.as_deref() != Some(face)
        {
            edits.push((
                font_range,
                quick_xml::escape::escape(face).as_bytes().to_vec(),
            ));
        }
        return Ok(Some(std::sync::Arc::unwrap_or_clone(
            super::super::review::splice(xml, edits, usize::MAX)?,
        )));
    }
    let mut out = xml.to_vec();
    let Some(face) = face.filter(|_| symbolic) else {
        out.splice(r, quick_xml::escape::escape(glyph.to_string()).bytes());
        return Ok(Some(out));
    };
    let uri = markup::word_uri(xml, scope)?;
    let s = format!(
        r#"<w:sym xmlns:w="{uri}" w:font="{}" w:char="{code:04X}"/>"#,
        quick_xml::escape::escape(face)
    );
    let rest = &xml[r.end..];
    if rest.starts_with(b"</") {
        // The symbol was the whole text element.
        let end = memchr::memchr(b'>', rest).map_or(r.end, |n| r.end + n + 1);
        out.splice(start..end, s.bytes());
        return Ok(Some(out));
    }
    // The label now begins at the start of its text element.
    if rest.starts_with(b" ") && !xml[start..r.start].windows(9).any(|b| b == b"xml:space") {
        let pos = r.start - 1;
        out.splice(pos..r.end, r#" xml:space="preserve">"#.bytes());
    } else {
        out.drain(r);
    }
    out.splice(start..start, s.bytes());
    Ok(Some(out))
}
