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
    styles: Vec<Range<usize>>,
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
        let mut style = 0;
        let mut font = None;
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
                                font = None;
                                Part::Run
                            },
                            (Part::Run | Part::Properties, b"rPr") => Part::Format,
                            (Part::Format, b"rStyle")
                                if attribute(&reader, &e, b"val").as_deref()
                                    == Some("PlaceholderText") =>
                            {
                                if empty {
                                    d.styles.push(begin..end);
                                } else {
                                    style = begin;
                                }
                                Part::Style
                            },
                            (Part::Format, b"rFonts") => {
                                font = attribute(&reader, &e, b"ascii");
                                Part::Other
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
                Event::End(_) => {
                    if let Some(Part::Style) = stack.pop() {
                        d.styles.push(style..end);
                    }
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
                            font: font.take(),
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

pub(super) fn clear_prompt(xml: &mut Vec<u8>, scope: &InScopeNamespaces) -> Result<()> {
    markup::remove(xml, scope, "showingPlcHdr")?;
    if memchr::memmem::find(xml, b"rStyle").is_none() {
        return Ok(());
    }
    let remove = Display::scan(xml, scope, false)?.styles;
    if !remove.is_empty() {
        let edits = remove.into_iter().map(|r| (r, Vec::new())).collect();
        *xml =
            std::sync::Arc::unwrap_or_clone(super::super::review::splice(xml, edits, usize::MAX)?);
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
    let expected_font = state.and_then(|s| s.font.as_deref());
    let same_font = expected_font.is_none()
        || expected_font == font.as_deref()
        || (font.is_none() && expected_font == Some("MS Gothic") && matches!(glyph, '☐' | '☒'));
    if equal
        && (old == glyph || state.is_some_and(|s| s.matches(old)))
        && (same_font || font.is_none())
    {
        return Ok(None);
    }
    let sym = start == r.start;
    if !sym && same_font {
        let mut out = xml.to_vec();
        out.splice(r, quick_xml::escape::escape(glyph.to_string()).bytes());
        return Ok(Some(out));
    }
    {
        let font = expected_font.or(font.as_deref()).unwrap_or("MS Gothic");
        let code = if glyph as u32 <= 255 {
            0xf000 + glyph as u32
        } else {
            glyph as u32
        };
        if sym {
            let (code_range, font_range) = attributes
                .ok_or_else(|| unsupported("the symbol needs a character code and a font"))?;
            let mut edits = vec![(code_range, format!("{code:04X}").into_bytes())];
            if !same_font {
                edits.push((
                    font_range,
                    quick_xml::escape::escape(font).as_bytes().to_vec(),
                ));
            }
            return Ok(Some(std::sync::Arc::unwrap_or_clone(
                super::super::review::splice(xml, edits, usize::MAX)?,
            )));
        }
        let mut out = xml.to_vec();
        let uri = markup::word_uri(xml, scope)?;
        let s = format!(
            r#"<w:sym xmlns:w="{uri}" w:font="{}" w:char="{code:04X}"/>"#,
            quick_xml::escape::escape(font)
        );
        // The label now begins at the start of its text element.
        if xml.get(r.end) == Some(&b' ')
            && !xml[start..r.start].windows(9).any(|b| b == b"xml:space")
        {
            let pos = r.start - 1;
            out.splice(pos..r.end, r#" xml:space="preserve">"#.bytes());
        } else {
            out.drain(r);
        }
        out.splice(start..start, s.bytes());
        Ok(Some(out))
    }
}
