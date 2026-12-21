//! Print settings in the worksheet's direct pageSetup and headerFooter children.

use super::{
    Edit, Event, Result, WorksheetLayout, attrs, child, invalid, malformed, set_child, splice,
};
use crate::page_setup::{Orientation, parse_worksheet_page_setup_tolerant};
use litchi_sheet::print::Settings;

fn orientation(xml: &[u8]) -> Result<Option<crate::page_setup::Setup>> {
    parse_worksheet_page_setup_tolerant(xml).map(|(setup, _)| setup)
}

fn landscape(setup: &crate::page_setup::Setup) -> Option<bool> {
    match setup.orientation? {
        Orientation::Portrait => Some(false),
        Orientation::Landscape => Some(true),
        Orientation::Default => None,
    }
}

pub(crate) fn read(xml: &[u8]) -> Result<Settings> {
    read_with_setup(xml).map(|v| v.0)
}

fn read_with_setup(xml: &[u8]) -> Result<(Settings, Option<crate::page_setup::Setup>)> {
    let mut result = Settings::default();
    let setup = if memchr::memmem::find(xml, b"pageSetup").is_some() {
        orientation(xml)?
    } else {
        None
    };
    result.landscape = setup.as_ref().and_then(landscape);
    if memchr::memmem::find(xml, b"headerFooter").is_some()
        && let Some(sections) = crate::parse_worksheet_header_footer(xml)?
    {
        let text = |section: &crate::header_footer::Text| section.raw().to_owned();
        result.header = sections.odd_header().map(text).filter(|s| !s.is_empty());
        result.footer = sections.odd_footer().map(text).filter(|s| !s.is_empty());
    }
    Ok((result, setup))
}

/// Optional worksheet print metadata. Malformed page breaks do not hide
/// independent print settings. Use [crate::Worksheet::page_breaks] for strict reads.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct PrintDetails {
    /// Orientation and printed sections.
    pub settings: Settings,
    /// Authored page setup attributes.
    pub setup: Option<crate::page_setup::Setup>,
    /// Horizontal and vertical breaks, when readable.
    pub breaks: crate::page_breaks::PageBreaks,
}

pub(crate) fn details(xml: &[u8]) -> Result<PrintDetails> {
    let (settings, setup) = read_with_setup(xml)?;
    let breaks = if memchr::memmem::find(xml, b"Breaks").is_some() {
        crate::page_breaks::parse(xml).unwrap_or_default()
    } else {
        Default::default()
    };
    Ok(PrintDetails {
        settings,
        setup,
        breaks,
    })
}

/// Print features whose effective values depend on a consumer's choice of
/// markup compatibility branch.
#[derive(Debug, Default, Clone, Copy)]
#[non_exhaustive]
pub struct PrintAlternatives {
    /// Header or footer text or layout can depend on the selected branch.
    pub headers_footers: bool,
    /// Page setup or print options can depend on the selected branch.
    pub settings: bool,
}

fn alternatives(xml: &[u8]) -> Result<PrintAlternatives> {
    use quick_xml::{NsReader, name::ResolveResult};
    const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";
    const SML: &[u8] = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const STRICT: &[u8] = b"http://purl.oclc.org/ooxml/spreadsheetml/main";
    let mut result = PrintAlternatives::default();
    if memchr::memmem::find(xml, b"AlternateContent").is_none() {
        return Ok(result);
    }
    // Inspect the original XML, before a consumer-specific branch selection
    // erases the alternatives. A choice can enclose or occur within a section.
    #[derive(Clone, Copy, Default)]
    struct Context {
        alternate: bool,
        section: bool,
        settings: bool,
    }
    let mut stack = Vec::<Context>::new();
    let mut reader = NsReader::from_reader(xml);
    loop {
        let (ns, event) = reader.read_resolved_event().map_err(malformed)?;
        let opened = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let mut context = stack.last().copied().unwrap_or_default();
                let name = tag.local_name();
                if let ResolveResult::Bound(uri) = ns {
                    let raw = uri.as_ref();
                    let decoded = if raw.contains(&b'&') {
                        Some(
                            quick_xml::escape::unescape(
                                std::str::from_utf8(raw).map_err(malformed)?,
                            )
                            .map_err(malformed)?,
                        )
                    } else {
                        None
                    };
                    match decoded.as_deref().map_or(raw, str::as_bytes) {
                        MC if name.as_ref() == b"AlternateContent" => context.alternate = true,
                        SML | STRICT => match name.as_ref() {
                            b"headerFooter" | b"oddHeader" | b"oddFooter" | b"evenHeader"
                            | b"evenFooter" | b"firstHeader" | b"firstFooter" => {
                                context.section = true
                            },
                            b"pageSetup" | b"pageSetUpPr" | b"printOptions" | b"pageMargins"
                            | b"rowBreaks" | b"colBreaks" => context.settings = true,
                            _ => {},
                        },
                        _ => {},
                    }
                }
                result.headers_footers |= context.section && context.alternate;
                result.settings |= context.settings && context.alternate;
                if opened {
                    if stack.len() >= crate::raw::worksheet::MAX_XML_DEPTH {
                        return Err(invalid(
                            "worksheet print alternatives exceed the nesting limit",
                        ));
                    }
                    stack.push(context);
                }
            },
            Event::End(_) => {
                stack.pop();
            },
            Event::Eof => return Ok(result),
            _ => {},
        }
    }
}

impl crate::Worksheet {
    /// Inspect the unselected worksheet for alternate print content before export.
    pub fn print_alternatives(&self) -> Result<PrintAlternatives> {
        alternatives(crate::workbook::worksheet::xml(self)?)
    }

    /// Printed sections, page setup and break metadata on this worksheet.
    pub fn print_details(&self) -> Result<PrintDetails> {
        details(crate::workbook::worksheet::xml(self)?)
    }

    /// Printed page orientation and raw odd-page text on this worksheet.
    pub fn print_settings(&self) -> Result<Settings> {
        read(crate::workbook::worksheet::xml(self)?)
    }
}

fn update_text(xml: &[u8], name: &str, text: &str) -> Result<Vec<u8>> {
    let escaped = litchi_core::xml::escape_xml(text);
    // A new oddFooter must follow an existing oddHeader and precede the
    // even and first-page sections. Other insertions belong at the start.
    if name == "oddFooter"
        && child(xml, name)?.is_none()
        && let Some(header) = child(xml, "oddHeader")?
    {
        let mut reader = quick_xml::Reader::from_reader(xml);
        let Event::Start(e) = reader.read_event().map_err(malformed)? else {
            return Err(invalid("missing headerFooter start tag"));
        };
        let prefix = e
            .name()
            .prefix()
            .map(|p| format!("{}:", String::from_utf8_lossy(p.as_ref())))
            .unwrap_or_default();
        let at = header.whole.end;
        let tag = format!("<{prefix}{name}>{escaped}</{prefix}{name}>");
        return Ok(splice(xml, at..at, tag.as_bytes()));
    }
    set_child(xml, name, |current, q| {
        if text.is_empty() {
            return Ok(None);
        }
        let Some(current) = current else {
            return Ok(Some(format!("<{q}>{escaped}</{q}>").into_bytes()));
        };
        let mut reader = quick_xml::Reader::from_reader(current);
        let empty = matches!(reader.read_event().map_err(malformed)?, Event::Empty(_));
        let end = reader.buffer_position() as usize;
        let mut out = current[..end - if empty { 2 } else { 1 }].to_vec();
        out.push(b'>');
        out.extend_from_slice(escaped.as_bytes());
        out.extend(format!("</{q}>").bytes());
        Ok(Some(out))
    })
}

fn edited(xml: &[u8], change: &Settings) -> Result<Option<Vec<u8>>> {
    crate::part_edit::core_edit_names(
        xml,
        &[b"pageSetup", b"headerFooter", b"oddHeader", b"oddFooter"],
    )?;
    let layout = WorksheetLayout::scan(xml)?;
    let locate = |name: &str, parsed: bool| {
        let mut matches = layout
            .children
            .iter()
            .filter(|child| child.name == name.as_bytes());
        let first = matches.next();
        if matches.next().is_some() || first.is_some() != parsed {
            return Err(invalid("ambiguous worksheet print settings"));
        }
        Ok(first.map_or_else(
            || {
                let at = layout.insertion(name);
                at..at
            },
            |child| child.span.clone(),
        ))
    };
    let mut edits = Vec::new();
    if let Some(wide) = change.landscape {
        let before = orientation(xml)?;
        let span = locate("pageSetup", before.is_some())?;
        if before.as_ref().and_then(landscape) != Some(wide) {
            let default = format!("<{}pageSetup/>", layout.prefix);
            let source = if span.is_empty() {
                default.as_bytes()
            } else {
                &xml[span.clone()]
            };
            let token = if wide { "landscape" } else { "portrait" };
            let tag = attrs(source, &[("orientation", Some(token.to_owned()))])?;
            edits.push((span, tag));
        }
    }
    if change.header.is_some() || change.footer.is_some() {
        let before = crate::parse_worksheet_header_footer(xml)?;
        let span = locate("headerFooter", before.is_some())?;
        let mut body = if span.is_empty() {
            format!("<{}headerFooter/>", layout.prefix).into_bytes()
        } else {
            xml[span.clone()].to_vec()
        };
        if memchr::memmem::find(&body, b"AlternateContent").is_some() {
            return Err(crate::Error::Unsupported {
                feature: "alternate header/footer content",
            });
        }
        let mut changed = false;
        for (name, old, value) in [
            (
                "oddHeader",
                before.as_ref().and_then(|s| s.odd_header()),
                &change.header,
            ),
            (
                "oddFooter",
                before.as_ref().and_then(|s| s.odd_footer()),
                &change.footer,
            ),
        ] {
            let Some(text) = value else { continue };
            if old.map_or("", |section| section.raw()) == text {
                continue;
            }
            if !Settings::valid_text(text) {
                return Err(invalid("invalid Excel header or footer"));
            }
            if old.is_some_and(|s| Settings::picture_fields(s.raw()).next().is_some()) {
                return Err(crate::Error::Unsupported {
                    feature: "replacing a header or footer picture",
                });
            }
            body = update_text(&body, name, text)?;
            changed = true;
        }
        if changed {
            edits.push((span, body));
        }
    }
    if edits.is_empty() {
        return Ok(None);
    }
    if edits.windows(2).any(|pair| pair[0].0.end > pair[1].0.start) {
        return Err(invalid("out-of-order worksheet print settings"));
    }
    let mut output = std::borrow::Cow::Borrowed(xml);
    for (span, replacement) in edits.into_iter().rev() {
        output = std::borrow::Cow::Owned(splice(&output, span, &replacement));
    }
    let after = read(&output)?;
    if !after.matches_update(change) {
        return Err(invalid("inconsistent worksheet print settings"));
    }
    Ok(Some(output.into_owned()))
}

impl Edit {
    /// Set print orientation and odd-page text at a worksheet's catalog position.
    /// Unassigned fields and alternate page sections are preserved.
    pub fn set_print_settings(&mut self, sheet: usize, change: &Settings) -> Result<()> {
        let uri = self.staged.worksheet(sheet)?;
        if let Some(bytes) = edited(self.staged.blob(&uri)?, change)? {
            self.staged.replace_blob(&uri, bytes)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn worksheet(content: &str) -> String {
        format!(
            r#"<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><s:sheetData/>{content}<s:rowBreaks/></s:worksheet>"#
        )
    }

    fn change() -> Settings {
        let mut change = Settings::default();
        change.header = Some("&LSales &P".into());
        change.footer = Some("&CForecast".into());
        change.landscape = Some(true);
        change
    }

    #[test]
    fn keeps_alternate_text_and_the_printer_relationship() {
        let xml = worksheet(
            r#"<s:pageSetup xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" paperSize="9" orientation="portrait"/><s:headerFooter differentFirst="1"><s:oddHeader xml:space="preserve">old</s:oddHeader><s:firstHeader>Title &amp;P</s:firstHeader></s:headerFooter>"#,
        );
        let bytes = edited(xml.as_bytes(), &change()).unwrap().unwrap();
        let after = std::str::from_utf8(&bytes).unwrap();
        assert!(after.contains(r#"r:id="rId1" paperSize="9" orientation="landscape""#));
        assert!(after.contains(r#"<s:oddHeader xml:space="preserve">&amp;LSales &amp;P</s:oddHeader><s:oddFooter>&amp;CForecast</s:oddFooter><s:firstHeader>Title &amp;P</s:firstHeader>"#));
        assert!(edited(&bytes, &change()).unwrap().is_none());
    }

    #[test]
    fn inserts_in_schema_order_and_rejects_ambiguous_sections() {
        let bytes = edited(worksheet("").as_bytes(), &change())
            .unwrap()
            .unwrap();
        assert!(
            std::str::from_utf8(&bytes)
                .unwrap()
                .contains(r#"<s:pageSetup orientation="landscape"/><s:headerFooter>"#)
        );
        for bad in [
            "<s:pageSetup/><s:pageSetup/>",
            "<s:headerFooter/><s:headerFooter/>",
            "<s:headerFooter><s:oddFooter/><s:oddFooter/></s:headerFooter>",
            r#"<s:headerFooter xmlns:s="urn:unrelated"/>"#,
            r#"<s:headerFooter><s:oddHeader>&amp;G</s:oddHeader></s:headerFooter>"#,
        ] {
            assert!(
                edited(worksheet(bad).as_bytes(), &change()).is_err(),
                "{bad}"
            );
        }
    }
}
