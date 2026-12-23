//! Cell text runs, indexed by physical row and cell repetitions.

mod styles;
mod write;

use std::ops::Range;
use std::sync::Arc;

use super::{
    Span, TABLE, TEXT, attribute, cell_runs, children, invalid_error, is_element, row_runs, scan,
    spreadsheet,
};
use crate::worksheet::validation::{MAX_CONTENT_XML_BYTES, MAX_TEXT_BYTES};
use litchi_core::Result;
use litchi_odf_common::text::Whitespace;
pub use styles::Property;
use styles::Styles;
pub(crate) use write::{edit, split_markup, styled_text};

/// A direct character span or an intervening plain text run.
#[derive(Clone, Debug)]
pub struct Run {
    /// The run's displayed text.
    pub text: Arc<str>,
    style: Option<(Arc<Styles>, usize)>,
    range: Range<usize>,
    span: Option<usize>,
}

impl Run {
    /// A text property in its native ODF spelling.
    pub fn property(&self, key: Property) -> Option<&str> {
        let (styles, i) = self.style.as_ref()?;
        let column = if key.names().len() == 1 {
            0
        } else {
            self.text.chars().find_map(styles::script).unwrap_or(0)
        };
        styles.property(*i, key, column)
    }

    /// Values for the scripts present in this run, in Western, Asian and
    /// complex order. A missing attribute yields `None` for that script.
    pub fn script_values(&self, key: Property) -> impl Iterator<Item = Option<&str>> {
        let mut used = [false; 3];
        for column in self.text.chars().filter_map(styles::script) {
            used[column] = true;
        }
        if !used.contains(&true) {
            used[0] = true;
        }
        (0..3).filter(move |&i| used[i]).map(move |column| {
            let (styles, i) = self.style.as_ref()?;
            styles.property(*i, key, column)
        })
    }
}

#[derive(Debug)]
struct Cell {
    rows: Range<u32>,
    columns: Range<u32>,
    runs: Vec<Run>,
}

/// Rich cells in document order. Repeated cells share a single run list.
#[derive(Debug, Default)]
pub struct Index(Vec<Vec<Cell>>);

impl Index {
    /// Index cell spans and text styles from packaged or flat XML.
    ///
    /// # Errors
    /// Returns an error for malformed XML or invalid repetition counts.
    pub fn read(xml: &str, common: Option<&str>) -> Result<Self> {
        let spans = scan(xml)?;
        let styles = Arc::new(Styles::read(xml, &spans, common)?);
        let mut sheets = Vec::new();
        let mut expansion = MAX_CONTENT_XML_BYTES;
        for table in children(&spans, spreadsheet(&spans)?, TABLE, "table") {
            let mut cells = Vec::new();
            for row in row_runs(xml, &spans, table)? {
                for cell in cell_runs(xml, &spans, row.span)? {
                    if !descendants(&spans, cell.span).any(|(_, s)| is_element(s, TEXT, "span")) {
                        continue;
                    }
                    let runs = parse(xml, &spans, cell.span, &styles, &mut expansion)?;
                    if runs.iter().any(|r| r.span.is_some()) {
                        cells.push(Cell {
                            rows: row.first..row.first.saturating_add(row.repeat),
                            columns: cell.first..cell.first.saturating_add(cell.repeat),
                            runs,
                        });
                    }
                }
            }
            sheets.push(cells);
        }
        Ok(Self(sheets))
    }

    /// Runs at one zero-based sheet, row and column.
    pub fn at(&self, sheet: usize, row: u32, column: u32) -> &[Run] {
        let Some(cells) = self.0.get(sheet) else {
            return &[];
        };
        let i = cells.partition_point(|cell| {
            cell.rows.end <= row || (cell.rows.contains(&row) && cell.columns.end <= column)
        });
        cells
            .get(i)
            .filter(|cell| cell.rows.contains(&row) && cell.columns.contains(&column))
            .map_or(&[], |cell| &cell.runs)
    }
}

fn descendants(spans: &[Span], parent: usize) -> impl Iterator<Item = (usize, &Span)> {
    spans
        .iter()
        .enumerate()
        .skip(parent + 1)
        .take_while(move |(_, s)| s.start < spans[parent].end)
}

fn paragraphs(spans: &[Span], cell: usize) -> std::vec::IntoIter<usize> {
    super::drawing::direct(spans, cell, TEXT, "p").into_iter()
}

fn parse(
    xml: &str,
    spans: &[Span],
    cell: usize,
    styles: &Arc<Styles>,
    expansion: &mut usize,
) -> Result<Vec<Run>> {
    let mut runs = Vec::new();
    let mut budget = MAX_TEXT_BYTES.min(*expansion);
    let initial = budget;
    for p in paragraphs(spans, cell) {
        let paragraph = &spans[p];
        let first = runs.len();
        let mut state = Whitespace::Start;
        let mut start = paragraph.tag_end;
        let plain = |range: Range<usize>,
                     runs: &mut Vec<Run>,
                     budget: &mut usize,
                     state: &mut Whitespace|
         -> Result<()> {
            if !range.is_empty() {
                let text = characters(xml, spans, range.clone(), budget, state)?;
                if !text.is_empty() {
                    runs.push(Run {
                        text,
                        style: None,
                        range,
                        span: None,
                    });
                }
            }
            Ok(())
        };
        let mut styled = super::drawing::direct(spans, p, TEXT, "span")
            .into_iter()
            .peekable();
        while let Some(i) = styled.next() {
            let s = &spans[i];
            plain(start..s.start, &mut runs, &mut budget, &mut state)?;
            let mut end = s.end;
            // Calc needs tabs and line breaks outside the span. Rejoin
            // the pieces of one authored run across its paired controls.
            while let Some(&next) = styled.peek() {
                let next = &spans[next];
                if !matches!(&xml[end..next.start], TAB | BREAK)
                    || xml[s.start..s.tag_end] != xml[next.start..next.tag_end]
                    || !write::only_controls(&xml[next.tag_end..next.close_start])
                {
                    break;
                }
                end = next.end;
                styled.next();
            }
            let name = attribute(xml, s, b"text:style-name")?;
            runs.push(Run {
                text: characters(
                    xml,
                    spans,
                    if end == s.end {
                        s.tag_end..s.close_start
                    } else {
                        s.start..end
                    },
                    &mut budget,
                    &mut state,
                )?,
                style: name
                    .and_then(|n| styles.index(&n))
                    .map(|i| (styles.clone(), i)),
                range: s.start..end,
                span: Some(i),
            });
            start = end;
        }
        plain(
            start..paragraph.close_start,
            &mut runs,
            &mut budget,
            &mut state,
        )?;
        if state == Whitespace::Trailing
            && let Some(last) = runs[first..].iter_mut().rev().find(|r| !r.text.is_empty())
        {
            last.text = Arc::from(&last.text[..last.text.len() - 1]);
            if runs
                .last()
                .is_some_and(|r| r.span.is_none() && r.text.is_empty())
            {
                runs.pop();
            }
        }
    }
    *expansion -= initial - budget;
    Ok(runs)
}

const TAB: &str = "<text:tab></text:tab>";
const BREAK: &str = "<text:line-break></text:line-break>";

fn characters(
    xml: &str,
    spans: &[Span],
    range: Range<usize>,
    budget: &mut usize,
    state: &mut Whitespace,
) -> Result<Arc<str>> {
    let raw = &xml[range.clone()];
    if !raw.bytes().any(|b| b <= b' ' || matches!(b, b'<' | b'&')) {
        if !raw.is_empty() {
            *state = Whitespace::Content;
        }
        return Ok(Arc::from(raw));
    }
    let mut text = String::new();
    inline_text(xml, spans, range, budget, state, &mut text)?;
    Ok(text.into())
}

pub(super) fn inline_text(
    xml: &str,
    spans: &[Span],
    range: Range<usize>,
    budget: &mut usize,
    state: &mut Whitespace,
    text: &mut String,
) -> Result<()> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(&xml[range.clone()]);
    let invalid = || invalid_error("invalid ODS inline text");
    loop {
        let at = range.start + usize::try_from(reader.buffer_position()).map_err(|_| invalid())?;
        match reader.read_event().map_err(|_| invalid())? {
            Event::Eof => return Ok(()),
            Event::Text(t) => state.push(
                text,
                &t.xml_content(quick_xml::XmlVersion::Explicit1_0)
                    .map_err(|_| invalid())?,
            ),
            Event::CData(t) => state.push(text, &t.decode().map_err(|_| invalid())?),
            Event::GeneralRef(r) => {
                let c = crate::xml_reference::decode(r.as_ref()).map_err(|_| invalid())?;
                if matches!(c, '\r' | '\n' | '\t') {
                    state.explicit(text, c, 1, budget)?;
                } else {
                    state.push(text, c.encode_utf8(&mut [0; 4]));
                }
            },
            Event::Start(tag)
                if matches!(tag.name().as_ref(), b"text:note" | b"office:annotation") =>
            {
                reader.read_to_end(tag.name()).map_err(|_| invalid())?;
            },
            Event::Empty(tag) | Event::Start(tag)
                if matches!(tag.local_name().as_ref(), b"s" | b"tab" | b"line-break") =>
            {
                let i = spans.partition_point(|s| s.start < at);
                if spans
                    .get(i)
                    .is_none_or(|s| s.start != at || s.namespace.as_deref() != Some(TEXT))
                {
                    continue;
                }
                let (ch, n) = match tag.local_name().as_ref() {
                    b"tab" => ('\t', 1),
                    b"line-break" => ('\n', 1),
                    _ => {
                        let count = if tag.attributes_raw().is_empty() {
                            None
                        } else if tag.name().as_ref() == b"text:s"
                            && let Some(attr) =
                                tag.try_get_attribute("text:c").map_err(|_| invalid())?
                        {
                            Some(
                                attr.decoded_and_normalized_value(
                                    quick_xml::XmlVersion::Explicit1_0,
                                    reader.decoder(),
                                )
                                .map_err(|_| invalid())?
                                .into_owned(),
                            )
                        } else {
                            crate::advanced::resolved_attribute(xml, spans, i, TEXT, "c")?
                        };
                        (
                            ' ',
                            count
                                .as_deref()
                                .map(litchi_odf_common::text::parse_count)
                                .transpose()?
                                .unwrap_or(1),
                        )
                    },
                };
                state.explicit(text, ch, n, budget)?;
            },
            _ => {},
        }
    }
}

/// Changes to one run. An insertion without a position appends a run.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Change {
    pub(crate) clear_cell: bool,
    /// Insert before the given position instead of updating that run.
    pub insert: bool,
    /// Zero-based position in the cell.
    pub index: Option<usize>,
    /// Replacement text, required on insertion.
    pub text: Option<String>,
    /// Native ODF properties to set or clear.
    pub properties: Vec<(Property, Option<String>)>,
}

impl Change {
    /// Supply missing style containers before projecting a flat sheet into a package.
    /// Flat part replacement preserves the original top-level element sequence.
    ///
    /// # Errors
    /// Returns an error for malformed XML or a missing document body.
    #[cold]
    pub fn prepare_flat(&self, xml: &str) -> Result<Option<Vec<u8>>> {
        let spans = scan(xml)?;
        check_prefix(xml, &spans)?;
        if !self.properties.iter().any(|(_, v)| v.is_some()) {
            return Ok(None);
        }
        let at = |local: &str| container(&spans, local).map(|i| spans[i].start);
        let body = at("body").ok_or_else(|| invalid_error("missing ODS body"))?;
        let styles = at("automatic-styles");
        let font = self
            .properties
            .iter()
            .any(|(k, v)| *k == Property::FontName && v.is_some());
        let faces = font && at("font-face-decls").is_none();
        if !faces && styles.is_some() {
            return Ok(None);
        }
        let mut prepared = xml.to_owned();
        if styles.is_none() {
            prepared.insert_str(body, "<office:automatic-styles/>");
        }
        if faces {
            prepared.insert_str(
                at("styles").or(styles).unwrap_or(body),
                "<office:font-face-decls/>",
            );
        }
        Ok(Some(prepared.into_bytes()))
    }
}

#[inline(never)]
fn container(spans: &[Span], local: &str) -> Option<usize> {
    spans
        .iter()
        .position(|s| s.parent == Some(0) && is_element(s, super::OFFICE, local))
}

#[cold]
fn unsupported(reason: &'static str) -> litchi_core::Error {
    use litchi_core::edit::{Refusal, RefusalKind};
    litchi_core::Error::Refused(Refusal::new(
        RefusalKind::UnsupportedOperation,
        "ods.runs",
        reason,
    ))
}

// A property refusal identifies the one assignment that can be omitted.
#[cold]
fn unsupported_property(key: &'static str, reason: &'static str) -> litchi_core::Error {
    use litchi_core::edit::{Refusal, RefusalKind};
    litchi_core::Error::Refused(Refusal::new(RefusalKind::UnsupportedProperty, key, reason))
}

fn check_prefix(xml: &str, spans: &[Span]) -> Result<()> {
    use crate::advanced::{FO, STYLE};
    // The splice writer addresses attributes by qualified name. Adding a
    // second spelling of an existing attribute would produce invalid XML.
    const REASON: &str = "ODS runs require office, fo, style and text prefixes";
    if spans
        .first()
        .is_some_and(|s| !xml[s.start..].starts_with("<office:"))
    {
        return Err(unsupported(REASON));
    }
    for span in spans {
        let tag = &xml[span.start..span.tag_end];
        if !tag
            .as_bytes()
            .windows(b"xmlns".len())
            .any(|s| s == b"xmlns")
        {
            continue;
        }
        for (name, uri) in &super::tag_parts(tag)?.1 {
            if (name == "xmlns" || name.starts_with("xmlns:"))
                && [
                    ("xmlns:fo", FO),
                    ("xmlns:style", STYLE),
                    ("xmlns:text", TEXT),
                ]
                .iter()
                .any(|&(prefix, expected)| (name == prefix) != (uri == expected))
            {
                return Err(unsupported(REASON));
            }
        }
    }
    Ok(())
}
