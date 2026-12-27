//! Tables of contents of the main story, rebuilt from its headings.

use litchi_core::Position;
use litchi_doc::body_text::{CONTENTS_INDENT, Contents, ContentsEntry};
use litchi_doc::parts::pap::ParagraphProperties;
use litchi_doc::parts::styles::{StyleKind, StyleSheet};
use litchi_doc::{FieldText, StoryBlockKind};

use super::super::{Doc, marks};
use crate::error::{Code, Error, Result};
use crate::format::toc::{self, Anchors, Entry, Sources};
use crate::refresh::Instruction;

/// The default text width in twips, of a Letter page with margins of an
/// inch.
const DEFAULT_TEXT_WIDTH: i16 = 9360;

struct Style {
    id: String,
    name: String,
    level: Option<u8>,
    /// The level of an entry style (`toc 1`).
    contents: Option<u8>,
}

struct Paragraph {
    range: (u32, u32),
    style: Option<u16>,
    outline: Option<u8>,
    indent: i32,
    text: String,
}

/// The parts of the document a table of contents is made from.
struct Source {
    styles: Vec<Option<Style>>,
    paragraphs: Vec<Paragraph>,
    /// The ranges of the tables of contents, whose paragraphs are no
    /// headings.
    tables: Vec<(u32, u32)>,
    anchors: Anchors,
    width: i16,
}

struct Table {
    start: u32,
    sources: Sources,
    plan: toc::Plan,
}

/// The planned tables of contents, in document order.
#[derive(Default)]
pub(super) struct Tables {
    source: Option<Source>,
    changed: Vec<Table>,
    /// Bookmarks that the next written table brings along.
    bookmarks: Vec<(Position, String)>,
    /// The end of the last planned table, changed or not.
    planned: Option<(u32, u32)>,
    /// The starts of the tables whose content cannot be replaced.
    refused: Vec<u32>,
    /// The missing page numbers and the new bookmarks of the written tables.
    written: (usize, usize),
}

fn styles(doc: &Doc, sheet: &StyleSheet) -> Vec<Option<Style>> {
    let numbered = |name: &str, prefix: &str| -> Option<u8> {
        let squeezed = name.replace(' ', "").to_ascii_lowercase();
        let level = squeezed.strip_prefix(prefix)?.parse().ok()?;
        (1..=9).contains(&level).then_some(level)
    };
    let read = |index: usize, style: &litchi_doc::parts::styles::StyleDefinition| {
        let index = u16::try_from(index).ok()?;
        if style.kind != StyleKind::Paragraph {
            return None;
        }
        let outline = sheet
            .resolve_paragraph_style_sprms(index)
            .ok()
            .and_then(|(_, sprms, _)| ParagraphProperties::from_sprm(&sprms).ok())
            .and_then(|properties| properties.outline_level);
        let level = match outline {
            Some(level) => (level < 9).then(|| level + 1),
            None => numbered(&style.name, "heading"),
        };
        Some(Style {
            id: doc.style_id(index).unwrap_or_default().to_owned(),
            name: style.name.clone(),
            level,
            contents: numbered(&style.name, "toc"),
        })
    };
    sheet
        .styles()
        .iter()
        .enumerate()
        .map(|(index, style)| read(index, style.as_ref()?))
        .collect()
}

impl Source {
    fn read(doc: &Doc, fields: &[FieldText]) -> Result<Self> {
        let reader = doc.reader()?;
        let styles = reader
            .stylesheet()
            .map(|sheet| styles(doc, sheet))
            .unwrap_or_default();
        let mut paragraphs = Vec::new();
        let blocks = reader.body_blocks()?;
        for index in 0..blocks.count(StoryBlockKind::Paragraph) {
            let Some(paragraph) = blocks.paragraph(Position::new(index))? else {
                continue;
            };
            let Some(range) = paragraph.cp_range() else {
                continue;
            };
            let properties = paragraph.properties();
            paragraphs.push(Paragraph {
                range: (range.start(), range.end()),
                style: properties.style_index,
                outline: properties.outline_level,
                indent: properties.indent_left.unwrap_or(0),
                text: marks::result_text(paragraph.text()?).into_owned(),
            });
        }
        let mut anchors = Anchors::default();
        for bookmark in reader.bookmarks()? {
            let owner = paragraphs.partition_point(|paragraph| paragraph.range.1 <= bookmark.start);
            anchors.insert(
                &bookmark.name,
                paragraphs
                    .get(owner)
                    .filter(|paragraph| paragraph.range.0 <= bookmark.start)
                    .map(|_| owner),
            );
        }
        let width = reader
            .sections()
            .first()
            .and_then(|section| {
                let page = &section.page;
                i16::try_from(
                    i32::from(page.width_twips)
                        - i32::from(page.margins.left_twips)
                        - i32::from(page.margins.right_twips),
                )
                .ok()
            })
            .filter(|&width| width > 0)
            .unwrap_or(DEFAULT_TEXT_WIDTH);
        Ok(Self {
            styles,
            paragraphs,
            tables: fields
                .iter()
                .filter(|field| marks::keyword(&field.instruction).as_deref() == Some("TOC"))
                .map(|field| (field.field.start_cp, field.field.end_cp))
                .collect(),
            anchors,
            width,
        })
    }

    fn style(&self, index: Option<u16>) -> Option<&Style> {
        self.styles.get(usize::from(index?))?.as_ref()
    }

    /// The entries that `field` shows now.
    fn entries(&self, field: &FieldText, separator: Option<&str>) -> Vec<Entry> {
        let result = field.result.as_deref().unwrap_or_default();
        let (start, end) = (field.field.start_cp, field.field.end_cp);
        self.paragraphs
            .iter()
            .filter(|paragraph| paragraph.range.0 <= end && start < paragraph.range.1)
            .zip(result.split('\r'))
            .filter_map(|(paragraph, line)| {
                let (mut text, mut anchor, mut page) = (String::new(), None, None);
                read_entry(line, &mut text, &mut anchor, &mut page);
                if page.is_some() {
                    text.truncate(text.strip_suffix(separator.unwrap_or("\t"))?.len());
                }
                if text.is_empty() && page.is_none() {
                    return None;
                }
                let level = self
                    .style(paragraph.style)
                    .and_then(|style| style.contents)
                    .or_else(|| {
                        u8::try_from(paragraph.indent / i32::from(CONTENTS_INDENT) + 1).ok()
                    });
                Some(Entry {
                    level: level.unwrap_or(0),
                    text,
                    anchor,
                    page,
                })
            })
            .collect()
    }
}

/// The text, the bookmark and the page number of an entry: its text without
/// instructions, up to a `PAGEREF` field.
fn read_entry(
    line: &str,
    text: &mut String,
    anchor: &mut Option<String>,
    page: &mut Option<String>,
) {
    let mut rest = line;
    while let Some(at) = rest.find('\u{13}') {
        text.push_str(&marks::visible(&rest[..at]));
        let Some(separator) = rest[at..].find('\u{14}') else {
            return;
        };
        let instruction = &rest[at + 1..at + separator];
        rest = &rest[at + separator + 1..];
        let parsed = Instruction::parse(instruction);
        match parsed.kind.to_ascii_uppercase().as_str() {
            "HYPERLINK" => *anchor = parsed.switch('l').map(str::to_owned),
            "PAGEREF" => {
                let end = rest.find('\u{15}').unwrap_or(rest.len());
                *page = Some(rest[..end].to_owned());
                if anchor.is_none() {
                    *anchor = instruction
                        .split_whitespace()
                        .nth(1)
                        .map(|name| name.trim_matches('"').to_owned());
                }
                return;
            },
            _ => {},
        }
    }
    text.push_str(&marks::visible(rest));
}

impl Tables {
    /// Plan the table of contents `field`: whether it changes, or why it
    /// cannot be computed.
    pub(super) fn plan(
        &mut self,
        doc: &Doc,
        fields: &[FieldText],
        field: &FieldText,
        instruction: &Instruction,
    ) -> Result<std::result::Result<bool, &'static str>> {
        let sources = match Sources::parse(instruction) {
            Ok(sources) => sources,
            Err(reason) => return Ok(Err(reason)),
        };
        let source = match &mut self.source {
            Some(source) => source,
            none => none.insert(Source::read(doc, fields)?),
        };
        let (start, end) = (field.field.start_cp, field.field.end_cp);
        let old = source.entries(field, sources.separator.as_deref());
        let mut anchors = std::mem::take(&mut source.anchors);
        let listed = &*source;
        let headings = listed
            .paragraphs
            .iter()
            .enumerate()
            .filter_map(|(index, paragraph)| {
                let (from, to) = paragraph.range;
                if listed
                    .tables
                    .iter()
                    .any(|&(start, end)| from <= end && start < to)
                {
                    return None;
                }
                let style = listed.style(paragraph.style);
                let direct = paragraph
                    .outline
                    .filter(|&level| level < 9)
                    .map(|level| level + 1)
                    .filter(|&level| style.is_none_or(|style| style.level != Some(level)));
                let style =
                    style.map(|style| (style.id.as_str(), Some(style.name.as_str()), style.level));
                Some((
                    index,
                    sources.level(style, direct)?,
                    paragraph.text.as_str(),
                ))
            });
        let plan = toc::plan(&sources, &old, headings, &mut anchors);
        source.anchors = anchors;
        self.planned = Some((start, end));
        let changed = !plan.unchanged;
        if changed {
            self.changed.push(Table {
                start,
                sources,
                plan,
            });
        }
        Ok(Ok(changed))
    }

    /// Whether `field` lies in a planned table of contents.
    pub(super) fn covers(&self, field: &FieldText) -> bool {
        self.planned
            .is_some_and(|(start, end)| start < field.field.start_cp && field.field.end_cp < end)
    }

    pub(super) fn len(&self) -> usize {
        self.changed.len()
    }

    pub(super) fn missing(&self) -> usize {
        self.changed.iter().map(|table| table.plan.missing).sum()
    }

    pub(super) fn refused(&self) -> &[u32] {
        &self.refused
    }

    pub(super) fn written(&self) -> (usize, usize) {
        self.written
    }

    /// The text to stage.
    pub(super) fn bytes(&self) -> usize {
        self.changed
            .iter()
            .flat_map(|table| &table.plan.entries)
            .map(|entry| entry.text.len() + 160)
            .sum()
    }

    /// Write the tables that begin at `start` or later, last first. A table
    /// that cannot be replaced stays as it is.
    pub(super) fn write_after(
        &mut self,
        start: u32,
        doc: &Doc,
        edit: &mut crate::format::doc::edit::slot::BodyEdit,
        dirty: bool,
    ) -> Result<()> {
        let Some(source) = &self.source else {
            return Ok(());
        };
        // Bookmarks name paragraphs as they are before the first change.
        let mut bookmarks = std::mem::take(&mut self.bookmarks);
        for table in &mut self.changed {
            for (paragraph, name) in table.plan.bookmarks.drain(..) {
                bookmarks.push(doc.slot(Position::new(paragraph))?.bookmark(name));
            }
        }
        while let Some(table) = self.changed.pop_if(|table| table.start >= start) {
            let entries: Vec<_> = table
                .plan
                .entries
                .into_iter()
                .map(|entry| {
                    let mut new = ContentsEntry::new(entry.level, entry.text);
                    new.style = source
                        .styles
                        .iter()
                        .position(|style| {
                            style
                                .as_ref()
                                .is_some_and(|style| style.contents == Some(entry.level))
                        })
                        .and_then(|index| u16::try_from(index).ok());
                    new.anchor = entry.anchor;
                    new.page = entry.page;
                    new
                })
                .collect();
            let mut contents = Contents::default();
            contents.entries = &entries;
            contents.hyperlinks = table.sources.hyperlinks;
            contents.separator = table.sources.separator.as_deref();
            contents.tab = source.width;
            contents.dirty = dirty && table.plan.missing > 0;
            contents.bookmarks = &bookmarks;
            match edit
                .set_contents(table.start, &contents)
                .map_err(Error::from)
            {
                Ok(()) => {
                    self.written.0 += table.plan.missing;
                    self.written.1 += bookmarks.len();
                    bookmarks.clear();
                },
                Err(error) if error.code() == Code::UnsupportedCapability => {
                    self.refused.push(table.start);
                },
                Err(error) => return Err(error),
            }
        }
        self.bookmarks = bookmarks;
        Ok(())
    }
}
