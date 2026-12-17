//! Plain-text content from native storage and sparse table cells. Leaf
//! storage offsets remain usable for editing even when a table is expanded.

use std::fmt::{self, Write};

use litchi_core::text_output::DEFAULT_MAX_TEXT_OUTPUT_BYTES;
#[cfg(feature = "keynote")]
use litchi_keynote::slide::table::cells::TableRead;
#[cfg(all(feature = "pages", not(feature = "keynote")))]
use litchi_pages::table::read::TableRead;
#[cfg(feature = "pages")]
use litchi_pages::table::{catalog::Object, read::BodyTables};

use super::LeafError;
use crate::{Code, Error, Result};

fn limit(_: fmt::Error) -> Error {
    Error::new(
        Code::LimitExceeded,
        "iWork text exceeds the output byte limit",
    )
}

#[derive(Default)]
struct Text(String);

impl Write for Text {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        if self.0.len().saturating_add(text.len()) > DEFAULT_MAX_TEXT_OUTPUT_BYTES as usize {
            return Err(fmt::Error);
        }
        self.0.push_str(text);
        Ok(())
    }
}

impl Text {
    fn line(&mut self) -> Result<()> {
        if !self.0.is_empty() && !self.0.ends_with('\n') {
            self.write_char('\n').map_err(limit)?;
        }
        Ok(())
    }

    /// Retain row boundaries without expanding a sparse table to a rectangle.
    fn table(&mut self, read: &TableRead) -> Result<()> {
        let mut previous = None;
        for cell in read.iter_cells() {
            if cell.value().is_empty() {
                continue;
            }
            let row = cell.position().row();
            let before = self.0.len();
            if previous == Some(row) {
                self.write_char('\t').map_err(limit)?;
            } else {
                self.line()?;
            }
            let start = self.0.len();
            write!(self, "{}", cell.display_text()).map_err(limit)?;
            if self.0.len() == start {
                self.0.truncate(before);
            } else {
                previous = Some(row);
            }
        }
        Ok(())
    }
}

#[cfg(feature = "pages")]
pub(crate) enum BodyItem<'a> {
    Text(&'a str),
    ShapeText(&'a str),
    Object(Object),
}

/// The native attachment catalog uses absolute UTF-16 offsets, including one
/// code unit for each section break. Unattached object markers are not tables.
#[cfg(feature = "pages")]
pub(crate) struct Anchors<'a> {
    catalog: BodyTables<'a>,
    shapes: Vec<(litchi_pages::Position, String)>,
    next: usize,
    offset: usize,
}

#[cfg(feature = "pages")]
impl<'a> Anchors<'a> {
    pub(crate) fn new(package: &'a litchi_pages::Package) -> Result<Self> {
        let catalog = package
            .body_table_reader()
            .map_err(LeafError::PagesTableCells)?;
        Ok(Self {
            shapes: catalog.shape_texts().map_err(LeafError::PagesShapeText)?,
            catalog,
            next: 0,
            offset: 0,
        })
    }

    pub(crate) fn visit(
        &mut self,
        body: &str,
        mut emit: impl FnMut(BodyItem<'_>, &BodyTables<'_>) -> Result<()>,
    ) -> Result<()> {
        let mut start = 0;
        let anchors = self.catalog.anchors();
        if self.next < anchors.len() {
            for (byte, character) in body.char_indices() {
                let Some(&(at, object)) = anchors.get(self.next) else {
                    break;
                };
                if at.get() == self.offset {
                    if character != '\u{fffc}' {
                        return Err(Error::new(
                            Code::CorruptFile,
                            "invalid Pages attachment position",
                        ));
                    }
                    if start < byte {
                        emit(BodyItem::Text(&body[start..byte]), &self.catalog)?;
                    }
                    let item = if object == Object::Shape
                        && let Ok(index) = self.shapes.binary_search_by_key(&at, |(pos, _)| *pos)
                    {
                        BodyItem::ShapeText(&self.shapes[index].1)
                    } else {
                        BodyItem::Object(object)
                    };
                    emit(item, &self.catalog)?;
                    self.next += 1;
                    start = byte + character.len_utf8();
                }
                self.offset += character.len_utf16();
            }
            self.offset += 1;
        }
        if start < body.len() {
            emit(BodyItem::Text(&body[start..]), &self.catalog)?;
        }
        Ok(())
    }

    pub(crate) fn finish(self) -> Result<()> {
        if self.next != self.catalog.anchors().len() {
            return Err(Error::new(
                Code::CorruptFile,
                "missing Pages attachment position",
            ));
        }
        Ok(())
    }
}

#[cfg(feature = "pages")]
fn has_attachments(package: &litchi_pages::Package) -> bool {
    package
        .sections()
        .iter()
        .any(|s| s.body_text().is_some_and(|t| t.contains('\u{fffc}')))
}

#[cfg(feature = "pages")]
pub(crate) fn section_body(section: &litchi_pages::Section) -> std::borrow::Cow<'_, str> {
    use std::borrow::Cow;
    section
        .body_text()
        .map(Cow::Borrowed)
        .unwrap_or_else(|| Cow::Owned(section.plain_text()))
}

#[cfg(feature = "pages")]
pub(crate) fn page_sections(
    package: &litchi_pages::Package,
) -> Result<impl Iterator<Item = Result<String>> + '_> {
    let enabled = super::pages::body_is_enabled(package)?;
    let sections = if enabled { package.sections() } else { &[] };
    let mut objects = (enabled && has_attachments(package))
        .then(|| Anchors::new(package))
        .transpose()?;
    Ok(sections.iter().enumerate().map(move |(i, section)| {
        let Some(anchors) = &mut objects else {
            return Ok(section.plain_text());
        };
        let mut out = Text::default();
        // A run of adjacent attachments can have no body text between
        // them. Keep a block boundary pending across an invisible object.
        let mut after_block = false;
        anchors.visit(&section_body(section), |item, tables| {
            match item {
                BodyItem::Text(text) => {
                    if after_block {
                        if !text.starts_with('\n') {
                            out.line()?;
                        }
                    } else if text.starts_with(char::is_alphanumeric)
                        && out.0.ends_with(|c: char| !c.is_whitespace())
                    {
                        out.write_char(' ').map_err(limit)?;
                    }
                    out.write_str(text).map_err(limit)?;
                    after_block = false;
                },
                BodyItem::Object(Object::Table(position)) => {
                    let cells = tables
                        .table(position)
                        .ok_or_else(|| Error::new(Code::CorruptFile, "missing Pages body table"))?
                        .cells()
                        .map_err(LeafError::PagesTableCells)?;
                    let before = out.0.len();
                    out.table(&cells)?;
                    after_block |= out.0.len() != before;
                },
                BodyItem::ShapeText(text) => {
                    out.line()?;
                    out.write_str(text).map_err(limit)?;
                    after_block = true;
                },
                BodyItem::Object(_) => {},
            }
            Ok(())
        })?;
        if i + 1 == sections.len()
            && let Some(anchors) = objects.take()
        {
            anchors.finish()?;
        }
        Ok(out.0)
    }))
}

#[cfg(feature = "pages")]
pub(crate) fn pages(package: &litchi_pages::Package) -> Result<String> {
    if !super::pages::body_is_enabled(package)? {
        return Ok(String::new());
    }
    if !has_attachments(package) {
        return Ok(package.text().map_err(LeafError::Pages)?);
    }
    let mut text = Text::default();
    for (index, section) in page_sections(package)?.enumerate() {
        if index > 0 {
            text.write_char('\n').map_err(limit)?;
        }
        text.write_str(&section?).map_err(limit)?;
    }
    Ok(text.0)
}

#[cfg(feature = "keynote")]
pub(crate) fn slide_text(
    package: &litchi_keynote::Package,
    slide: &litchi_keynote::Slide,
) -> Result<String> {
    use litchi_keynote::slide::{BodyItem, drawable::Kind};

    if !slide.has_tables() {
        return Ok(slide.plain_text());
    }
    let mut out = Text::default();
    let mut table_index = 0;
    for item in slide
        .title()
        .into_iter()
        .map(BodyItem::Text)
        .chain(slide.body_items())
        .chain(slide.notes().map(BodyItem::Text))
    {
        match item {
            BodyItem::Text(part) if !part.is_empty() => {
                out.line()?;
                out.write_str(part).map_err(limit)?;
            },
            BodyItem::Drawable(Kind::Table) => {
                let cells = package
                    .slide_body_table(slide.index(), table_index)
                    .map_err(LeafError::KeynoteTableTitle)?
                    .cells()
                    .map_err(LeafError::KeynoteTableCells)?;
                out.table(&cells)?;
                table_index += 1;
            },
            _ => {},
        }
    }
    Ok(out.0)
}

#[cfg(feature = "keynote")]
pub(crate) fn keynote(package: &litchi_keynote::Package) -> Result<String> {
    let show = package.show().map_err(LeafError::Keynote)?;
    if !show.slides().iter().any(litchi_keynote::Slide::has_tables) {
        return Ok(package.text().map_err(LeafError::Keynote)?);
    }
    let mut text = Text::default();
    if let Some(title) = show.title() {
        text.write_str(title).map_err(limit)?;
    }
    for slide in show.slides() {
        let content = slide_text(package, slide)?;
        if !content.is_empty() {
            text.line()?;
            text.write_str(&content).map_err(limit)?;
        }
    }
    Ok(text.0)
}
