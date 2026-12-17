//! Pages text and anchored objects in storage order.

use std::borrow::Cow;

use litchi_core::text_output::DEFAULT_MAX_TEXT_OUTPUT_BYTES;
#[cfg(feature = "markdown")]
use litchi_pages::table::{catalog::Object, read::BodyTables};

use super::LeafError;
use crate::{Code, Error, Result};

pub(crate) fn with_blocks<R>(
    package: &litchi_pages::Package,
    consume: impl FnOnce(Vec<Cow<'_, str>>) -> R,
) -> Result<R> {
    if !super::pages::body_is_enabled(package)? {
        return package
            .page_text_blocks()
            .map(consume)
            .map_err(|error| LeafError::Pages(error).into());
    }
    package
        .with_visible_text_blocks(consume)
        .map_err(|error| LeafError::Pages(error).into())
}

pub(crate) fn pages(package: &litchi_pages::Package) -> Result<String> {
    with_blocks(package, |mut blocks| {
        let size = blocks
            .iter()
            .fold(blocks.len().saturating_sub(1), |total, block| {
                total.saturating_add(block.len())
            });
        if size > DEFAULT_MAX_TEXT_OUTPUT_BYTES as usize {
            return Err(Error::new(
                Code::LimitExceeded,
                "Pages text exceeds the output byte limit",
            ));
        }
        if blocks.len() == 1 {
            return Ok(blocks.remove(0).into_owned());
        }
        Ok(blocks.join("\n"))
    })?
}

#[cfg(feature = "markdown")]
pub(crate) enum BodyItem<'a> {
    Text(&'a str),
    ShapeText(&'a str),
    Object(Object),
}

/// The native attachment catalog uses absolute UTF-16 offsets, including one
/// code unit for each section break. Unattached object markers are not tables.
#[cfg(feature = "markdown")]
pub(crate) struct Anchors<'a> {
    catalog: BodyTables<'a>,
    shapes: Vec<(litchi_pages::Position, String)>,
    next: usize,
    offset: usize,
}

#[cfg(feature = "markdown")]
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

#[cfg(feature = "markdown")]
pub(crate) fn section_body(section: &litchi_pages::Section) -> Cow<'_, str> {
    section
        .body_text()
        .map(Cow::Borrowed)
        .unwrap_or_else(|| Cow::Owned(section.plain_text()))
}
