//! iWork text and table projections with the same bounded grid as worksheets.

use std::borrow::Cow;

#[cfg(feature = "keynote")]
use litchi_keynote::slide::table::{cells::TableRead, merge::Region};
use litchi_markdown::{MarkdownOptions, escape};
#[cfg(all(feature = "pages", not(feature = "keynote")))]
use litchi_pages::table::{merge::Region, read::TableRead};

use super::workbook::Book;
use crate::Result;
use crate::format::iwork::{Iwork, LeafError, Owner};

pub(super) fn convert(handle: &Iwork, options: &MarkdownOptions) -> Result<String> {
    let mut book = Book::new(options);
    if options.include_metadata {
        #[cfg(not(feature = "yaml"))]
        return Err(super::yaml_required());
        #[cfg(feature = "yaml")]
        if let Some(metadata) = handle.metadata()? {
            book.push(super::yaml_front_matter(&metadata)?)?;
        }
    }
    match handle.owner() {
        #[cfg(feature = "pages")]
        Owner::Pages(package) => pages(package, &mut book, options)?,
        #[cfg(feature = "keynote")]
        Owner::Keynote(package) => keynote(package, &mut book, options)?,
        #[cfg(feature = "numbers")]
        Owner::Numbers(_) => {
            // The workbook route handles Numbers, including its worksheet catalog.
            return Err(crate::Error::unsupported_format(Some(
                litchi_core::FileFormat::Numbers,
            )));
        },
    }
    Ok(book.finish())
}

fn table(
    book: &mut Book<'_>,
    read: &TableRead,
    merges: Vec<Region>,
    show_title: bool,
    options: &MarkdownOptions,
) -> Result<()> {
    let table = read.table();
    if show_title && !table.name().trim().is_empty() {
        let title = escape::heading(
            escape::trim_block_breaks(table.name()),
            options.line_break_style,
        );
        book.push(format_args!("## {title}\n\n"))?;
    }
    let mut grid = book.grid();
    for cell in table.iter_cells() {
        let at = cell.position();
        grid.cell(at.row(), at.column(), cell.display_text())?;
    }
    for region in merges {
        let end = region.end();
        grid.merge(region.row(), region.column(), end.row(), end.column())?;
    }
    book.table(grid)
}

/// Body objects use UTF-16 positions. A table can be in the middle of a
/// paragraph or directly beside another attachment.
#[cfg(feature = "pages")]
fn pages(
    package: &litchi_pages::Package,
    book: &mut Book<'_>,
    options: &MarkdownOptions,
) -> Result<()> {
    use litchi_pages::table::catalog::Object;

    let tables = package
        .body_tables()
        .map_err(LeafError::PagesTableCatalog)?;
    if tables.anchors().is_empty() {
        for (index, section) in package.sections().iter().enumerate() {
            let value = package
                .section_text(index)
                .map(Cow::Borrowed)
                .unwrap_or_else(|_| Cow::Owned(section.plain_text()));
            paragraphs(&value, book, options)?;
        }
        return Ok(());
    }

    let storage = package.body_storage().map_err(LeafError::Pages)?;
    let body = storage.text();
    let mut anchors = tables.anchors().iter().peekable();
    let mut start = 0;
    let mut position = 0;
    for (offset, character) in body.char_indices() {
        if let Some(&&(at, object)) = anchors.peek()
            && at.get() == position
        {
            paragraphs(&body[start..offset], book, options)?;
            match object {
                Object::Table(index) => {
                    let index = index.get();
                    let cells = package
                        .body_table_cells(index)
                        .map_err(LeafError::PagesTableCells)?;
                    let merges = package
                        .body_table_merges(index)
                        .map_err(LeafError::PagesTableMerges)?;
                    let title = package
                        .body_table_title_settings(index)
                        .map_err(LeafError::PagesTableTitle)?;
                    table(book, &cells, merges, title.is_visible(), options)?;
                },
                Object::Image => book.placeholder("Image")?,
                Object::Chart => book.placeholder("Chart")?,
                Object::Media => book.placeholder("Media")?,
                Object::Shape => book.placeholder("Shape")?,
                _ => book.placeholder("Object")?,
            }
            anchors.next();
            start = offset + character.len_utf8();
        }
        position += character.len_utf16();
    }
    paragraphs(&body[start..], book, options)
}

#[cfg(feature = "pages")]
fn paragraphs(text: &str, book: &mut Book<'_>, options: &MarkdownOptions) -> Result<()> {
    use crate::format::iwork::pages;

    for paragraph in text.split(['\n', '\u{4}']) {
        let shown = if paragraph.contains(pages::is_anchor) {
            Cow::Owned(pages::visible(paragraph).0)
        } else {
            Cow::Borrowed(paragraph)
        };
        if !shown.trim().is_empty() {
            book.push(format_args!("{}\n\n", iwork_text(&shown, options)))?;
        }
    }
    Ok(())
}

/// Title and on-slide text are distinct from the presenter notes.
#[cfg(feature = "keynote")]
fn keynote(
    package: &litchi_keynote::Package,
    book: &mut Book<'_>,
    options: &MarkdownOptions,
) -> Result<()> {
    use litchi_keynote::slide::drawable::Kind;

    for (index, slide) in package
        .slides()
        .map_err(LeafError::Keynote)?
        .iter()
        .enumerate()
    {
        if index > 0 {
            book.push("\n---\n\n")?;
        }
        book.push(format_args!("# Slide {}", index + 1))?;
        if let Some(title) = slide
            .title()
            .map(str::trim)
            .filter(|title| !title.is_empty())
        {
            let title = escape::heading(escape::trim_block_breaks(title), options.line_break_style);
            book.push(format_args!(" {title}"))?;
        }
        book.push("\n\n")?;
        for text in slide
            .text_content()
            .iter()
            .map(String::as_str)
            .chain(slide.text_storages().iter().map(|storage| storage.text()))
        {
            if !text.trim().is_empty() {
                book.push(format_args!("{}\n\n", iwork_text(text, options)))?;
            }
        }

        let drawings = package
            .slide_drawable_list(index)
            .map_err(LeafError::KeynoteDrawables)?;
        let mut ordinal = 0;
        for drawing in drawings.iter() {
            match drawing.kind() {
                Kind::Table => {
                    let cells = package
                        .slide_table_cells(index, ordinal)
                        .map_err(LeafError::KeynoteTableCells)?;
                    let merges = package
                        .slide_table_merges(index, ordinal)
                        .map_err(LeafError::KeynoteTableMerges)?;
                    let title = package
                        .slide_table_title_settings(index, ordinal)
                        .map_err(LeafError::KeynoteTableTitle)?;
                    table(book, &cells, merges, title.is_visible(), options)?;
                    ordinal += 1;
                },
                Kind::Chart => book.placeholder("Chart")?,
                Kind::Image => book.placeholder("Image")?,
                Kind::Movie => book.placeholder("Movie")?,
                Kind::Audio => book.placeholder("Audio")?,
                _ => {},
            }
        }
    }
    Ok(())
}

/// Embedded line separators in text storage are distinct from paragraph marks.
fn iwork_text<'a>(text: &'a str, options: &MarkdownOptions) -> Cow<'a, str> {
    if !text.contains(['\x0b', '\u{2028}']) {
        return escape::text(text);
    }
    Cow::Owned(
        text.split('\n')
            .map(|paragraph| escape::paragraph(paragraph, options.line_break_style))
            .collect::<Vec<_>>()
            .join("\n"),
    )
}
