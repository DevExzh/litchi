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
    // The sparse iterator omits empty cells, even for a visible table with
    // no content. Include the two corners before expanding any merged spans.
    if let (Some(row), Some(column)) = (
        table.row_count().checked_sub(1),
        table.column_count().checked_sub(1),
    ) {
        grid.include_cell(0, 0)?;
        grid.include_cell(row, column)?;
    }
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

    use crate::format::iwork::plain::{Anchors, BodyItem, section_body};

    let mut anchors = Anchors::new(package)?;
    for section in package.sections() {
        anchors.visit(&section_body(section), |item, tables| {
            match item {
                BodyItem::Text(text) | BodyItem::ShapeText(text) => {
                    paragraphs(text, book, options)?
                },
                BodyItem::Object(Object::Table(index)) => {
                    let selected = tables.table(index).ok_or_else(|| {
                        crate::Error::new(crate::Code::CorruptFile, "missing Pages body table")
                    })?;
                    let cells = selected.cells().map_err(LeafError::PagesTableCells)?;
                    let merges = selected.merges().map_err(LeafError::PagesTableMerges)?;
                    let title = selected.title().map_err(LeafError::PagesTableTitle)?;
                    table(book, &cells, merges, title.is_visible(), options)?;
                },
                BodyItem::Object(Object::Image) => book.placeholder("Image")?,
                BodyItem::Object(Object::Chart) => book.placeholder("Chart")?,
                BodyItem::Object(Object::Media) => book.placeholder("Media")?,
                BodyItem::Object(Object::Shape) => book.placeholder("Shape")?,
                _ => book.placeholder("Object")?,
            }
            Ok(())
        })?;
    }
    anchors.finish()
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
    use litchi_keynote::slide::{BodyItem, drawable::Kind};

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
        let mut ordinal = 0;
        for item in slide.body_items() {
            match item {
                BodyItem::Text(text) if !text.trim().is_empty() => {
                    book.push(format_args!("{}\n\n", iwork_text(text, options)))?;
                },
                BodyItem::Drawable(Kind::Table) => {
                    let selected = package
                        .slide_body_table(index, ordinal)
                        .map_err(LeafError::KeynoteTableTitle)?;
                    let cells = selected.cells().map_err(LeafError::KeynoteTableCells)?;
                    let merges = selected.merges().map_err(LeafError::KeynoteTableMerges)?;
                    table(book, &cells, merges, selected.title().is_visible(), options)?;
                    ordinal += 1;
                },
                BodyItem::Drawable(Kind::Chart) => book.placeholder("Chart")?,
                BodyItem::Drawable(Kind::Image) => book.placeholder("Image")?,
                BodyItem::Drawable(Kind::Movie) => book.placeholder("Movie")?,
                BodyItem::Drawable(Kind::Audio) => book.placeholder("Audio")?,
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
