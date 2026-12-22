//! iWork text and table projections with the same bounded grid as worksheets.

use std::borrow::Cow;

#[cfg(feature = "keynote")]
use litchi_keynote::slide::table::{cells::TableRead, merge::Region};
use litchi_markdown::{MarkdownOptions, escape};
#[cfg(all(feature = "pages", not(feature = "keynote")))]
use litchi_pages::table::{merge::Region, read::TableRead};

#[cfg(feature = "pages")]
use super::inline::NoteKey;
use super::workbook::Book;
use crate::Result;
use crate::format::iwork::{Iwork, LeafError, Owner};

pub(super) fn convert(
    handle: &Iwork,
    options: &MarkdownOptions,
    images: Option<&super::inline::ImageBudget>,
) -> Result<String> {
    let mut book = Book::new(options);
    book.images = images;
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
    merges: &[Region],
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
        grid.iwork_merge(region.row(), region.column(), end.row(), end.column())?;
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
    if crate::format::iwork::pages::body_is_enabled(package)? {
        pages_body(package, book, options)?;
    }
    for (_, drawable) in package.page_drawables().map_err(LeafError::Pages)? {
        use litchi_pages::drawable::PageDrawable;
        match drawable {
            PageDrawable::TextBox(text) | PageDrawable::Shape(text) => {
                paragraphs(text, book, options, None)?
            },
            PageDrawable::Table {
                cells,
                merges,
                title,
            } => table(book, cells, merges, title.is_visible(), options)?,
            _ => book.placeholder("Object")?,
        }
    }
    Ok(())
}

#[cfg(feature = "pages")]
fn pages_body(
    package: &litchi_pages::Package,
    book: &mut Book<'_>,
    options: &MarkdownOptions,
) -> Result<()> {
    use litchi_pages::header_footer::Kind;
    use litchi_pages::table::catalog::Object;

    use crate::format::iwork::plain::{Anchors, BodyItem, section_body};

    let mut image_index = 0;
    let mut anchors = Anchors::new(package)?;
    let mut notes = None;
    let mut remaining = package.header_footer_regions().map_err(LeafError::Pages)?;
    for (index, section) in package.sections().iter().enumerate() {
        let count = remaining.partition_point(|region| region.section_position().get() <= index);
        let (regions, rest) = remaining.split_at(count);
        remaining = rest;
        for header in regions
            .iter()
            .filter(|r| r.kind() == Kind::Header && !r.is_empty())
        {
            paragraphs(header.text(), book, options, None)?;
        }
        anchors.visit(&section_body(section), |item, tables| {
            match item {
                BodyItem::Text(text) => {
                    if notes.is_none() && text.contains('\u{e}') {
                        notes = Some(PageNotes::read(package)?);
                    }
                    paragraphs(text, book, options, notes.as_mut())?
                },
                BodyItem::ShapeText(text) => paragraphs(text, book, options, None)?,
                BodyItem::Object(Object::Table(index)) => {
                    let selected = tables.table(index).ok_or_else(|| {
                        crate::Error::new(crate::Code::CorruptFile, "missing Pages body table")
                    })?;
                    let cells = selected.cells().map_err(LeafError::PagesTableCells)?;
                    let merges = selected.merges().map_err(LeafError::PagesTableMerges)?;
                    let title = selected.title().map_err(LeafError::PagesTableTitle)?;
                    table(book, &cells, &merges, title.is_visible(), options)?;
                },
                BodyItem::Object(Object::Image) => {
                    let bytes = book
                        .images
                        .and_then(|_| package.body_image_data(image_index).ok());
                    image_index += 1;
                    book.picture("", bytes.unwrap_or_default(), "")?;
                },
                BodyItem::Object(Object::Chart) => book.placeholder("Chart")?,
                BodyItem::Object(Object::Media) => book.placeholder("Media")?,
                BodyItem::Object(Object::Shape) => book.placeholder("Shape")?,
                _ => book.placeholder("Object")?,
            }
            Ok(())
        })?;
        for footer in regions
            .iter()
            .filter(|r| r.kind() == Kind::Footer && !r.is_empty())
        {
            paragraphs(footer.text(), book, options, None)?;
        }
    }
    anchors.finish()?;
    if let Some(notes) = notes {
        notes.definitions(book, options)?;
    }
    Ok(())
}

/// Pages checks each note's position against a body marker in increasing
/// UTF-16 order. Only body text consumes those markers, never text boxes.
#[cfg(feature = "pages")]
struct PageNotes {
    entries: Vec<litchi_pages::footnote::body::Footnote>,
    key: fn(u32) -> NoteKey,
    references: usize,
}

#[cfg(feature = "pages")]
impl PageNotes {
    fn read(package: &litchi_pages::Package) -> Result<Self> {
        use litchi_pages::footnote::Kind;
        let kind = package.body_note_kind().map_err(LeafError::PagesSettings)?;
        Ok(Self {
            entries: package.body_footnotes().map_err(LeafError::Pages)?,
            key: match kind {
                Kind::DocumentEndnotes | Kind::SectionEndnotes => NoteKey::Endnote,
                _ => NoteKey::Footnote,
            },
            references: 0,
        })
    }

    fn paragraph(
        &mut self,
        text: &str,
        book: &mut Book<'_>,
        options: &MarkdownOptions,
    ) -> Result<()> {
        let visible = text.replace('\u{fffc}', "");
        let escaped = iwork_text(&visible, options);
        let mut reference = String::new();
        for (index, run) in escaped.split('\u{e}').enumerate() {
            if index != 0 {
                if self.references >= self.entries.len() {
                    return Err(crate::Error::new(
                        crate::Code::CorruptFile,
                        "missing Pages body note",
                    ));
                }
                self.references += 1;
                reference.clear();
                (self.key)(self.references as u32).write_reference(&mut reference);
                book.push(&reference)?;
            }
            book.push(run)?;
        }
        book.push("\n\n")
    }

    fn definitions(self, book: &mut Book<'_>, options: &MarkdownOptions) -> Result<()> {
        if self.references != self.entries.len() {
            return Err(crate::Error::new(
                crate::Code::CorruptFile,
                "missing Pages note anchor",
            ));
        }
        for (index, entry) in self.entries.into_iter().enumerate() {
            let text = match entry.custom_mark.as_deref() {
                Some(mark) if !mark.is_empty() => Cow::Owned(format!("{mark} {}", entry.text)),
                _ => Cow::Borrowed(entry.text.as_ref()),
            };
            let body = escape::paragraph(&text, options.line_break_style);
            book.push((self.key)(index as u32 + 1).definition(&body))?;
        }
        Ok(())
    }
}

#[cfg(feature = "pages")]
fn paragraphs(
    text: &str,
    book: &mut Book<'_>,
    options: &MarkdownOptions,
    mut notes: Option<&mut PageNotes>,
) -> Result<()> {
    use crate::format::iwork::pages;

    for paragraph in text.split(|c| c == '\u{4}' || litchi_pages::section::paragraphs::is_break(c))
    {
        let shown = if paragraph.contains(pages::is_anchor) {
            if let Some(notes) = notes.as_deref_mut()
                && paragraph.contains('\u{e}')
            {
                notes.paragraph(paragraph, book, options)?;
                continue;
            }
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

/// Keep the existing Markdown layout for LF and project each other
/// paragraph mark to the same separator. U+2028 remains a manual break.
#[cfg(feature = "keynote")]
fn slide_lines(text: &str) -> Cow<'_, str> {
    let special = |c| c != '\n' && litchi_keynote::slide::text::is_break(c);
    if text.contains(special) {
        Cow::Owned(text.replace(special, "\n"))
    } else {
        Cow::Borrowed(text)
    }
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
            let title = slide_lines(title);
            let title =
                escape::heading(escape::trim_block_breaks(&title), options.line_break_style);
            book.push(format_args!(" {title}"))?;
        }
        book.push("\n\n")?;
        let images = std::cell::OnceCell::new();
        let mut image_index = 0;
        for item in slide.body_items() {
            match item {
                BodyItem::Text(text) if !text.trim().is_empty() => {
                    book.push(format_args!(
                        "{}\n\n",
                        iwork_text(&slide_lines(text), options)
                    ))?;
                },
                BodyItem::Table {
                    position,
                    text: Some(_),
                } => {
                    let selected = package
                        .slide_body_table(index, position)
                        .map_err(LeafError::KeynoteTableTitle)?;
                    let cells = selected.cells().map_err(LeafError::KeynoteTableCells)?;
                    let merges = selected.merges().map_err(LeafError::KeynoteTableMerges)?;
                    table(
                        book,
                        &cells,
                        &merges,
                        selected.title().is_visible(),
                        options,
                    )?;
                },
                BodyItem::Drawable(Kind::Chart) => book.placeholder("Chart")?,
                BodyItem::Drawable(Kind::Image) => {
                    let data = book.images.and_then(|_| {
                        images
                            .get_or_init(|| package.slide_body_images(index).ok())
                            .as_ref()?
                            .get(image_index)
                            .copied()
                            .flatten()
                    });
                    image_index += 1;
                    book.picture("", data.unwrap_or_default(), "")?;
                },
                BodyItem::Drawable(Kind::Movie) => book.placeholder("Movie")?,
                BodyItem::Drawable(Kind::Audio) => book.placeholder("Audio")?,
                _ => {},
            }
        }
    }
    Ok(())
}

/// A U+2028 line separator in text storage is a manual break, distinct from
/// a paragraph mark. Callers have already split paragraphs at vertical tabs.
fn iwork_text<'a>(text: &'a str, options: &MarkdownOptions) -> Cow<'a, str> {
    if !text.contains('\u{2028}') {
        return escape::text(text);
    }
    Cow::Owned(
        text.split('\n')
            .map(|paragraph| escape::paragraph(paragraph, options.line_break_style))
            .collect::<Vec<_>>()
            .join("\n"),
    )
}
