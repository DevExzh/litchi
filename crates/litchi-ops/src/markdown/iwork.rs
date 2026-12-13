//! Markdown from the same body text and placeholder projections as the
//! iWork tree, without materializing navigation nodes or drawable inventories.

use std::borrow::Cow;

use litchi_core::FileFormat;
use litchi_markdown::{MarkdownOptions, escape};

#[cfg(feature = "pages")]
use crate::Code;
#[cfg(any(feature = "pages", feature = "numbers"))]
use crate::Error;
use crate::Result;
use crate::format::iwork::{Iwork, LeafError, Owner, leaf_error};

pub(super) fn convert(handle: &Iwork, options: &MarkdownOptions) -> Result<String> {
    let mut markdown = front_matter(handle, options)?;
    match handle.owner() {
        #[cfg(feature = "pages")]
        Owner::Pages(package) => pages(package, &mut markdown, options)?,
        #[cfg(feature = "keynote")]
        Owner::Keynote(package) => keynote(package, &mut markdown, options)?,
        #[cfg(feature = "numbers")]
        Owner::Numbers(_) => {
            return Err(Error::unsupported_format(Some(FileFormat::Numbers)));
        },
    }
    Ok(markdown)
}

/// The YAML front matter, when the options ask for it.
fn front_matter(handle: &Iwork, options: &MarkdownOptions) -> Result<String> {
    if !options.include_metadata {
        return Ok(String::new());
    }
    #[cfg(feature = "yaml")]
    {
        match handle.metadata()? {
            Some(metadata) => super::yaml_front_matter(&metadata),
            None => Ok(String::new()),
        }
    }
    #[cfg(not(feature = "yaml"))]
    {
        let _ = handle;
        Err(super::yaml_required())
    }
}

/// Every body paragraph, escaped, one Markdown paragraph each; an empty
/// paragraph is a blank line in Markdown and is skipped. Body tables cannot
/// be placed among the paragraphs yet, so a document holding one is refused
/// rather than converted without it.
#[cfg(feature = "pages")]
fn pages(
    package: &litchi_pages::Package,
    markdown: &mut String,
    options: &MarkdownOptions,
) -> Result<()> {
    use crate::format::iwork::pages;
    let tables = package
        .body_tables()
        .map_err(|error| leaf_error(LeafError::PagesTableCatalog(error), FileFormat::Pages))?;
    if !tables.is_empty() {
        return Err(Error::new(
            Code::UnsupportedElement,
            "Markdown output of Pages body tables is not supported yet",
        ));
    }
    for (index, section) in package.sections().iter().enumerate() {
        let value = package
            .section_text(index)
            .map(Cow::Borrowed)
            .unwrap_or_else(|_| Cow::Owned(section.plain_text()));
        for paragraph in value.split('\n') {
            let shown = if paragraph.contains(pages::is_anchor) {
                Cow::Owned(pages::visible(paragraph).0)
            } else {
                Cow::Borrowed(paragraph)
            };
            if !shown.trim().is_empty() {
                markdown.push_str(&iwork_text(&shown, options));
                markdown.push_str("\n\n");
            }
        }
    }
    Ok(())
}

/// One `# Slide N <title>` section per slide, its body text below, slides
/// separated by a thematic break: the presentation family's layout.
#[cfg(feature = "keynote")]
fn keynote(
    package: &litchi_keynote::Package,
    markdown: &mut String,
    options: &MarkdownOptions,
) -> Result<()> {
    let count = package
        .slides()
        .map_err(|error| leaf_error(LeafError::Keynote(error), FileFormat::Keynote))?
        .len();
    for index in 1..=count {
        if index > 1 {
            markdown.push_str("\n---\n\n");
        }
        // As in the slide tree, a placeholder the leaf cannot address
        // has no text node.
        let title = package.slide_title(index - 1).ok().flatten();
        let body = package.slide_body(index - 1).ok().flatten();
        match title
            .as_deref()
            .map(str::trim)
            .filter(|title| !title.is_empty())
        {
            Some(title) => {
                markdown.push_str(&format!(
                    "# Slide {index} {}\n\n",
                    escape::heading(escape::trim_block_breaks(title), options.line_break_style)
                ));
            },
            None => markdown.push_str(&format!("# Slide {index}\n\n")),
        }
        if let Some(body) = body.as_deref().filter(|body| !body.trim().is_empty()) {
            markdown.push_str(&iwork_text(body, options));
            markdown.push_str("\n\n");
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
