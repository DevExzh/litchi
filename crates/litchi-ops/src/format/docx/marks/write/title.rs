//! The title of a table of contents: the paragraph above its field, in the
//! style that Word has for it.
use litchi_docx::document::fields::Fields;
use litchi_docx::document::{Edit, ElementAnchor, ElementPath, NewParagraph, NewRun};

use super::super::super::{Docx, DocxOwner};
use super::error;
use crate::error::{Code, Error, Result};

/// The identifier of the style `TOC Heading`, which translated versions of
/// Word change.
pub(super) fn style(docx: &Docx) -> String {
    let known = || {
        let styles = super::super::super::parts::styles(docx).ok()??;
        let mut entries = styles.entries().iter();
        entries.find_map(|style| {
            style
                .name()
                .is_some_and(|name| name.eq_ignore_ascii_case("toc heading"))
                .then(|| style.id().to_owned())
        })
    };
    known().unwrap_or_else(|| "TOCHeading".to_owned())
}

/// The title of each table of contents, read once for each document.
pub(in crate::format::docx) fn titles(docx: &Docx) -> &[Option<String>] {
    docx.parts().toc_titles.get_or_init(|| {
        let index = match docx.owner() {
            DocxOwner::Eager(package) => package.document().ok().and_then(|d| d.field_index().ok()),
            DocxOwner::Source(package) => {
                package.document().ok().and_then(|d| d.field_index().ok())
            },
        };
        let Some(index) = index else {
            return Vec::new();
        };
        let style = style(docx);
        let fields = index.fields().iter().enumerate();
        fields
            .filter(|(_, field)| {
                let mut words = field.instruction().split_whitespace();
                words
                    .next()
                    .is_some_and(|word| word.eq_ignore_ascii_case("TOC"))
            })
            .map(|(field, _)| {
                let title = index.paragraphs().get(heading(&index, field, &style)?)?;
                Some(title.text().to_owned()).filter(|title| !title.is_empty())
            })
            .collect()
    })
}

/// The paragraph that holds the title of the field at `field`.
fn heading(index: &Fields, field: usize, style: &str) -> Option<usize> {
    let above = index.paragraph_before(field)?;
    (index.paragraphs().get(above)?.style() == Some(style)).then_some(above)
}

/// Give the tables of contents at `fields` the title `title`; an empty one
/// removes the paragraph.
pub(super) fn write(
    docx: &Docx,
    edit: &mut Edit,
    index: &Fields,
    fields: &mut Vec<usize>,
    title: &str,
) -> Result<()> {
    let refused = || {
        error(
            Code::UnsupportedProperty,
            "the title of a table of contents is written in the body and its content controls",
        )
        .with_property_wire("title")
    };
    let style = style(docx);
    fields.sort_unstable();
    fields.dedup();
    // From the end, so that no change moves another place.
    for &field in fields.iter().rev() {
        let above = heading(index, field, &style);
        if let Some(above) = above {
            if index.paragraphs()[above].text() == title {
                continue;
            }
            let path = index.paragraph_path(above).ok_or_else(refused)?;
            if title.is_empty() {
                edit.remove_element_at(&path).map_err(Error::from)?;
            } else {
                edit.replace_text_at(&path, title).map_err(Error::from)?;
            }
        } else if !title.is_empty() {
            let first = index.fields()[field].paragraphs().0;
            let path = index.paragraph_path(first).ok_or_else(refused)?;
            let (&last, container) = path.steps().split_last().ok_or_else(refused)?;
            let mut paragraph = NewParagraph::new().with_run(NewRun::new(title));
            paragraph.properties_mut().style = Some(style.clone());
            edit.insert_paragraph_at(
                &ElementPath::new(container),
                ElementAnchor::Before(last),
                &paragraph,
            )
            .map_err(Error::from)?;
        }
    }
    Ok(())
}
